import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { CreditGuard } from '../core/credit.js';
import { BranchGuard } from '../core/branch-guard.js';
import { TelegramAlert } from '../core/telegram.js';
import { LoyaltyEngine } from '../core/loyalty-engine.js';
import { StockControl, SALES_PIPELINE_STAGES } from '../core/stock-control.js';
import { WMSEngine } from '../core/wms-engine.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';
import { explodeBomComponents } from './bom.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;
const canMargin = () => window.ERP?.canViewMargin ? window.ERP.canViewMargin() : false;

function runScan(onCode) {
  try {
    if (Scanner?.open) return Scanner.open(onCode);
    if (Scanner?.scan) return Scanner.scan(onCode);
    if (Scanner?.start) return Scanner.start(onCode);
    Utils.toast('Scanner module not configured', 'error');
  } catch (err) {
    Utils.toast('Scanner error: ' + err.message, 'error');
  }
}

function findProdByCode(products, code) {
  const q = String(code || '').trim().toLowerCase();
  if (!q) return null;
  return products.find(p =>
    String(p.barcode || '').trim().toLowerCase() === q ||
    String(p.sku || '').trim().toLowerCase() === q ||
    String(p.name || '').trim().toLowerCase() === q
  ) || null;
}

function resolveCustomerTier(customer, tiers = []) {
  if (!customer) return tiers[0] || { id: 'ct_reg', name: 'Regular', discountPct: 0 };
  const byId = customer.tierId && tiers.find(x => x.id === customer.tierId);
  if (byId) return byId;
  const byName = customer.priceTier && tiers.find(x => String(x.name || '').toLowerCase() === String(customer.priceTier).toLowerCase());
  if (byName) return byName;
  return tiers[0] || { id: 'ct_reg', name: customer.priceTier || 'Regular', discountPct: 0 };
}

async function getSafeCreditSummary(customerId, excludeSaleId = null) {
  if (!customerId) return { hasLimit: false, creditLimit: 0, currentDue: 0, available: Infinity };
  if (typeof CreditGuard?.getCustomerSummary === 'function') {
    return CreditGuard.getCustomerSummary(customerId, excludeSaleId);
  }
  const [customers, allSales] = await Promise.all([DB.getAll('customers'), DB.getAll('sales')]);
  const customer = customers.find(c => String(c.id) === String(customerId));
  const filteredSales = excludeSaleId ? allSales.filter(s => s.id !== excludeSaleId) : allSales;
  const creditLimit = Number(customer?.creditLimit || 0);
  const currentDue = typeof CreditGuard?.getCustomerDue === 'function'
    ? CreditGuard.getCustomerDue(customer, filteredSales)
    : filteredSales.filter(s => s.customerId === customerId).reduce((a, s) => a + Math.max(0, Number(s.dueAmount || 0)), 0);
  const hasLimit = creditLimit > 0;
  return { hasLimit, creditLimit, currentDue, available: hasLimit ? Math.max(0, creditLimit - currentDue) : Infinity };
}

async function checkSafeCreditOrder({ customerId, newDueAmount = 0, excludeSaleId = null }) {
  if (typeof CreditGuard?.checkOrder === 'function') {
    return CreditGuard.checkOrder({ customerId, newDueAmount, excludeSaleId });
  }
  const info = await getSafeCreditSummary(customerId, excludeSaleId);
  const projectedDue = info.currentDue + Math.max(0, Number(newDueAmount || 0));
  const exceededBy = info.hasLimit ? Math.max(0, projectedDue - info.creditLimit) : 0;
  const emp = window.ERP?.currentEmployee;
  const isAdmin = !emp || (emp.permissions || []).includes('all');
  return { allowed: !info.hasLimit || projectedDue <= info.creditLimit, hasLimit: info.hasLimit, creditLimit: info.creditLimit, currentDue: info.currentDue, projectedDue, exceededBy, isAdmin };
}

function sendTelegramSaleSafe(record) {
  try {
    const fn = TelegramAlert?.notifyOrderCreated || TelegramAlert?.notifySale;
    if (typeof fn === 'function') Promise.resolve(fn.call(TelegramAlert, record)).catch(() => {});
  } catch (_) {}
}

const getTierUnitPrice = (prod, tierId) => {
  if (!prod) return { price: 0, isCustom: false };
  const custom = Number(prod?.tierPrices?.[tierId]);
  return custom > 0 ? { price: custom, isCustom: true } : { price: Number(prod?.price || 0), isCustom: false };
};

async function adjustStock(items, multiplier) {
  const allProds = await DB.getAll('products');
  for (const it of (items || [])) {
    const qty = Number(it.deliveredQty !== undefined ? it.deliveredQty : it.qty) || 0;
    if (qty <= 0) continue;
    const p = allProds.find(x => x.id === it.productId);
    if (p && it.warehouseId) {
      p.stock = p.stock || {};
      p.stock[it.warehouseId] = Number(p.stock[it.warehouseId] || 0) + (multiplier * qty);
      await DB.save('products', p);
    }
  }
}

function getFulfillmentStats(items = []) {
  const normalized = items.map(i => ({
    ...i,
    qty: Number(i.qty || 0),
    deliveredQty: i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0)
  }));
  const ordered = normalized.reduce((a, i) => a + i.qty, 0);
  const delivered = normalized.reduce((a, i) => a + i.deliveredQty, 0);
  const remaining = Math.max(0, ordered - delivered);
  const pct = ordered > 0 ? Math.min(100, Math.round((delivered / ordered) * 100)) : 0;
  const status = delivered <= 0 ? 'Pending' : (delivered >= ordered ? 'Delivered' : 'Partial');
  const linesDone = normalized.filter(i => i.deliveredQty >= i.qty && i.qty > 0).length;
  return { normalized, ordered, delivered, remaining, pct, status, linesDone, totalLines: normalized.length };
}

function buildSalesPipelineBar(stageId) {
  const curIdx = Math.max(0, SALES_PIPELINE_STAGES.findIndex(st => st.id === stageId));
  return SALES_PIPELINE_STAGES.map((st, idx) => {
    const active = idx <= curIdx;
    return `<div class="p-1.5 rounded-lg text-center font-bold ${active ? 'bg-blue-600 text-white shadow-xs' : 'bg-slate-100 text-slate-400'}">
      <div class="text-[9px] opacity-80">Step ${idx + 1}</div>
      <div class="text-[10px] truncate">${st.id}</div>
    </div>`;
  }).join('');
}

async function rollbackDeliveryAndSync(delivery) {
  if (!delivery) return null;
  const delItems = delivery.items || [];
  if (delItems.length) {
    const allProds = await DB.getAll('products');
    for (const it of delItems) {
      const qty = Number(it.qty || 0);
      if (qty <= 0 || !it.productId || !it.warehouseId) continue;
      const p = allProds.find(x => x.id === it.productId);
      if (p) {
        p.stock = p.stock || {};
        p.stock[it.warehouseId] = Number(p.stock[it.warehouseId] || 0) + qty;
        await DB.save('products', p);
      }
    }
  }
  if (Array.isArray(delivery.fifoBreakdown) && delivery.fifoBreakdown.length) {
    await FIFO.reverseConsumption(delivery.fifoBreakdown);
  } else {
    for (const it of delItems) {
      const qty = Number(it.qty || 0);
      if (qty > 0 && it.productId && it.warehouseId) {
        await FIFO.addLayer({ productId: it.productId, warehouseId: it.warehouseId, qty, unitCost: Number(it.cost || 0), date: delivery.date || Utils.today(), refNo: `REV-${delivery.deliveryNo}`, source: 'DELIVERY_DELETED' });
      }
    }
  }
  await WMSEngine.removeLogsByRef(delivery.deliveryNo);
  await DB.remove('deliveries', delivery.id);
  let info = null;
  if (delivery.refDocNo) {
    const [sales, remDels, picklists] = await Promise.all([DB.getAll('sales'), DB.getAll('deliveries'), DB.getAll('picklists').catch(() => [])]);
    const sale = sales.find(s => s.invoiceNo === delivery.refDocNo);
    if (sale && Array.isArray(sale.items)) {
      sale.items = sale.items.map(i => ({ ...i, deliveredQty: i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0) }));
      for (const di of delItems) {
        let rem = Number(di.qty || 0);
        if (rem <= 0) continue;
        if (di.lineIndex !== undefined && sale.items[di.lineIndex]?.productId === di.productId) {
          const ln = sale.items[di.lineIndex];
          const dec = Math.min(Number(ln.deliveredQty || 0), rem);
          ln.deliveredQty = Math.max(0, Number(ln.deliveredQty || 0) - dec);
          rem -= dec;
        }
        if (rem > 0) {
          for (const ln of sale.items) {
            if (rem <= 0) break;
            if (ln.productId === di.productId && Number(ln.deliveredQty || 0) > 0) {
              const dec = Math.min(Number(ln.deliveredQty || 0), rem);
              ln.deliveredQty = Math.max(0, Number(ln.deliveredQty || 0) - dec);
              rem -= dec;
            }
          }
        }
      }
      const st = getFulfillmentStats(sale.items);
      sale.deliveryStatus = st.status;
      if (Number(delivery.fifoCogs || 0) > 0) sale.fifoCogs = Math.max(0, Number(sale.fifoCogs || 0) - Number(delivery.fifoCogs));
      sale.orderStage = StockControl.resolveSalesStage(sale, picklists, remDels);
      await DB.save('sales', sale);
      info = { invoiceNo: sale.invoiceNo, status: st.status, orderStage: sale.orderStage, delivered: st.delivered, ordered: st.ordered };
    }
  }
  await Audit.log('DELIVERY_DELETED', 'deliveries', `Deleted ${delivery.deliveryNo}`);
  return info;
}

function buildBomPartsListHtml(bomProd, qty, allProducts, warehouses) {
  const sets = Math.max(1, Number(qty) || 1);
  return (bomProd.bom || []).map(comp => {
    const raw = allProducts.find(x => x.id === comp.productId);
    const needQty = +(Number(comp.qty || 0) * sets).toFixed(2);
    const totalStk = warehouses.reduce((s, w) => s + Number(raw?.stock?.[w.id] || 0), 0);
    return `<div class="flex justify-between gap-2 text-[10px] leading-tight"><span class="truncate text-purple-900">• ${raw?.name || comp.productId}</span><span class="whitespace-nowrap ${totalStk < needQty ? 'text-rose-600 font-bold' : 'text-slate-500'}">×${needQty} (Stk: ${totalStk})</span></div>`;
  }).join('');
}

function buildBomPreviewBox(bomProd, qty, idx, prefix, allProducts, warehouses) {
  if (!bomProd || bomProd.type !== 'bom' || !(bomProd.bom || []).length) return '';
  return `<div class="mt-1 p-1.5 rounded-lg bg-purple-50 border border-purple-200 space-y-1">
    <div class="flex justify-between items-center gap-2">
      <span class="text-[10px] font-bold text-purple-800 uppercase"><i class="fa-solid fa-layer-group mr-1"></i>BOM (${bomProd.bom.length})</span>
      <button type="button" data-${prefix}-explode="${idx}" class="px-2 py-0.5 bg-purple-600 hover:bg-purple-700 text-white rounded text-[10px] font-semibold">Explode</button>
    </div>
    <div id="${prefix}-bom-parts-${idx}" class="space-y-0.5">${buildBomPartsListHtml(bomProd, qty, allProducts, warehouses)}</div>
  </div>`;
}

async function openSalesInspector(saleId, settings, onEdit, onRefresh) {
  const [sales, payments, deliveries, picklists, returns, payMethods, products, allWarehouses] = await Promise.all([
    DB.getAll('sales'), DB.getAll('payments'), DB.getAll('deliveries'), DB.getAll('picklists').catch(() => []),
    DB.getAll('returns'), DB.getAll('paymentMethods'), DB.getAll('products'), DB.getAll('warehouses')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const s = sales.find(x => x.id === saleId);
  if (!s) return;

  const relPays = payments.filter(p => p.refNo === s.invoiceNo);
  const relDels = deliveries.filter(d => d.refDocNo === s.invoiceNo);
  const relPicks = picklists.filter(p => p.refSaleId === s.id || p.refInvoiceNo === s.invoiceNo);
  const relRets = returns.filter(r => r.refDocId === s.id || r.refDocNo === s.invoiceNo);
  const f = getFulfillmentStats(s.items || []);
  const stageId = StockControl.resolveSalesStage(s, picklists, deliveries);
  const totalCogs = Number(s.fifoCogs || f.normalized.reduce((a, i) => a + (Number(i.cost || 0) * i.deliveredQty), 0));
  const netSalesExTax = Math.max(0, Number(s.grandTotal || 0) - Number(s.tax || 0) - Number(s.deliveryFee || 0));
  const gp = netSalesExTax - totalCogs;
  const gmPct = netSalesExTax > 0 ? ((gp / netSalesExTax) * 100).toFixed(1) : '0.0';
  const delBadge = f.status === 'Delivered' ? 'bg-emerald-100 text-emerald-700' : f.status === 'Partial' ? 'bg-blue-100 text-blue-700' : 'bg-amber-100 text-amber-800';
  const barColor = f.status === 'Delivered' ? 'bg-emerald-500' : f.status === 'Partial' ? 'bg-blue-600' : 'bg-amber-400';

  Utils.openModal(`360° Sales Pipeline — ${s.invoiceNo}`, `
    <div class="space-y-4 text-xs">
      <div class="grid grid-cols-3 md:grid-cols-6 gap-1.5">
        ${buildSalesPipelineBar(stageId)}
      </div>

      <div class="p-3.5 rounded-xl border ${f.status === 'Partial' ? 'bg-blue-50/70 border-blue-200' : f.status === 'Pending' ? 'bg-amber-50/70 border-amber-200' : 'bg-emerald-50/70 border-emerald-200'}">
        <div class="flex flex-wrap justify-between items-center gap-2 mb-1.5">
          <div class="flex items-center gap-2">
            <span class="badge ${delBadge} text-xs px-2.5 py-0.5">${f.status === 'Partial' ? 'PARTIAL DELIVERY' : f.status.toUpperCase()}</span>
            <strong class="text-slate-800">Delivered ${f.delivered} / ${f.ordered} pcs</strong>
            ${f.remaining > 0 ? `<span class="badge bg-rose-100 text-rose-700 font-bold">${f.remaining} pcs Reserved (WMS)</span>` : `<span class="text-emerald-700 font-bold">All Fulfilled ✓</span>`}
          </div>
          <span class="font-bold text-slate-600">${f.pct}% (${f.linesDone}/${f.totalLines} items done)</span>
        </div>
        <div class="w-full h-2 bg-white/80 rounded-full overflow-hidden border"><div class="h-full ${barColor}" style="width:${f.pct}%"></div></div>
      </div>

      <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
        <div class="p-3 rounded-xl border ${Number(s.dueAmount) > 0 ? 'bg-amber-50 border-amber-200' : 'bg-emerald-50 border-emerald-200'}">
          <div class="text-[10px] font-bold uppercase text-slate-500">Payment</div>
          <div class="text-sm font-extrabold ${Number(s.dueAmount) > 0 ? 'text-amber-700' : 'text-emerald-700'} mt-0.5">${s.paymentStatus || 'Paid'}</div>
          <div class="text-[11px] text-slate-500">Paid: ${Utils.formatMoney(s.paidAmount)} | Due: ${Utils.formatMoney(s.dueAmount)}</div>
        </div>
        <div class="p-3 rounded-xl border bg-purple-50 border-purple-200">
          <div class="text-[10px] font-bold uppercase text-slate-500">Tier &amp; Loyalty</div>
          <div class="text-sm font-extrabold text-purple-800 mt-0.5">${s.priceTierName || 'Regular'} • +${Number(s.pointsEarned || 0)} pts</div>
          <div class="text-[11px] text-slate-500">${Number(s.pointsRedeemed || 0) > 0 ? `Used: -${s.pointsRedeemed} pts (${Utils.formatMoney(s.pointsDiscount || 0)})` : 'No pts redeemed'}</div>
        </div>
        <div class="p-3 rounded-xl border bg-slate-50">
          <div class="text-[10px] font-bold uppercase text-slate-500">Picklists / Deliveries</div>
          <div class="text-sm font-extrabold text-blue-700 mt-0.5">${relPicks.length} Pick • ${relDels.length} Del</div>
          <div class="text-[11px] text-slate-500">${relRets.length} Return(s) • ${s.deliveryMethod || 'Self-Pickup'}</div>
        </div>
        <div class="p-3 rounded-xl border bg-indigo-50 border-indigo-200">
          <div class="text-[10px] font-bold uppercase text-slate-500">Order Total</div>
          <div class="text-base font-extrabold text-indigo-800 mt-0.5">${Utils.formatMoney(s.grandTotal)}</div>
          <div class="text-[11px] text-slate-500">${s.date} • Due: ${s.dueDate || s.date}</div>
        </div>
      </div>

      <div class="border rounded-xl overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-2">Product</th><th class="p-2">Pickup WH</th><th class="p-2 text-right">Ordered</th><th class="p-2 text-right">Delivered</th><th class="p-2 text-right">Left</th><th class="p-2 text-center">Status</th><th class="p-2 text-right">Price</th><th class="p-2 text-right">Net Total</th></tr>
          </thead>
          <tbody class="divide-y">
            ${f.normalized.map(i => {
              const lNet = Math.max(0, (i.qty * Number(i.price)) - Number(i.discAmt || 0));
              const rem = Math.max(0, i.qty - i.deliveredQty);
              const lSt = i.deliveredQty <= 0 ? '<span class="badge bg-amber-100 text-amber-800">Reserved</span>' : rem > 0 ? '<span class="badge bg-blue-100 text-blue-700">Partial</span>' : '<span class="badge bg-emerald-100 text-emerald-700">Delivered ✓</span>';
              return `<tr class="${rem > 0 ? 'bg-amber-50/40' : ''}"><td class="p-2 font-semibold">${i.name}${i.sku ? `<div class="text-[10px] font-mono text-slate-400">${i.sku}</div>` : ''}</td><td class="p-2"><span class="badge bg-slate-100">${i.warehouseName || '-'}</span></td><td class="p-2 text-right font-bold">${i.qty}</td><td class="p-2 text-right font-bold text-emerald-700">${i.deliveredQty}</td><td class="p-2 text-right font-bold ${rem > 0 ? 'text-rose-600' : 'text-slate-400'}">${rem}</td><td class="p-2 text-center">${lSt}</td><td class="p-2 text-right">${Utils.formatMoney(i.price)}</td><td class="p-2 text-right font-bold">${Utils.formatMoney(lNet)}</td></tr>`;
            }).join('')}
          </tbody>
        </table>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
        <div class="space-y-2">
          ${canMargin() ? `<div class="p-3 bg-emerald-50 border border-emerald-200 rounded-xl flex justify-between items-center"><div><div class="text-[10px] font-bold uppercase text-emerald-800">FIFO Gross Profit</div><div class="text-slate-500">COGS: ${Utils.formatMoney(totalCogs)}</div></div><div class="text-right"><div class="text-base font-extrabold text-emerald-700">${Utils.formatMoney(gp)}</div><div class="font-bold text-emerald-600">GM: ${gmPct}%</div></div></div>` : ''}
          <div class="card p-3"><div class="font-bold text-slate-700 mb-1">Payments (${relPays.length})</div>${!relPays.length ? '<p class="text-slate-400">No payments yet.</p>' : relPays.map(p => `<div class="flex justify-between py-1 border-b last:border-0"><span>${p.date} • ${p.method}</span><strong class="text-emerald-600">+${Utils.formatMoney(p.amount)}</strong></div>`).join('')}</div>
          <div class="card p-3"><div class="font-bold text-slate-700 mb-1">Linked Picklists (${relPicks.length}) &amp; Deliveries (${relDels.length})</div>
            ${relPicks.map(pk => `<div class="flex justify-between items-center py-1 border-b gap-2"><div><strong class="font-mono text-purple-700">${pk.pickNo}</strong> • <span class="badge bg-purple-100 text-purple-700">${pk.status}</span></div><button type="button" data-pr-pk="${pk.id}" class="text-purple-700 font-semibold hover:underline">Print Picklist</button></div>`).join('')}
            ${!relDels.length && !relPicks.length ? '<p class="text-slate-400">No picklists or dispatches yet.</p>' : relDels.map(d => {
              const dQty = (d.items || []).reduce((a, x) => a + Number(x.qty || 0), 0);
              return `<div class="flex justify-between items-center py-1.5 border-b last:border-0 gap-2"><div><strong class="font-mono">${d.deliveryNo}</strong> (${d.date}) • <span class="badge bg-slate-100">${d.status}</span> ${dQty} pcs</div><div class="space-x-2 whitespace-nowrap"><button data-wb-rel="${d.id}" class="text-blue-600 font-semibold hover:underline">Print Doc</button>${canMod() ? `<button data-del-rel="${d.id}" class="text-rose-600 font-semibold hover:underline">Delete</button>` : ''}</div></div>`;
            }).join('')}
          </div>
        </div>
        <div class="p-3 bg-slate-50 rounded-xl border text-right space-y-1 h-fit">
          <div>Subtotal: <strong>${Utils.formatMoney(s.subtotal)}</strong></div>
          ${s.tierDisc > 0 ? `<div class="text-emerald-700">Tier Disc: -${Utils.formatMoney(s.tierDisc)}</div>` : ''}
          ${s.voucherDiscAmt > 0 ? `<div class="text-emerald-700">Voucher Disc: -${Utils.formatMoney(s.voucherDiscAmt)}</div>` : ''}
          ${s.promoDisc > 0 ? `<div class="text-purple-700">Promo Disc: -${Utils.formatMoney(s.promoDisc)}</div>` : ''}
          ${Number(s.pointsDiscount || 0) > 0 ? `<div class="text-indigo-700 font-semibold">Points Redeemed (-${s.pointsRedeemed} pts): -${Utils.formatMoney(s.pointsDiscount)}</div>` : ''}
          <div>Tax${s.taxInclusive ? ' (Incl.)' : ''}: ${Utils.formatMoney(s.tax || 0)} | Delivery: ${Utils.formatMoney(s.deliveryFee || 0)}</div>
          <div class="text-base font-extrabold text-blue-700 border-t pt-1">GRAND TOTAL: ${Utils.formatMoney(s.grandTotal)}</div>
          <div class="text-emerald-700">Paid: ${Utils.formatMoney(s.paidAmount || 0)}</div>
          ${Number(s.dueAmount) > 0 ? `<div class="font-extrabold text-rose-600">Due: ${Utils.formatMoney(s.dueAmount)}</div>` : ''}
        </div>
      </div>

      <div class="flex flex-wrap justify-end gap-2 pt-3 border-t">
        ${f.remaining > 0 ? `<button id="insp-so-pick" class="btn-secondary text-xs text-purple-700 border-purple-200 bg-purple-50/70"><i class="fa-solid fa-clipboard-list"></i> Create Picklist</button>` : ''}
        ${Number(s.dueAmount) > 0 ? `<button id="insp-so-pay" class="btn-primary text-xs bg-emerald-600"><i class="fa-solid fa-hand-holding-dollar"></i> Record Partial Payment</button>` : ''}
        ${f.remaining > 0 ? `<button id="insp-so-del" class="btn-primary text-xs bg-indigo-600"><i class="fa-solid fa-truck-fast"></i> Dispatch Remaining (${f.remaining} pcs)</button>` : ''}
        <button id="insp-so-pr" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Print Invoice</button>
        ${canMod() ? `<button id="insp-so-ed" class="btn-primary text-xs"><i class="fa-solid fa-pen"></i> Edit Order</button>` : ''}
      </div>
    </div>`, 'xl');

  document.querySelectorAll('[data-pr-pk]').forEach(b => b.onclick = () => StockControl.printPicklist(relPicks.find(x => x.id === b.dataset.prPk), settings));
  document.querySelectorAll('[data-wb-rel]').forEach(b => b.onclick = () => StockControl.printDeliveryDocument(relDels.find(x => x.id === b.dataset.wbRel), settings));
  document.querySelectorAll('[data-del-rel]').forEach(b => b.onclick = async () => {
    const del = relDels.find(x => x.id === b.dataset.delRel);
    if (!del || !confirm(`Delete Delivery ${del.deliveryNo}? Stock will be restored and ${s.invoiceNo} will roll back.`)) return;
    try {
      const info = await rollbackDeliveryAndSync(del);
      Utils.toast(`Deleted ${del.deliveryNo} → ${s.invoiceNo} is now ${info?.orderStage || info?.status || 'Updated'}`);
      await window.ERP?.refreshWmsBadges?.();
      onRefresh();
      openSalesInspector(saleId, settings, onEdit, onRefresh);
    } catch (err) { Utils.toast(`Delete failed: ${err.message}`, 'error'); }
  });
  document.getElementById('insp-so-pr').onclick = () => printSalesInvoice(s, settings);
  if (canMod()) document.getElementById('insp-so-ed').onclick = () => { Utils.closeModal(); onEdit(s); };

  const pickBtn = document.getElementById('insp-so-pick');
  if (pickBtn) {
    pickBtn.onclick = async () => {
      try {
        const pk = await StockControl.createPicklistFromSale(s, warehouses);
        Utils.toast(`Picklist ${pk.pickNo} created! Opening Picklists...`);
        await window.ERP?.refreshWmsBadges?.();
        Utils.closeModal();
        window.ERP.navigate('picklists');
      } catch (err) { Utils.toast(`Picklist failed: ${err.message}`, 'error'); }
    };
  }

  if (Number(s.dueAmount) > 0) {
    document.getElementById('insp-so-pay').onclick = () => {
      Utils.openModal(`Record Partial Payment — ${s.invoiceNo}`, `
        <form id="f-so-ppay" class="space-y-3" novalidate>
          <div class="p-3 bg-amber-50 border border-amber-200 rounded-xl text-xs"><strong>${s.customerName}</strong> • Due: <strong class="text-rose-600">${Utils.formatMoney(s.dueAmount)}</strong></div>
          <div class="grid grid-cols-2 gap-3">
            <div><label class="text-xs font-semibold">Date</label><input id="pp-date" type="date" class="input-field" value="${Utils.today()}"></div>
            <div><label class="text-xs font-semibold">Amount</label><input id="pp-amt" type="number" min="1" max="${s.dueAmount}" step="any" class="input-field" value="${s.dueAmount}"></div>
          </div>
          <div><label class="text-xs font-semibold">Method</label><select id="pp-meth" class="input-field">${payMethods.filter(m => m.active !== false && m.type !== 'Credit').map(m => `<option>${m.name}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">Remarks</label><textarea id="pp-note" rows="2" class="input-field"></textarea></div>
          <div class="flex justify-end gap-2 pt-2 border-t"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary">Confirm Payment</button></div>
        </form>`, 'md');
      document.getElementById('f-so-ppay').onsubmit = async (e) => {
        e.preventDefault();
        try {
          const amt = Number(document.getElementById('pp-amt').value) || 0;
          if (amt <= 0) return Utils.toast('Enter valid amount', 'error');
          const applied = Math.min(Number(s.dueAmount), amt);
          s.paidAmount = Number(s.paidAmount || 0) + applied;
          s.dueAmount = Math.max(0, Number(s.grandTotal) - s.paidAmount);
          s.paymentStatus = s.dueAmount <= 0 ? 'Paid' : 'Partial';
          await DB.save('sales', s);
          await DB.save('payments', { date: document.getElementById('pp-date').value || Utils.today(), refNo: s.invoiceNo, partyName: s.customerName, direction: 'IN', method: document.getElementById('pp-meth').value, amount: applied, note: document.getElementById('pp-note').value.trim() });
          Utils.closeModal(); Utils.toast(`Collected ${Utils.formatMoney(applied)}!`); onRefresh();
        } catch (err) { Utils.toast(`Payment failed: ${err.message}`, 'error'); }
      };
    };
  }

  if (f.remaining > 0) {
    document.getElementById('insp-so-del').onclick = () => {
      Utils.openModal(`Partial Delivery Dispatch — ${s.invoiceNo}`, `
        <form id="f-so-pdel" class="space-y-3" novalidate>
          <div class="grid grid-cols-1 md:grid-cols-4 gap-3 items-end">
            <div><label class="text-xs font-semibold">Dispatch Date</label><input id="pd-date" type="date" class="input-field text-xs" value="${Utils.today()}"></div>
            <div><label class="text-xs font-semibold">Driver / Courier</label><input id="pd-drv" class="input-field text-xs"></div>
            <div><label class="text-xs font-semibold">Delivery Option</label><input id="pd-meth" class="input-field text-xs" value="${s.deliveryMethod || 'Company Delivery Van'}"></div>
            <div><button type="button" id="pd-scan-btn" class="btn-secondary text-xs w-full justify-center text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode mr-1"></i> Scan to Deliver (+1)</button></div>
          </div>
          <div class="border rounded-xl overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2">Pickup WH</th><th class="p-2 text-right">Ordered</th><th class="p-2 text-right">Left</th><th class="p-2 text-center w-28">Deliver Now</th></tr></thead>
              <tbody class="divide-y">
                ${f.normalized.map((it, idx) => {
                  const rem = Math.max(0, it.qty - it.deliveredQty);
                  const prod = products.find(p => p.id === it.productId);
                  return `<tr class="${rem === 0 ? 'opacity-50' : ''}"><td class="p-2 font-semibold">${it.name}</td><td class="p-2"><select data-pdwh="${idx}" class="input-field text-xs py-1" ${rem === 0 ? 'disabled' : ''}>${warehouses.map(w => `<option value="${w.id}" ${w.id === it.warehouseId ? 'selected' : ''}>${w.code || w.name} (Stk: ${Number(prod?.stock?.[w.id] || 0)})</option>`).join('')}</select></td><td class="p-2 text-right">${it.qty}</td><td class="p-2 text-right font-bold text-rose-600">${rem}</td><td class="p-2"><input type="number" min="0" max="${rem}" step="any" value="${rem}" data-pdq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto" ${rem === 0 ? 'disabled' : ''}></td></tr>`;
                }).join('')}
              </tbody>
            </table>
          </div>
          <div><label class="text-xs font-semibold">Dispatch Notes</label><textarea id="pd-note" rows="2" class="input-field text-xs"></textarea></div>
          <div class="flex justify-end gap-2 pt-2 border-t"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary">Confirm Dispatch &amp; Delivery Doc</button></div>
        </form>`, 'lg');

      document.getElementById('pd-scan-btn').onclick = () => runScan((code) => {
        const hit = findProdByCode(products, code);
        const matchIdx = f.normalized.findIndex(it =>
          (hit && it.productId === hit.id) ||
          String(it.name || '').toLowerCase() === String(code || '').trim().toLowerCase()
        );
        if (matchIdx < 0) return Utils.toast(`Item not in this Sales Order: ${code}`, 'error');
        const inp = document.querySelector(`[data-pdq="${matchIdx}"]`);
        if (!inp || inp.disabled) return Utils.toast(`${f.normalized[matchIdx].name} is already fully delivered`, 'info');
        const max = Number(inp.max || 0);
        const next = Math.min(max, Number(inp.value || 0) + 1);
        inp.value = next;
        Utils.toast(`${f.normalized[matchIdx].name}: Deliver Now = ${next} / ${max}`);
      });

      document.getElementById('f-so-pdel').onsubmit = async (e) => {
        e.preventDefault();
        try {
          const dispDate = document.getElementById('pd-date').value || Utils.today();
          const dispNote = document.getElementById('pd-note').value.trim();
          const dispatchLines = [], freshProds = await DB.getAll('products');
          for (const el of document.querySelectorAll('[data-pdq]')) {
            const idx = Number(el.dataset.pdq), dq = Number(el.value || 0);
            if (dq <= 0) continue;
            const orig = f.normalized[idx], rem = Math.max(0, orig.qty - orig.deliveredQty);
            if (dq > rem) return Utils.toast(`Max remaining is ${rem} for ${orig.name}`, 'error');
            const whId = document.querySelector(`[data-pdwh="${idx}"]`).value;
            BranchGuard.assertWarehouseAccess(whId);
            const prod = freshProds.find(p => p.id === orig.productId);
            if (Number(prod?.stock?.[whId] || 0) < dq) return Utils.toast(`Insufficient stock for ${orig.name}`, 'error');
            dispatchLines.push({ lineIndex: idx, productId: orig.productId, sku: prod?.sku || orig.sku || '', name: orig.name, warehouseId: whId, warehouseName: warehouses.find(w => w.id === whId)?.name || whId, qty: dq, cost: prod?.cost || 0 });
          }
          if (!dispatchLines.length) return Utils.toast('Enter delivery qty for at least one item', 'error');

          const delNo = Utils.genDocNo('DEL');
          let batchCogs = 0; const batchBreakdown = [];
          for (const dl of dispatchLines) {
            const fRes = await FIFO.consume({ productId: dl.productId, warehouseId: dl.warehouseId, qty: dl.qty, fallbackCost: dl.cost });
            batchCogs += fRes.totalCost; batchBreakdown.push(...fRes.breakdown); dl.cost = fRes.avgUnitCost;
            const p = freshProds.find(x => x.id === dl.productId);
            if (p) { p.stock[dl.warehouseId] = Number(p.stock[dl.warehouseId] || 0) - dl.qty; await DB.save('products', p); }
            f.normalized[dl.lineIndex].deliveredQty += dl.qty;
            f.normalized[dl.lineIndex].fifoLineCost = Number(f.normalized[dl.lineIndex].fifoLineCost || 0) + fRes.totalCost;
            await WMSEngine.logMovement({
              type: 'OUT', date: dispDate, warehouseId: dl.warehouseId, warehouseName: dl.warehouseName,
              product: p || { id: dl.productId, name: dl.name, sku: dl.sku }, qty: dl.qty,
              refType: 'SO', refDocNo: `${s.invoiceNo} (${delNo})`, note: dispNote || `Dispatched to ${s.customerName}`
            });
          }
          const newSt = getFulfillmentStats(f.normalized);
          s.items = f.normalized;
          s.deliveryStatus = newSt.status;
          s.orderStage = 'Shipped';
          s.fifoCogs = Number(s.fifoCogs || 0) + batchCogs;
          s.fifoBreakdown = [...(s.fifoBreakdown || []), ...batchBreakdown];
          await DB.save('sales', s);

          await DB.save('deliveries', {
            deliveryNo: delNo, trackingNo: `AWB${Date.now().toString().slice(-8)}`,
            date: dispDate,
            refDocNo: s.invoiceNo, customerName: s.customerName, customerPhone: '', address: s.deliveryAddress || '',
            method: document.getElementById('pd-meth').value.trim(), driverName: document.getElementById('pd-drv').value.trim(),
            deliveryFee: 0, codAmount: Number(s.dueAmount || 0), pieces: dispatchLines.reduce((a, x) => a + x.qty, 0),
            weightKg: 1, status: 'Dispatched', items: dispatchLines, fifoCogs: batchCogs, fifoBreakdown: batchBreakdown,
            notes: dispNote
          });
          Utils.closeModal(); Utils.toast(`Dispatched ${delNo} & synced to WMS!`);
          await window.ERP?.refreshWmsBadges?.();
          onRefresh();
        } catch (err) { Utils.toast(`Dispatch failed: ${err.message}`, 'error'); }
      };
    };
  }
}

/* =========================================================
1. PROFESSIONAL SALES ORDERS (COMPACT MODAL + PRICE TIER + BLANK KEYWORD PICKER + INCLUSIVE/EXCLUSIVE TAX)
   ========================================================= */
export async function renderSales(container) {
  const [allSales, customers, tiers, products, allWarehouses, promos, taxTiers, payTerms, payMethods, picklists, deliveries, settingsList] = await Promise.all([
    DB.getAll('sales'), DB.getAll('customers'), DB.getAll('customerTiers'), DB.getAll('products'),
    DB.getAll('warehouses'), DB.getAll('promotions'), DB.getAll('taxTiers'),
    DB.getAll('paymentTerms'), DB.getAll('paymentMethods'),
    DB.getAll('picklists').catch(() => []), DB.getAll('deliveries').catch(() => []), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const sales = BranchGuard.filterRecords(allSales);
  const settings = settingsList[0] || {};
  const loyaltyCfg = LoyaltyEngine.getConfig(settings);
  const activePromos = promos.filter(p => p.active !== false);

  const totalRev = sales.reduce((a, s) => a + Number(s.grandTotal || 0), 0);
  const totalDue = sales.reduce((a, s) => a + Number(s.dueAmount || 0), 0);
  const partialCount = sales.filter(s => getFulfillmentStats(s.items || []).status === 'Partial').length;
  const pendingCount = sales.filter(s => getFulfillmentStats(s.items || []).status === 'Pending').length;

  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Sales Orders</p><p class="text-xl font-bold text-slate-800">${sales.length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Gross Sales Value</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(totalRev)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Receivables Due (A/R)</p><p class="text-xl font-bold text-amber-600">${Utils.formatMoney(totalDue)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Partial / Reserved Orders</p><p class="text-xl font-bold text-indigo-600">${partialCount} <span class="text-xs text-amber-600">Partial</span> / ${pendingCount} <span class="text-xs text-slate-400">Hold</span></p></div>
    </div>
    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-so" class="btn-primary"><i class="fa-solid fa-file-circle-plus"></i> New Sales Order</button>
        <button id="btn-exp-so" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-so" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="so-page-size" class="input-field w-24 text-xs" title="Rows per page">
          <option value="25">25 / pg</option>
          <option value="50" selected>50 / pg</option>
          <option value="100">100 / pg</option>
          <option value="99999">All</option>
        </select>
        <select id="so-stage-flt" class="input-field w-36 text-xs">
          <option value="">All Pipeline Stages</option>
          ${SALES_PIPELINE_STAGES.map(st => `<option value="${st.id}">${st.label}</option>`).join('')}
        </select>
        <select id="so-status-flt" class="input-field w-28 text-xs"><option value="">All Pay</option><option value="Paid">Paid</option><option value="Partial">Partial</option><option value="Unpaid">Unpaid</option></select>
        <select id="so-del-flt" class="input-field w-32 text-xs"><option value="">All Delivery</option><option value="Pending">Pending</option><option value="Partial">Partial</option><option value="Delivered">Delivered</option></select>
        <input id="so-search" class="input-field w-44 sm:w-48 text-xs" placeholder="Search Invoice, Customer..." />
      </div>
    </div>
    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600"><tr><th class="p-3">Invoice / Date</th><th class="p-3">Customer &amp; Points</th><th class="p-3">Pipeline &amp; Fulfillment</th><th class="p-3">Payment Status</th><th class="p-3 text-right">Total</th><th class="p-3 text-right">Actions</th></tr></thead>
          <tbody id="so-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="so-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>`;

  const openSalesOrderModal = (existing = null, preloadedItems = null, preloadedNote = '') => {
    const defWh = BranchGuard.getDefaultWarehouseId(allWarehouses);
    const defTax = Utils.getDefaultTaxTier(taxTiers);
    const initCust = customers.find(c => c.id === (existing?.customerId || customers[0]?.id));
    const initTier = existing?.priceTierId
      ? (tiers.find(t => t.id === existing.priceTierId) || resolveCustomerTier(initCust, tiers))
      : resolveCustomerTier(initCust, tiers);

    const initItems = existing
      ? (existing.items || []).map(i => ({ ...i, deliverNowQty: i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0) }))
      : (preloadedItems
          ? preloadedItems.map(i => ({ ...i, deliverNowQty: i.deliverNowQty ?? 0 }))
          : [{ productId: '', warehouseId: defWh, qty: 1, deliverNowQty: 0, price: 0, cost: 0, discVal: 0, discType: 'amt' }]);

    const so = existing || {
      date: Utils.today(),
      customerId: customers[0]?.id || '',
      priceTierId: initTier?.id || '',
      taxTierId: defTax?.id || '',
      paymentTermId: payTerms[0]?.id || '',
      paymentMethod: payMethods[0]?.name || 'Cash',
      promoId: '',
      voucherDiscVal: 0, voucherDiscType: 'amt', pointsRedeemed: 0,
      deliveryMethod: 'Company Delivery Van', deliveryAddress: '', deliveryFee: 0,
      paidAmount: 0, note: preloadedNote
    };

    const lines = JSON.parse(JSON.stringify(initItems));
    const initSt = getFulfillmentStats(lines.filter(l => l.productId).map(l => ({ qty: l.qty, deliveredQty: l.deliverNowQty })));
    const initMode = existing
      ? (initSt.status === 'Delivered' ? 'FULL' : initSt.status === 'Pending' ? 'PENDING' : 'PARTIAL')
      : 'PENDING';
    let userEditedPaid = !!existing;
    const activePickers = [];

    Utils.openModal(existing ? `Edit Sales Order: ${so.invoiceNo}` : 'Create Sales Order', `
      <form id="f-so" class="space-y-2.5" novalidate>
        <!-- Compact 5-Col Order Header (Includes Price Tier) -->
        <div class="grid grid-cols-2 md:grid-cols-5 gap-2">
          <div><label class="text-[11px] font-semibold text-slate-600">Order Date</label><input id="so-date" type="date" class="input-field text-xs py-1.5" value="${so.date}"></div>
          <div>
            <label class="text-[11px] font-semibold text-slate-600">Customer / Member</label>
            <select id="so-cust" class="input-field text-xs py-1.5">${customers.map(c => {
              const t = resolveCustomerTier(c, tiers);
              const mPts = Number(c.pointsBalance || 0);
              return `<option value="${c.id}" data-tier="${t.id}" data-addr="${(c.address || '').replace(/"/g, '&quot;')}" ${c.id === so.customerId ? 'selected' : ''}>${c.name}${c.isMember !== false ? ` • ${mPts}p` : ''}</option>`;
            }).join('')}</select>
          </div>
          <div>
            <label class="text-[11px] font-semibold text-blue-700">Price Tier</label>
            <select id="so-tier" class="input-field text-xs py-1.5 font-semibold text-blue-800 border-blue-200">
              ${tiers.length
                ? tiers.map(t => `<option value="${t.id}" data-disc="${t.discountPct || 0}" ${t.id === (so.priceTierId || initTier?.id) ? 'selected' : ''}>${t.name}${Number(t.discountPct) > 0 ? ` (-${t.discountPct}%)` : ''}</option>`).join('')
                : `<option value="" data-disc="0">Regular (0%)</option>`}
            </select>
          </div>
          <div>
            <label class="text-[11px] font-semibold text-slate-600">Tax Tier</label>
            <select id="so-tax" class="input-field text-xs py-1.5">${taxTiers.map(t => `<option value="${t.id}" ${t.id === so.taxTierId ? 'selected' : ''}>${t.name}${t.inclusive ? ' (Incl.)' : ''}</option>`).join('')}</select>
          </div>
          <div>
            <label class="text-[11px] font-semibold text-slate-600">Payment Term</label>
            <select id="so-term" class="input-field text-xs py-1.5">${payTerms.map(t => `<option value="${t.id}" data-days="${t.days}" ${t.id === so.paymentTermId ? 'selected' : ''}>${t.name}</option>`).join('')}</select>
          </div>
        </div>

        <div id="so-credit-banner" class="hidden px-2.5 py-1.5 rounded-lg text-[11px] font-semibold border"></div>

        <!-- Single Compact Unified Bar (Line Items + Fulfillment Mode + Live WMS Status) -->
        <div class="px-2.5 py-1.5 rounded-xl bg-indigo-50/70 border border-indigo-200 flex flex-wrap items-center justify-between gap-2">
          <div class="flex flex-wrap items-center gap-2">
            <span class="text-xs font-bold text-slate-800"><i class="fa-solid fa-boxes-stacked mr-1 text-blue-600"></i>Line Items</span>
            <select id="so-fulfill-mode" class="input-field text-[11px] py-1 px-2 font-semibold text-blue-800 bg-white border-indigo-200" style="width:auto;">
              <option value="PENDING" ${initMode === 'PENDING' ? 'selected' : ''}>Reserve → WMS Outbound (Default)</option>
              <option value="PARTIAL" ${initMode === 'PARTIAL' ? 'selected' : ''}>Partial Delivery Now</option>
              <option value="FULL" ${initMode === 'FULL' ? 'selected' : ''}>Deliver All Now</option>
            </select>
          </div>
          <div id="so-del-preview" class="text-[11px] font-semibold text-indigo-800 flex items-center gap-1.5"></div>
        </div>

        <div id="so-stock-alert" class="hidden p-2 rounded-lg bg-rose-50 border border-rose-300 text-rose-700 text-xs font-semibold"></div>

        <!-- Line Items Table + Bottom Scan / Add Item Footer -->
        <div class="border rounded-xl overflow-hidden bg-white">
          <div class="overflow-x-auto max-h-64">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600 sticky top-0 z-10">
                <tr>
                  <th class="p-2 min-w-[210px]">Product (Type Keywords)</th>
                  <th class="p-2 min-w-[130px]">Pickup WH</th>
                  <th class="p-2 text-center w-20">Qty</th>
                  <th class="p-2 text-center text-blue-700 w-24">Del Now</th>
                  <th class="p-2 text-right w-28">Unit Price</th>
                  <th class="p-2 w-32">Line Disc</th>
                  <th class="p-2 text-right w-24">Net</th>
                  <th class="p-2 w-8"></th>
                </tr>
              </thead>
              <tbody id="so-lines-body" class="divide-y"></tbody>
            </table>
          </div>
          <div class="px-2.5 py-2 bg-slate-50 border-t flex flex-wrap justify-between items-center gap-2">
            <span class="text-[11px] text-slate-400">Type SKU, Name, Barcode or Category to shortlist</span>
            <div class="flex gap-1.5">
              <button type="button" id="so-scan-add" class="btn-secondary text-xs py-1 px-2.5 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode"></i> Scan</button>
              <button type="button" id="so-add-ln" class="btn-primary text-xs py-1 px-3"><i class="fa-solid fa-plus"></i> Add Item</button>
            </div>
          </div>
        </div>

        <!-- Compact Delivery & Bottom Summary Grid -->
        <div class="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-start">
          <div class="md:col-span-7 space-y-2">
            <div class="grid grid-cols-2 sm:grid-cols-3 gap-2 p-2.5 bg-slate-50 rounded-xl border">
              <div>
                <label class="text-[10px] font-semibold text-slate-600">Delivery Option</label>
                <select id="so-del-meth" class="input-field text-xs py-1"><option value="Company Delivery Van" ${so.deliveryMethod === 'Company Delivery Van' ? 'selected' : ''}>Company Delivery Van</option><option value="Self-Pickup" ${so.deliveryMethod === 'Self-Pickup' ? 'selected' : ''}>Self-Pickup</option><option value="Cross-Location Pickup" ${so.deliveryMethod === 'Cross-Location Pickup' ? 'selected' : ''}>Cross-Location Pickup</option><option value="Courier / Express" ${so.deliveryMethod === 'Courier / Express' ? 'selected' : ''}>Courier / Express</option></select>
              </div>
              <div>
                <label class="text-[10px] font-semibold text-slate-600">Delivery Fee</label>
                <input id="so-del-fee" type="number" min="0" step="any" class="input-field text-xs py-1" value="${so.deliveryFee || 0}">
              </div>
              <div class="col-span-2 sm:col-span-1">
                <label class="text-[10px] font-semibold text-slate-600">Delivery Address</label>
                <input id="so-del-addr" class="input-field text-xs py-1" value="${(so.deliveryAddress || '').replace(/"/g, '&quot;')}" placeholder="Address...">
              </div>
            </div>

            <div class="grid grid-cols-2 sm:grid-cols-4 gap-2">
              <div>
                <label class="text-[10px] font-semibold text-slate-600 block">Voucher Disc</label>
                <div class="disc-combo"><input id="so-vdisc-val" type="number" min="0" step="any" class="input-field text-xs py-1" value="${so.voucherDiscVal || 0}"><select id="so-vdisc-type" class="input-field text-xs py-1"><option value="amt" ${so.voucherDiscType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${so.voucherDiscType === 'pct' ? 'selected' : ''}>%</option></select></div>
              </div>
              <div>
                <label class="text-[10px] font-semibold text-slate-600 block">Promo</label>
                <select id="so-promo" class="input-field text-xs py-1"><option value="">-- None --</option>${activePromos.map(pr => {
                  const boost = (Number(pr.pointsMultiplier || 1) > 1 ? ` • ${pr.pointsMultiplier}x` : '') + (Number(pr.bonusPoints || 0) > 0 ? ` • +${pr.bonusPoints}p` : '');
                  return `<option value="${pr.id}" ${pr.id === so.promoId ? 'selected' : ''}>${pr.code}${boost}</option>`;
                }).join('')}</select>
              </div>
              <div>
                <label class="text-[10px] font-semibold text-slate-600 block">Payment Method</label>
                <select id="so-pm" class="input-field text-xs py-1">${payMethods.filter(m => m.active !== false).map(m => `<option value="${m.name}" ${m.name === so.paymentMethod ? 'selected' : ''}>${m.name}</option>`).join('')}</select>
              </div>
              <div>
                <label class="text-[10px] font-semibold text-slate-600 block">Paid Now</label>
                <input id="so-paid" type="number" min="0" step="any" class="input-field text-xs py-1 font-bold" value="${so.paidAmount || 0}">
              </div>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-2 gap-2 items-start">
              <div id="so-loyalty-box" class="${loyaltyCfg.enabled ? '' : 'hidden'} p-2 rounded-xl bg-purple-50/70 border border-purple-200 space-y-1 text-[11px]">
                <div class="flex justify-between items-center">
                  <span class="font-bold text-purple-900"><i class="fa-solid fa-crown text-amber-500 mr-1"></i>Points</span>
                  <span id="so-mbr-bal-lbl" class="font-bold text-indigo-700">0 pts</span>
                </div>
                <div class="flex gap-1 items-center">
                  <input id="so-redeem-pts" type="number" min="0" step="1" class="input-field text-xs py-0.5 flex-1" value="${so.pointsRedeemed || 0}" placeholder="Redeem pts" />
                  <button type="button" id="so-redeem-max-btn" class="btn-secondary text-[10px] py-0.5 px-2 text-purple-700 border-purple-300 shrink-0">Max</button>
                </div>
                <div id="so-earn-preview" class="text-[10px] text-purple-800 font-semibold"></div>
              </div>
              <div class="${loyaltyCfg.enabled ? '' : 'sm:col-span-2'}">
                <label class="text-[10px] font-semibold text-slate-600">Remarks</label>
                <input id="so-note" class="input-field text-xs py-1.5" value="${(so.note || '').replace(/"/g, '&quot;')}" placeholder="Order notes..." />
              </div>
            </div>
          </div>

          <div id="so-summary" class="md:col-span-5 p-3 bg-blue-50/70 rounded-xl border border-blue-200 text-right text-xs space-y-1"></div>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" id="btn-so-submit" class="btn-primary"><i class="fa-solid fa-check"></i> Save Sales Order</button>
        </div>
      </form>`, 'xl');

    const getSelectedTierObj = () => {
      const tid = document.getElementById('so-tier')?.value;
      return tiers.find(t => t.id === tid) || { id: tid || '', name: 'Regular', discountPct: 0 };
    };

    const getSelectedTaxObj = () => {
      const id = document.getElementById('so-tax')?.value;
      return taxTiers.find(t => t.id === id) || null;
    };

    const getEffectiveCustomer = () => {
      const custId = document.getElementById('so-cust').value;
      const raw = customers.find(c => c.id === custId);
      if (!raw) return null;
      const eff = LoyaltyEngine.ensureMemberFields(raw, loyaltyCfg);
      if (existing && existing.customerId === raw.id) {
        eff.pointsBalance = Math.max(0, eff.pointsBalance + Number(existing.pointsRedeemed || 0) - Number(existing.pointsEarned || 0));
      }
      return eff;
    };

    const refreshCreditBanner = async () => {
      const custId = document.getElementById('so-cust').value;
      const box = document.getElementById('so-credit-banner');
      if (!custId || !box) return;
      try {
        const info = await getSafeCreditSummary(custId, existing?.id || null);
        if (!info.hasLimit) { box.classList.add('hidden'); return; }
        const cls = info.available <= 0 ? 'bg-rose-50 border-rose-300 text-rose-700' : 'bg-amber-50 border-amber-200 text-amber-800';
        box.className = `px-2.5 py-1.5 rounded-lg text-[11px] font-semibold border flex justify-between ${cls}`;
        box.innerHTML = `<span><i class="fa-solid fa-shield-halved mr-1"></i>Credit Limit: ${Utils.formatMoney(info.creditLimit)} | A/R: ${Utils.formatMoney(info.currentDue)}</span><span>Available: ${Utils.formatMoney(info.available)}</span>`;
      } catch (_) {
        box.classList.add('hidden');
      }
    };

    const getAvail = (prodId, whId) => {
      if (!prodId) return 0;
      const prod = products.find(p => p.id === prodId);
      const st = StockControl.getAvailableForSale(prod, whId, allSales, existing?.id || null);
      let avail = st.onHand;
      if (existing) avail += (existing.items || []).filter(i => i.productId === prodId && i.warehouseId === whId).reduce((a, b) => a + Number(b.deliveredQty !== undefined ? b.deliveredQty : b.qty), 0);
      return avail;
    };

    let lastMaxRedeemable = 0;

    const updateTotalsOnly = () => {
      const selTier = getSelectedTierObj();
      const tierPct = Number(selTier?.discountPct || 0);
      const taxObj = getSelectedTaxObj();
      const promo = activePromos.find(p => p.id === document.getElementById('so-promo').value);
      const deliveryFee = Number(document.getElementById('so-del-fee').value || 0);
      const vDiscVal = Number(document.getElementById('so-vdisc-val').value || 0);
      const vDiscType = document.getElementById('so-vdisc-type').value;
      const orderDate = document.getElementById('so-date').value || Utils.today();
      let subtotal = 0, totalLineDisc = 0, tierDisc = 0, estCost = 0, totalOrdQty = 0, totalDelNow = 0;
      const stockErrors = [], whUsage = {};

      lines.forEach((l, idx) => {
        const prod = l.productId ? products.find(p => p.id === l.productId) : null;
        l.cost = Number(prod?.cost || 0);
        const qty = prod ? Math.max(0, Number(l.qty) || 0) : 0;
        const delNow = prod ? Math.min(qty, Math.max(0, Number(l.deliverNowQty) || 0)) : 0;
        if (prod) l.deliverNowQty = delNow;
        totalOrdQty += qty; totalDelNow += delNow;
        const gross = qty * (Number(l.price) || 0);
        l.discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
        const net = Math.max(0, gross - l.discAmt);
        subtotal += net; totalLineDisc += l.discAmt; estCost += qty * l.cost;
        if (prod && !l.isCustomTierPrice) tierDisc += net * (tierPct / 100);

        const cell = document.getElementById(`so-lt-${idx}`);
        if (cell) cell.textContent = Utils.formatMoney(net);
        const remHint = document.getElementById(`so-rem-${idx}`), rem = Math.max(0, qty - delNow);
        if (remHint) {
          remHint.textContent = !prod ? '' : delNow === 0 ? `WMS (${qty})` : rem > 0 ? `Left: ${rem}` : 'Full ✓';
          remHint.className = `text-[9px] font-bold text-center ${rem > 0 ? 'text-amber-700' : 'text-emerald-600'}`;
        }
        const bomBox = document.getElementById(`so-bom-parts-${idx}`);
        if (bomBox && prod?.type === 'bom') bomBox.innerHTML = buildBomPartsListHtml(prod, qty, products, warehouses);
        const rowEl = document.getElementById(`so-tr-${idx}`);
        if (prod && delNow > 0) {
          const avail = getAvail(l.productId, l.warehouseId), key = `${l.productId}__${l.warehouseId}`;
          whUsage[key] = (whUsage[key] || 0) + delNow;
          const isShort = whUsage[key] > avail;
          if (rowEl) rowEl.classList.toggle('bg-rose-50', isShort);
          if (isShort) stockErrors.push(`"${prod?.name}" short in ${warehouses.find(w => w.id === l.warehouseId)?.name || l.warehouseId} (Need ${whUsage[key]}, Have ${avail})`);
        } else if (rowEl) rowEl.classList.remove('bg-rose-50');
      });

      const remTotal = Math.max(0, totalOrdQty - totalDelNow);
      const badgeHtml = totalDelNow <= 0
        ? `<span class="badge bg-amber-100 text-amber-800"><i class="fa-solid fa-truck-fast mr-1"></i>WMS Outbound (${totalOrdQty} pcs)</span>`
        : remTotal > 0
          ? `<span class="badge bg-blue-600 text-white">Del Now: ${totalDelNow} • WMS: ${remTotal}</span>`
          : `<span class="badge bg-emerald-600 text-white">Deliver All (${totalDelNow} pcs)</span>`;
      document.getElementById('so-del-preview').innerHTML = badgeHtml;

      const alertBox = document.getElementById('so-stock-alert');
      if (stockErrors.length) { alertBox.classList.remove('hidden'); alertBox.innerHTML = stockErrors.map(e => `• ${e}`).join('<br/>'); } else alertBox.classList.add('hidden');

      const afterTier = Math.max(0, subtotal - tierDisc);
      const voucherDiscAmt = Utils.calcDiscount(afterTier, vDiscVal, vDiscType);
      const afterVoucher = Math.max(0, afterTier - voucherDiscAmt);
      const promoDisc = (promo && subtotal >= Number(promo.minSpend || 0) && Number(promo.value || 0) > 0)
        ? (promo.type === 'percent' ? afterVoucher * (Number(promo.value) / 100) : Number(promo.value))
        : 0;
      const beforePoints = Math.max(0, afterVoucher - promoDisc);

      const effCust = getEffectiveCustomer();
      const reqRedeem = Math.max(0, Math.floor(Number(document.getElementById('so-redeem-pts')?.value || 0)));
      const redCheck = LoyaltyEngine.validateRedemption({ requestedPoints: reqRedeem, customer: effCust, payableAmount: beforePoints, settings });
      const maxCheck = LoyaltyEngine.validateRedemption({ requestedPoints: effCust?.pointsBalance || 0, customer: effCust, payableAmount: beforePoints, settings });
      lastMaxRedeemable = maxCheck.maxAllowedPoints;

      const pointsRedeemed = redCheck.validPoints;
      const pointsDiscount = redCheck.discountAmount;
      const taxable = Math.max(0, beforePoints - pointsDiscount);
      const taxCalc = Utils.calcTax(taxable, taxObj);
      const tax = taxCalc.taxAmount;
      const grandTotal = Math.round(taxCalc.totalWithTax + deliveryFee);

      const earnPreview = LoyaltyEngine.calculateEarnPreview({ netSpend: taxCalc.netBeforeTax, customer: effCust, selectedPromo: promo, allPromos: activePromos, date: orderDate, settings });

      const balLbl = document.getElementById('so-mbr-bal-lbl');
      const earnLbl = document.getElementById('so-earn-preview');
      if (balLbl) {
        balLbl.textContent = effCust && effCust.isMember !== false
          ? `${effCust.memberTier} • ${effCust.pointsBalance.toLocaleString()} pts`
          : 'Non-Member';
      }
      if (earnLbl) {
        if (!effCust || effCust.isMember === false) earnLbl.textContent = 'Select a Member for points.';
        else earnLbl.innerHTML = `<span class="text-emerald-700">+${earnPreview.totalPoints} pts</span>${redCheck.reason ? ` <span class="text-rose-600">(${redCheck.reason})</span>` : ''}`;
      }

      if (!userEditedPaid) document.getElementById('so-paid').value = document.getElementById('so-pm').value.toLowerCase().includes('credit') ? 0 : grandTotal;
      const estGp = taxCalc.netBeforeTax - estCost, estGm = taxCalc.netBeforeTax > 0 ? ((estGp / taxCalc.netBeforeTax) * 100).toFixed(1) : '0.0';

      document.getElementById('so-summary').innerHTML = `
        <div class="flex justify-between"><span>Subtotal:</span><strong>${Utils.formatMoney(subtotal)}</strong></div>
        ${tierDisc > 0 ? `<div class="flex justify-between text-emerald-700"><span>${selTier.name} Disc (${tierPct}%):</span><span>-${Utils.formatMoney(tierDisc)}</span></div>` : ''}
        ${voucherDiscAmt > 0 ? `<div class="flex justify-between text-emerald-700"><span>Voucher Disc:</span><span>-${Utils.formatMoney(voucherDiscAmt)}</span></div>` : ''}
        ${promoDisc > 0 ? `<div class="flex justify-between text-purple-700"><span>Promo Disc:</span><span>-${Utils.formatMoney(promoDisc)}</span></div>` : ''}
        ${pointsDiscount > 0 ? `<div class="flex justify-between text-indigo-700 font-semibold"><span>Points (-${pointsRedeemed} pts):</span><span>-${Utils.formatMoney(pointsDiscount)}</span></div>` : ''}
        <div class="flex justify-between"><span>Tax (${taxCalc.rate}%${taxCalc.inclusive ? ' Incl.' : ''}) + Del:</span><span>${Utils.formatMoney(tax + deliveryFee)}</span></div>
        <div class="flex justify-between text-sm font-extrabold text-blue-700 pt-1 border-t border-blue-200"><span>Grand Total:</span><span>${Utils.formatMoney(grandTotal)}</span></div>
        ${earnPreview.totalPoints > 0 ? `<div class="text-[10px] font-bold text-purple-700">Earn: +${earnPreview.totalPoints} pts</div>` : ''}
        ${canMargin() ? `<div class="text-[10px] font-bold text-emerald-700">Est. GP: ${Utils.formatMoney(estGp)} (${estGm}% GM)</div>` : ''}`;

      return {
        subtotal, totalLineDisc, tierDisc, voucherDiscVal: vDiscVal, voucherDiscType: vDiscType,
        voucherDiscAmt, promoDisc, pointsRedeemed, pointsDiscount,
        pointsEarned: earnPreview.totalPoints,
        pointsPromoNote: earnPreview.appliedPromoNames.join(', '),
        tax, taxInclusive: taxCalc.inclusive, deliveryFee, grandTotal, stockErrors
      };
    };

    const renderLines = (syncTierPrices = false, focusIndex = -1) => {
      activePickers.forEach(pk => pk?.destroy?.());
      activePickers.length = 0;

      const tierId = document.getElementById('so-tier')?.value || '';
      const tbody = document.getElementById('so-lines-body');
      tbody.innerHTML = !lines.length
        ? `<tr><td colspan="8" class="p-4 text-center text-slate-400">Click "+ Add Item" or "Scan" below.</td></tr>`
        : lines.map((l, idx) => {
            const prod = l.productId ? products.find(p => p.id === l.productId) : null;
            if (prod && (syncTierPrices || l.price === undefined)) {
              const tp = getTierUnitPrice(prod, tierId);
              l.price = tp.price;
              l.isCustomTierPrice = tp.isCustom;
            }
            return `<tr id="so-tr-${idx}" class="align-top">
              <td class="p-1.5">
                <div id="so-pp-${idx}"></div>
                ${l.fromBom ? `<span class="inline-block mt-0.5 text-[10px] text-purple-600 font-semibold">BOM: ${l.fromBom}</span>` : ''}
                ${buildBomPreviewBox(prod, l.qty, idx, 'so', products, warehouses)}
              </td>
              <td class="p-1.5">
                <select data-sw="${idx}" class="input-field text-xs py-1">
                  ${warehouses.map(w => `<option value="${w.id}" ${w.id === l.warehouseId ? 'selected' : ''}>${w.code || w.name}${prod ? ` (${getAvail(l.productId, w.id)})` : ''}</option>`).join('')}
                </select>
              </td>
              <td class="p-1.5"><input type="number" min="1" step="any" data-sq="${idx}" class="input-field line-qty-input text-xs py-1 text-center" value="${l.qty}"></td>
              <td class="p-1.5"><input type="number" min="0" max="${l.qty}" step="any" data-sdn="${idx}" class="input-field line-qty-input text-xs py-1 text-center border-blue-300 font-bold text-blue-700" value="${l.deliverNowQty ?? 0}"><div id="so-rem-${idx}" class="text-[9px] text-center"></div></td>
              <td class="p-1.5"><input type="number" min="0" step="any" data-spr="${idx}" class="input-field line-price-input text-xs py-1 text-right" value="${l.price || 0}"></td>
              <td class="p-1.5"><div class="disc-combo"><input type="number" min="0" step="any" data-sdv="${idx}" class="input-field text-xs py-1" value="${l.discVal || 0}"><select data-sdt="${idx}" class="input-field text-xs py-1"><option value="amt" ${l.discType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${l.discType === 'pct' ? 'selected' : ''}>%</option></select></div></td>
              <td class="p-1.5 text-right font-bold whitespace-nowrap pt-2" id="so-lt-${idx}">0</td>
              <td class="p-1.5 text-center pt-1.5"><button type="button" data-srm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
            </tr>`;
          }).join('');

      lines.forEach((l, idx) => {
        const host = document.getElementById(`so-pp-${idx}`);
        if (!host) return;
        const pk = Utils.mountProductPicker(host, {
          products,
          selectedId: l.productId || '',
          placeholder: 'Type SKU, Name, Barcode...',
          metaFn: (p) => {
            const tot = warehouses.reduce((s, w) => s + getAvail(p.id, w.id), 0);
            return `${p.sku || '-'} • Stk: ${tot} • ${Utils.formatMoney(getTierUnitPrice(p, tierId).price)}`;
          },
          onSelect: (p) => {
            if (!p) {
              lines[idx].productId = '';
              lines[idx].price = 0;
              lines[idx].cost = 0;
              updateTotalsOnly();
              return;
            }
            const bestWh = warehouses.find(w => getAvail(p.id, w.id) > 0) || warehouses[0];
            const tp = getTierUnitPrice(p, document.getElementById('so-tier')?.value || '');
            const mode = document.getElementById('so-fulfill-mode').value;
            lines[idx] = {
              ...lines[idx],
              productId: p.id,
              warehouseId: bestWh?.id || defWh,
              price: tp.price,
              isCustomTierPrice: tp.isCustom,
              cost: p.cost || 0,
              deliverNowQty: mode === 'FULL' ? Number(lines[idx].qty || 1) : (mode === 'PENDING' ? 0 : lines[idx].deliverNowQty),
              fromBom: ''
            };
            renderLines(false);
          }
        });
        activePickers.push(pk);
        if (idx === focusIndex) pk?.focus();
      });

      tbody.querySelectorAll('[data-so-explode]').forEach(btn => btn.onclick = () => {
        const idx = Number(btn.dataset.soExplode), line = lines[idx], bp = products.find(p => p.id === line?.productId);
        if (!bp) return;
        const mode = document.getElementById('so-fulfill-mode').value;
        const exploded = explodeBomComponents(bp, Math.max(1, Number(line.qty) || 1), products, warehouses).map(it => {
          const tp = getTierUnitPrice(products.find(p => p.id === it.productId), tierId);
          return { ...it, deliverNowQty: mode === 'PENDING' ? 0 : it.qty, price: tp.price, isCustomTierPrice: tp.isCustom };
        });
        lines.splice(idx, 1, ...exploded); renderLines(false);
      });
      tbody.querySelectorAll('[data-sw]').forEach(el => el.onchange = () => { lines[el.dataset.sw].warehouseId = el.value; updateTotalsOnly(); });
      tbody.querySelectorAll('[data-sq]').forEach(el => el.oninput = () => {
        const idx = el.dataset.sq, q = Number(el.value) || 0, mode = document.getElementById('so-fulfill-mode').value;
        lines[idx].qty = q;
        const dnEl = tbody.querySelector(`[data-sdn="${idx}"]`);
        if (mode === 'FULL' || lines[idx].deliverNowQty > q) { lines[idx].deliverNowQty = q; if (dnEl) dnEl.value = q; }
        if (dnEl) dnEl.max = q;
        updateTotalsOnly();
      });
      tbody.querySelectorAll('[data-sdn]').forEach(el => el.oninput = () => {
        const idx = el.dataset.sdn;
        lines[idx].deliverNowQty = Math.min(Number(lines[idx].qty || 0), Math.max(0, Number(el.value) || 0));
        const st = getFulfillmentStats(lines.filter(l => l.productId).map(l => ({ qty: l.qty, deliveredQty: l.deliverNowQty })));
        document.getElementById('so-fulfill-mode').value = st.status === 'Delivered' ? 'FULL' : st.status === 'Pending' ? 'PENDING' : 'PARTIAL';
        updateTotalsOnly();
      });
      tbody.querySelectorAll('[data-spr]').forEach(el => el.oninput = () => { lines[el.dataset.spr].price = Number(el.value) || 0; lines[el.dataset.spr].isCustomTierPrice = true; updateTotalsOnly(); });
      tbody.querySelectorAll('[data-sdv]').forEach(el => el.oninput = () => { lines[el.dataset.sdv].discVal = Number(el.value) || 0; updateTotalsOnly(); });
      tbody.querySelectorAll('[data-sdt]').forEach(el => el.onchange = () => { lines[el.dataset.sdt].discType = el.value; updateTotalsOnly(); });
      tbody.querySelectorAll('[data-srm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.srm, 1); renderLines(false); });
      updateTotalsOnly();
    };

    if (!existing) document.getElementById('so-del-addr').value = document.getElementById('so-cust').selectedOptions[0]?.dataset.addr || '';
    renderLines(false);
    refreshCreditBanner();

    document.getElementById('so-fulfill-mode').onchange = (e) => {
      if (e.target.value === 'FULL') lines.forEach(l => { l.deliverNowQty = Number(l.qty || 0); });
      else if (e.target.value === 'PENDING') lines.forEach(l => { l.deliverNowQty = 0; });
      renderLines(false);
    };
    document.getElementById('so-paid').oninput = () => { userEditedPaid = true; };
    document.getElementById('so-cust').onchange = () => {
      const opt = document.getElementById('so-cust').selectedOptions[0];
      document.getElementById('so-del-addr').value = opt?.dataset.addr || '';
      if (opt?.dataset.tier && document.getElementById('so-tier')) {
        document.getElementById('so-tier').value = opt.dataset.tier;
      }
      const rInp = document.getElementById('so-redeem-pts');
      if (rInp && !existing) rInp.value = 0;
      renderLines(true);
      refreshCreditBanner();
    };
    document.getElementById('so-tier').onchange = () => renderLines(true);
    document.getElementById('so-redeem-pts').oninput = updateTotalsOnly;
    document.getElementById('so-redeem-max-btn').onclick = () => {
      document.getElementById('so-redeem-pts').value = lastMaxRedeemable;
      updateTotalsOnly();
    };
    ['so-tax', 'so-promo', 'so-pm', 'so-vdisc-type', 'so-date'].forEach(id => document.getElementById(id).onchange = () => { if (id === 'so-pm') userEditedPaid = false; updateTotalsOnly(); });
    ['so-del-fee', 'so-vdisc-val'].forEach(id => document.getElementById(id).oninput = updateTotalsOnly);

    document.getElementById('so-add-ln').onclick = () => {
      const mode = document.getElementById('so-fulfill-mode').value;
      lines.push({ productId: '', warehouseId: defWh, qty: 1, deliverNowQty: mode === 'FULL' ? 1 : 0, price: 0, cost: 0, discVal: 0, discType: 'amt' });
      renderLines(false, lines.length - 1);
    };

    document.getElementById('so-scan-add').onclick = () => runScan((code) => {
      const mbrHit = customers.find(c => c.memberCode && String(c.memberCode).toLowerCase() === String(code || '').trim().toLowerCase());
      if (mbrHit) {
        document.getElementById('so-cust').value = mbrHit.id;
        document.getElementById('so-cust').dispatchEvent(new Event('change'));
        return Utils.toast(`Selected Member: ${mbrHit.name} (${mbrHit.pointsBalance || 0} pts)`);
      }
      const m = findProdByCode(products, code);
      if (!m) return Utils.toast(`Barcode "${code}" not found`, 'error');
      const mode = document.getElementById('so-fulfill-mode').value;
      const tierId = document.getElementById('so-tier')?.value || '';
      const existingLine = lines.find(l => l.productId === m.id);
      if (existingLine) {
        existingLine.qty = Number(existingLine.qty || 0) + 1;
        if (mode === 'FULL') existingLine.deliverNowQty = existingLine.qty;
        Utils.toast(`+1 Qty: ${m.name} (Total: ${existingLine.qty})`);
        renderLines(false);
      } else {
        const bestWh = warehouses.find(w => getAvail(m.id, w.id) > 0) || warehouses[0];
        const tp = getTierUnitPrice(m, tierId);
        const blankIdx = lines.findIndex(l => !l.productId);
        const newLine = { productId: m.id, warehouseId: bestWh?.id || defWh, qty: 1, deliverNowQty: mode === 'FULL' ? 1 : 0, price: tp.price, isCustomTierPrice: tp.isCustom, cost: m.cost || 0, discVal: 0, discType: 'amt' };
        if (blankIdx >= 0) lines[blankIdx] = newLine;
        else lines.push(newLine);
        Utils.toast(`Added: ${m.name}`);
        renderLines(false);
      }
    });

    document.getElementById('f-so').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('btn-so-submit');
      try {
        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Select at least one item', 'error');
        const totals = updateTotalsOnly();
        if (totals.stockErrors.length) return Utils.toast('Insufficient stock for Deliver Now qty!', 'error');

        const date = document.getElementById('so-date').value || Utils.today();
        const dueDate = Utils.addDays(date, Number(document.getElementById('so-term').selectedOptions[0]?.dataset.days || 0));
        const cust = customers.find(c => c.id === document.getElementById('so-cust').value);
        const selTier = getSelectedTierObj();
        const method = document.getElementById('so-pm').value;
        const paidAmount = Math.min(totals.grandTotal, Math.max(0, Number(document.getElementById('so-paid').value) || 0));
        const dueAmount = Math.max(0, totals.grandTotal - paidAmount);
        const paymentStatus = dueAmount <= 0 ? 'Paid' : (paidAmount > 0 ? 'Partial' : 'Unpaid');
        const soNote = document.getElementById('so-note').value.trim();

        if (dueAmount > 0 && cust?.id) {
          const chk = await checkSafeCreditOrder({ customerId: cust.id, newDueAmount: dueAmount, excludeSaleId: existing?.id || null });
          if (!chk.allowed) {
            const msg = `Credit Limit Exceeded for ${cust.name}!\nLimit: ${Utils.formatMoney(chk.creditLimit)}\nCurrent A/R: ${Utils.formatMoney(chk.currentDue)}\nProjected Due: ${Utils.formatMoney(chk.projectedDue)} (+${Utils.formatMoney(chk.exceededBy)} over)`;
            if (!chk.isAdmin) return Utils.toast(`Blocked: Credit Limit exceeded by ${Utils.formatMoney(chk.exceededBy)}!`, 'error');
            if (!confirm(`${msg}\n\nAdmin Override: Proceed anyway?`)) return;
          }
        }

        btn.disabled = true; btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Saving...`;

        if (existing) {
          await LoyaltyEngine.reverseSalePoints(existing, settings);
          await adjustStock(existing.items, 1);
          await FIFO.reverseConsumption(existing.fifoBreakdown || []);
          await WMSEngine.removeLogsByRef(existing.invoiceNo);
          const [oldPays, oldDels] = await Promise.all([DB.getAll('payments'), DB.getAll('deliveries')]);
          for (const py of oldPays.filter(x => x.refNo === existing.invoiceNo)) await DB.remove('payments', py.id);
          for (const dl of oldDels.filter(x => x.refDocNo === existing.invoiceNo)) {
            await WMSEngine.removeLogsByRef(dl.deliveryNo);
            await DB.remove('deliveries', dl.id);
          }
        }

        const invoiceNo = existing?.invoiceNo || Utils.genDocNo('INV');
        const delNo = Utils.genDocNo('DEL');
        let fifoCogs = 0; const fifoBreakdown = [], enrichedItems = [], dispatchBatchItems = [];
        for (let idx = 0; idx < validLines.length; idx++) {
          const l = validLines[idx], prod = products.find(p => p.id === l.productId), wh = warehouses.find(w => w.id === l.warehouseId);
          BranchGuard.assertWarehouseAccess(l.warehouseId);
          const delQty = Math.min(Number(l.qty), Math.max(0, Number(l.deliverNowQty || 0)));
          const gross = Number(l.qty) * Number(l.price || 0);
          const discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
          let lineCogs = 0, unitCost = Number(prod?.cost || 0);
          if (delQty > 0) {
            const fRes = await FIFO.consume({ productId: l.productId, warehouseId: l.warehouseId, qty: delQty, fallbackCost: unitCost });
            lineCogs = fRes.totalCost; unitCost = fRes.avgUnitCost; fifoCogs += fRes.totalCost; fifoBreakdown.push(...fRes.breakdown);
            dispatchBatchItems.push({ lineIndex: idx, productId: l.productId, sku: prod?.sku || '', name: prod?.name || '', warehouseId: l.warehouseId, warehouseName: wh?.name || l.warehouseId, qty: delQty, cost: unitCost });
            await WMSEngine.logMovement({
              type: 'OUT', date, warehouseId: l.warehouseId, warehouseName: wh?.name || l.warehouseId,
              product: prod || { id: l.productId, name: l.name, sku: prod?.sku || '' }, qty: delQty,
              refType: 'SO', refDocNo: `${invoiceNo} (${delNo})`, note: soNote || `Sold to ${cust?.name || 'Walk-in'}`
            });
          }
          enrichedItems.push({ ...l, qty: Number(l.qty), deliveredQty: delQty, price: Number(l.price || 0), discAmt, sku: prod?.sku || '', name: prod?.name || '', warehouseName: wh?.name || l.warehouseId, cost: unitCost, fifoLineCost: lineCogs });
        }
        await adjustStock(enrichedItems, -1);

        const fStats = getFulfillmentStats(enrichedItems);
        const distinctWhs = [...new Set(enrichedItems.map(i => i.warehouseId))];
        const emp = window.ERP?.currentEmployee;
        const initialOrderStage = dispatchBatchItems.length ? 'Delivery Note' : 'Confirmed';

        const record = await DB.save('sales', {
          ...(existing || {}), invoiceNo, date, dueDate, warehouseId: distinctWhs[0] || defWh, isCrossLocation: distinctWhs.length > 1,
          deliveryStatus: fStats.status, orderStage: initialOrderStage, invoiceIssued: true,
          customerId: cust?.id || '', customerName: cust?.name || 'Walk-in',
          priceTierId: selTier?.id || '', priceTierName: selTier?.name || 'Regular',
          employeeId: emp?.id || '', employeeName: emp?.name || 'Admin', commissionAmount: totals.grandTotal * ((Number(emp?.commissionPct) || 0) / 100),
          taxTierId: document.getElementById('so-tax').value, taxInclusive: totals.taxInclusive,
          paymentTermId: document.getElementById('so-term').value, promoId: document.getElementById('so-promo').value,
          deliveryMethod: document.getElementById('so-del-meth').value, deliveryAddress: document.getElementById('so-del-addr').value.trim(),
          paymentMethod: method, paidAmount, dueAmount, paymentStatus, note: soNote,
          items: enrichedItems, fifoCogs, fifoBreakdown, subtotal: totals.subtotal, totalLineDisc: totals.totalLineDisc, tierDisc: totals.tierDisc,
          voucherDiscVal: totals.voucherDiscVal, voucherDiscType: totals.voucherDiscType, voucherDiscAmt: totals.voucherDiscAmt, promoDisc: totals.promoDisc,
          pointsRedeemed: totals.pointsRedeemed, pointsDiscount: totals.pointsDiscount, pointsEarned: totals.pointsEarned,
          tax: totals.tax, deliveryFee: totals.deliveryFee, grandTotal: totals.grandTotal
        });

        if (paidAmount > 0) await DB.save('payments', { date, refNo: invoiceNo, partyName: record.customerName, direction: 'IN', method, amount: paidAmount });

        if (cust?.id) {
          await LoyaltyEngine.applySalePoints({
            sale: record, customerId: cust.id, pointsEarned: totals.pointsEarned,
            pointsRedeemed: totals.pointsRedeemed, redeemDiscount: totals.pointsDiscount,
            promoNote: totals.pointsPromoNote, settings
          });
        }

        if (dispatchBatchItems.length) {
          await DB.save('deliveries', {
            deliveryNo: delNo, trackingNo: `AWB${Date.now().toString().slice(-8)}`, date, refDocNo: invoiceNo,
            customerName: record.customerName, customerPhone: cust?.phone || '', address: record.deliveryAddress || cust?.address || '',
            method: record.deliveryMethod, deliveryFee: totals.deliveryFee, codAmount: dueAmount, isCrossLocation: record.isCrossLocation,
            status: 'Pending', driverName: '', pieces: dispatchBatchItems.reduce((a, i) => a + i.qty, 0), weightKg: 1,
            items: dispatchBatchItems, fifoCogs, fifoBreakdown, notes: record.note || ''
          });
        }
        await Audit.log(existing ? 'SALE_EDITED' : 'SALE_CREATED', 'sales', `${invoiceNo} (${initialOrderStage})`);
        if (!existing) sendTelegramSaleSafe(record);
        activePickers.forEach(pk => pk?.destroy?.());
        Utils.closeModal();
        Utils.toast(fStats.status !== 'Delivered' ? `SO ${invoiceNo} reserved & sent to WMS Outbound!` : `Sales Order ${invoiceNo} saved!`);
        await window.ERP?.refreshWmsBadges?.();
        renderSales(container);
      } catch (err) {
        btn.disabled = false; btn.innerHTML = `<i class="fa-solid fa-check"></i> Save Sales Order`;
        Utils.toast(`Save failed: ${err.message}`, 'error');
      }
    };
  };

  const renderSaleRow = (s) => {
    const f = getFulfillmentStats(s.items || []);
    const stageId = StockControl.resolveSalesStage(s, picklists, deliveries);
    const stBadge = StockControl.getStageBadge(stageId, false);
    const barCls = f.status === 'Delivered' ? 'bg-emerald-500' : f.status === 'Partial' ? 'bg-blue-600' : 'bg-amber-400';
    return `<tr class="clickable-row" data-insp-so="${s.id}">
      <td class="p-3"><div class="font-mono font-bold text-slate-800">${s.invoiceNo}</div><div class="text-[11px] text-slate-400">${s.date}</div></td>
      <td class="p-3">
        <div class="font-semibold">${s.customerName}</div>
        <div class="text-[10px] text-slate-400">${f.totalLines} item(s)${s.priceTierName ? ` • ${s.priceTierName}` : ''}${Number(s.pointsEarned || 0) > 0 ? ` • <span class="text-purple-700 font-bold">+${s.pointsEarned} pts</span>` : ''}</div>
      </td>
      <td class="p-3">
        <div class="flex items-center gap-1.5 flex-wrap"><span class="badge ${stBadge.cls}">${stageId}</span><span class="text-[11px] font-bold">${f.delivered}/${f.ordered}</span>${f.remaining > 0 ? `<span class="text-[10px] font-bold text-amber-700">(${f.remaining} WMS)</span>` : ''}</div>
        <div class="w-28 h-1.5 bg-slate-200 rounded-full overflow-hidden mt-1"><div class="h-full ${barCls}" style="width:${f.pct}%"></div></div>
      </td>
      <td class="p-3"><span class="badge ${Number(s.dueAmount) > 0 ? 'bg-amber-100 text-amber-700' : 'bg-emerald-100 text-emerald-700'}">${s.paymentStatus || 'Paid'} ${Number(s.dueAmount) > 0 ? `(Due: ${Utils.formatMoney(s.dueAmount)})` : ''}</span></td>
      <td class="p-3 text-right font-bold text-blue-600 text-sm" data-sort="${s.grandTotal || 0}">${Utils.formatMoney(s.grandTotal)}</td>
      <td class="p-3 text-right whitespace-nowrap space-x-1"><button data-pr-so="${s.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>${canMod() ? `<button data-ed-so="${s.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-so="${s.id}" class="text-rose-600 px-1">Delete</button>` : ''}</td>
    </tr>`;
  };

  const drawTable = () => {
    const q = document.getElementById('so-search').value.trim().toLowerCase();
    const st = document.getElementById('so-status-flt').value;
    const df = document.getElementById('so-del-flt').value;
    const sf = document.getElementById('so-stage-flt').value;
    const list = sales.filter(s =>
      (!sf || StockControl.resolveSalesStage(s, picklists, deliveries) === sf) &&
      (!st || (s.paymentStatus || 'Paid') === st) &&
      (!df || getFulfillmentStats(s.items || []).status === df) &&
      (!q || `${s.invoiceNo} ${s.customerName}`.toLowerCase().includes(q))
    ).slice().reverse();

    const tbody = document.getElementById('so-tbody');
    const pager = document.getElementById('so-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderSaleRow,
      emptyHtml: `<tr><td colspan="6" class="p-8 text-center text-slate-400">No sales orders recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawTable(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-so]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openSalesInspector(tr.dataset.inspSo, settings, (obj) => openSalesOrderModal(obj), () => renderSales(container)); });
    tbody.querySelectorAll('[data-pr-so]').forEach(b => b.onclick = () => printSalesInvoice(sales.find(x => x.id === b.dataset.prSo), settings));
    tbody.querySelectorAll('[data-ed-so]').forEach(b => b.onclick = () => openSalesOrderModal(sales.find(x => x.id === b.dataset.edSo)));
    tbody.querySelectorAll('[data-dl-so]').forEach(b => b.onclick = async () => {
      const s = sales.find(x => x.id === b.dataset.dlSo);
      if (!s || !confirm(`Delete Sales Order ${s.invoiceNo} and restore stock, FIFO, WMS logs & loyalty points?`)) return;
      await LoyaltyEngine.reverseSalePoints(s, settings);
      await adjustStock(s.items, 1); await FIFO.reverseConsumption(s.fifoBreakdown || []);
      await WMSEngine.removeLogsByRef(s.invoiceNo);
      const [pays, dels] = await Promise.all([DB.getAll('payments'), DB.getAll('deliveries')]);
      for (const py of pays.filter(x => x.refNo === s.invoiceNo)) await DB.remove('payments', py.id);
      for (const dl of dels.filter(x => x.refDocNo === s.invoiceNo)) {
        await WMSEngine.removeLogsByRef(dl.deliveryNo);
        await DB.remove('deliveries', dl.id);
      }
      await DB.remove('sales', s.id); Utils.toast('Sales Order deleted!');
      await window.ERP?.refreshWmsBadges?.();
      renderSales(container);
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('so-search').oninput = Utils.debounce(() => { curPage = 1; drawTable(); }, 220);
  document.getElementById('so-stage-flt').onchange = () => { curPage = 1; drawTable(); };
  document.getElementById('so-status-flt').onchange = () => { curPage = 1; drawTable(); };
  document.getElementById('so-del-flt').onchange = () => { curPage = 1; drawTable(); };
  document.getElementById('so-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawTable(); };
  document.getElementById('btn-new-so').onclick = () => openSalesOrderModal();
  document.getElementById('btn-exp-so').onclick = () => ExcelTool.exportJSON(sales.map(s => { const f = getFulfillmentStats(s.items || []); return { Invoice: s.invoiceNo, Date: s.date, Customer: s.customerName, Stage: StockControl.resolveSalesStage(s, picklists, deliveries), Fulfillment: f.status, Delivered: f.delivered, Ordered: f.ordered, Remaining: f.remaining, PointsEarned: s.pointsEarned || 0, PointsRedeemed: s.pointsRedeemed || 0, PaymentStatus: s.paymentStatus, Paid: s.paidAmount, Due: s.dueAmount, Total: s.grandTotal }; }), `Sales_Orders_${Utils.today()}.xlsx`, 'SalesOrders');
  document.getElementById('inp-imp-so').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const prod = products.find(p => p.sku === r.SKU || p.name === r.ProductName), cust = customers.find(c => c.name === r.Customer) || customers[0], wh = warehouses.find(w => w.name === r.Warehouse || w.code === r.Warehouse) || warehouses[0];
      const qty = Number(r.Qty) || 0, price = Number(r.Price) || prod?.price || 0;
      if (prod && wh && qty > 0) {
        const total = qty * price, invNo = Utils.genDocNo('INV'), d = r.Date || Utils.today();
        const fRes = await FIFO.consume({ productId: prod.id, warehouseId: wh.id, qty, fallbackCost: prod.cost || 0 });
        const items = [{ productId: prod.id, sku: prod.sku || '', name: prod.name, warehouseId: wh.id, warehouseName: wh.name, qty, deliveredQty: qty, price, cost: fRes.avgUnitCost, fifoLineCost: fRes.totalCost, discVal: 0, discType: 'amt', discAmt: 0 }];
        await adjustStock(items, -1);
        await WMSEngine.logMovement({ type: 'OUT', date: d, warehouseId: wh.id, warehouseName: wh.name, product: prod, qty, refType: 'SO', refDocNo: invNo, note: 'Excel Import' });
        await DB.save('sales', { invoiceNo: invNo, date: d, dueDate: d, warehouseId: wh.id, deliveryStatus: 'Delivered', orderStage: 'Delivered', customerId: cust?.id || '', customerName: cust?.name || 'Walk-in', paymentMethod: 'Cash', paidAmount: total, dueAmount: 0, paymentStatus: 'Paid', deliveryMethod: 'Self-Pickup', items, fifoCogs: fRes.totalCost, fifoBreakdown: fRes.breakdown, subtotal: total, tierDisc: 0, voucherDiscAmt: 0, promoDisc: 0, pointsEarned: 0, pointsRedeemed: 0, pointsDiscount: 0, tax: 0, deliveryFee: 0, grandTotal: total });
      }
    }
    renderSales(container);
  });
  drawTable();
  if (window.ERP?.pendingOrderExplosion?.targetRoute === 'sales') { const exp = window.ERP.pendingOrderExplosion; window.ERP.pendingOrderExplosion = null; openSalesOrderModal(null, exp.items, `Exploded from: ${exp.bomName}`); }
}

export function printSalesInvoice(sale, settings) {
  if (!sale) return;
  const f = getFulfillmentStats(sale.items || []);
  const hasAnyDisc = f.normalized.some(i => Number(i.discAmt || 0) > 0) || Number(sale.totalLineDisc || 0) > 0;
  const totalLineDiscSum = f.normalized.reduce((a, i) => a + Number(i.discAmt || 0), 0) || Number(sale.totalLineDisc || 0);

  Utils.printDocument({
    title: 'SALES INVOICE', docNo: sale.invoiceNo, date: sale.date, dueDate: sale.dueDate,
    statusBadge: (sale.paymentStatus || 'PAID').toUpperCase(),
    partyTitle: 'Bill To', partyName: sale.customerName,
    partyMeta: `${sale.deliveryAddress ? Utils.nl2br(sale.deliveryAddress) + '<br/>' : ''}Payment: ${sale.paymentMethod}${Number(sale.pointsEarned || 0) > 0 ? ` | Points Earned: +${sale.pointsEarned} pts` : ''}`,
    bodyHTML: `<table style="table-layout:fixed;width:100%;">
      <thead>
        <tr>
          <th style="width:42%;">Item</th>
          <th style="text-align:right;width:11%;">Qty</th>
          <th style="text-align:right;width:15%;">Price</th>
          <th style="text-align:right;width:15%;">Disc</th>
          <th style="text-align:right;width:17%;">Net</th>
        </tr>
      </thead>
      <tbody>
        ${f.normalized.map(i => {
          const dAmt = Number(i.discAmt || 0);
          const net = Math.max(0, (i.qty * Number(i.price)) - dAmt);
          return `<tr>
            <td style="word-break:break-word;overflow-wrap:anywhere;">
              <div style="font-weight:700;color:#0f172a;">${i.name}</div>
              ${i.sku ? `<div style="font-size:10px;color:#94a3b8;font-family:monospace;margin-top:1px;">SKU: ${i.sku}</div>` : ''}
            </td>
            <td style="text-align:right;font-weight:700;">${i.qty}</td>
            <td style="text-align:right;">${Utils.formatMoney(i.price)}</td>
            <td style="text-align:right;color:${dAmt > 0 ? '#047857' : '#94a3b8'};">${dAmt > 0 ? '-' + Utils.formatMoney(dAmt) : '-'}</td>
            <td style="text-align:right;font-weight:700;">${Utils.formatMoney(net)}</td>
          </tr>`;
        }).join('')}
      </tbody>
    </table>`,
    totalsHTML: `<div>Subtotal: <strong>${Utils.formatMoney(sale.subtotal)}</strong></div>${hasAnyDisc ? `<div style="color:#047857;">Line Disc: -${Utils.formatMoney(totalLineDiscSum)}</div>` : ''}${sale.tierDisc > 0 ? `<div style="color:#047857;">Tier Disc: -${Utils.formatMoney(sale.tierDisc)}</div>` : ''}${sale.voucherDiscAmt > 0 ? `<div style="color:#047857;">Voucher Disc: -${Utils.formatMoney(sale.voucherDiscAmt)}</div>` : ''}${sale.promoDisc > 0 ? `<div style="color:#6d28d9;">Promo Disc: -${Utils.formatMoney(sale.promoDisc)}</div>` : ''}${Number(sale.pointsDiscount || 0) > 0 ? `<div>Points Used (-${sale.pointsRedeemed} pts): -${Utils.formatMoney(sale.pointsDiscount)}</div>` : ''}<div>Tax${sale.taxInclusive ? ' (Incl.)' : ''}: ${Utils.formatMoney(sale.tax || 0)}</div>${sale.deliveryFee > 0 ? `<div>Delivery: ${Utils.formatMoney(sale.deliveryFee)}</div>` : ''}<div style="font-size:15px;font-weight:800;margin-top:6px;border-top:2px solid #0f172a;padding-top:4px;">TOTAL: ${Utils.formatMoney(sale.grandTotal)}</div><div>Paid: ${Utils.formatMoney(sale.paidAmount || 0)}</div>${sale.dueAmount > 0 ? `<div style="font-weight:800;color:#b91c1c;">DUE: ${Utils.formatMoney(sale.dueAmount)}</div>` : ''}`,
    settings
  });
}

/* =========================================================
2. QUOTATIONS (PRICE TIER + BLANK KEYWORD PICKER + INCLUSIVE/EXCLUSIVE TAX)
   ========================================================= */
export async function renderQuotations(container) {
  const [quotations, products, customers, tiers, allWarehouses, taxTiers, settingsList] = await Promise.all([
    DB.getAll('quotations'), DB.getAll('products'), DB.getAll('customers'), DB.getAll('customerTiers'),
    DB.getAll('warehouses'), DB.getAll('taxTiers'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const settings = settingsList[0] || {};
  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex gap-2"><button id="btn-new-qt" class="btn-primary"><i class="fa-solid fa-file-signature"></i> New Quotation</button><button id="btn-exp-qt" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button></div>
      <div class="flex gap-2 items-center">
        <select id="qt-page-size" class="input-field w-24 text-xs"><option value="25">25 / pg</option><option value="50" selected>50 / pg</option><option value="100">100 / pg</option><option value="99999">All</option></select>
        <input id="qt-search" class="input-field w-52 text-xs" placeholder="Search Quote No, Customer..." />
      </div>
    </div>
    <div class="card overflow-hidden">
      <div class="overflow-x-auto"><table class="w-full text-xs text-left"><thead class="bg-slate-50 border-b text-slate-600"><tr><th class="p-3">Quote No</th><th class="p-3">Date / Valid</th><th class="p-3">Customer</th>${canMargin() ? `<th class="p-3 text-right">GM %</th>` : ''}<th class="p-3 text-right">Total</th><th class="p-3">Status</th><th class="p-3 text-right">Actions</th></tr></thead><tbody id="qt-tbody" class="divide-y"></tbody></table></div>
      <div id="qt-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>`;

  const openQtModal = (existing = null, preloadedItems = null, preloadedNote = '') => {
    const defTax = Utils.getDefaultTaxTier(taxTiers);
    const initCust = customers.find(c => c.id === (existing?.customerId || customers[0]?.id));
    const initTier = resolveCustomerTier(initCust, tiers);

    const q = existing || {
      date: Utils.today(), validUntil: Utils.addDays(Utils.today(), 14),
      customerId: customers[0]?.id || '', priceTierId: initTier?.id || '',
      taxTierId: defTax?.id || '', voucherDiscVal: 0, voucherDiscType: 'amt',
      note: preloadedNote,
      items: preloadedItems || [{ productId: '', qty: 1, price: 0, cost: 0, discVal: 0, discType: 'amt'
