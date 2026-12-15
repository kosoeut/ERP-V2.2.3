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

// BOM-aware stock adjustment: BOM products adjust their underlying Component Parts
async function adjustStock(items, multiplier) {
  const allProds = await DB.getAll('products');
  for (const it of (items || [])) {
    const qty = Number(it.deliveredQty !== undefined ? it.deliveredQty : it.qty) || 0;
    if (qty <= 0 || !it.warehouseId) continue;
    const p = allProds.find(x => x.id === it.productId);
    if (!p) continue;

    if (p.type === 'bom' && Array.isArray(p.bom) && p.bom.length) {
      for (const comp of p.bom) {
        const raw = allProds.find(x => x.id === comp.productId);
        const partQty = Number(comp.qty || 0) * qty;
        if (raw && partQty > 0) {
          raw.stock = raw.stock || {};
          raw.stock[it.warehouseId] = Math.max(0, Number(raw.stock[it.warehouseId] || 0) + (multiplier * partQty));
          await DB.save('products', raw);
        }
      }
    } else {
      p.stock = p.stock || {};
      p.stock[it.warehouseId] = Math.max(0, Number(p.stock[it.warehouseId] || 0) + (multiplier * qty));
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
        if (di.fromBomName && di.lineIndex !== undefined && sale.items[di.lineIndex]) {
          const ln = sale.items[di.lineIndex];
          const decSets = Number(di.bomSetQty || 0);
          if (decSets > 0) {
            ln.deliveredQty = Math.max(0, Number(ln.deliveredQty || 0) - decSets);
          }
          continue;
        }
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
    return `<div class="flex justify-between gap-2 text-[10px] leading-tight"><span class="truncate text-purple-900">• ${raw?.name || comp.productId}</span><span class="whitespace-nowrap ${totalStk < needQty ? 'text-rose-600 font-bold' : 'text-slate-500'}">×${needQty} (Part Stk: ${totalStk})</span></div>`;
  }).join('');
}

// Read-only BOM preview on SO (Explodes automatically when generating Picklist & WMS Dispatch)
function buildBomPreviewBox(bomProd, qty, idx, prefix, allProducts, warehouses, allowExplodeBtn = false) {
  if (!bomProd || bomProd.type !== 'bom' || !(bomProd.bom || []).length) return '';
  return `<div class="mt-1 p-1.5 rounded-lg bg-purple-50 border border-purple-200 space-y-0.5">
    <div class="flex justify-between items-center gap-2">
      <span class="text-[10px] font-bold text-purple-800 uppercase"><i class="fa-solid fa-layer-group mr-1"></i>BOM (${bomProd.bom.length} Parts → Auto-Explodes at Picklist/WMS)</span>
      ${allowExplodeBtn ? `<button type="button" data-${prefix}-explode="${idx}" class="px-1.5 py-0.5 bg-purple-600 hover:bg-purple-700 text-white rounded text-[10px] font-semibold">Explode</button>` : ''}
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
      <div class="grid grid-cols-3 md:grid-cols-6 gap-1.5">${buildSalesPipelineBar(stageId)}</div>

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
          <div class="text-[10px] font-bold uppercase text-slate-500">Tier / Points</div>
          <div class="text-sm font-extrabold text-purple-800 mt-0.5">${s.priceTierName || 'Standard'} • +${Number(s.pointsEarned || 0)} pts</div>
          <div class="text-[11px] text-slate-500">${Number(s.pointsRedeemed || 0) > 0 ? `Used: -${s.pointsRedeemed} pts` : 'No pts redeemed'}</div>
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
              const pObj = products.find(p => p.id === i.productId);
              const lNet = Math.max(0, (i.qty * Number(i.price)) - Number(i.discAmt || 0));
              const rem = Math.max(0, i.qty - i.deliveredQty);
              const lSt = i.deliveredQty <= 0 ? '<span class="badge bg-amber-100 text-amber-800">Reserved</span>' : rem > 0 ? '<span class="badge bg-blue-100 text-blue-700">Partial</span>' : '<span class="badge bg-emerald-100 text-emerald-700">Delivered ✓</span>';
              return `<tr class="${rem > 0 ? 'bg-amber-50/40' : ''}"><td class="p-2 font-semibold">${i.name}${pObj?.type === 'bom' ? ' <span class="badge bg-purple-100 text-purple-700 text-[10px]">BOM</span>' : ''}</td><td class="p-2"><span class="badge bg-slate-100">${i.warehouseName || '-'}</span></td><td class="p-2 text-right font-bold">${i.qty}</td><td class="p-2 text-right font-bold text-emerald-700">${i.deliveredQty}</td><td class="p-2 text-right font-bold ${rem > 0 ? 'text-rose-600' : 'text-slate-400'}">${rem}</td><td class="p-2 text-center">${lSt}</td><td class="p-2 text-right">${Utils.formatMoney(i.price)}</td><td class="p-2 text-right font-bold">${Utils.formatMoney(lNet)}</td></tr>`;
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
        const pk = await StockControl.createPicklistFromSale(s, warehouses, [], products);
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
            <div><button type="button" id="pd-scan-btn" class="btn-secondary text-xs w-full justify-center text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode mr-1"></i> Scan (+1)</button></div>
          </div>
          <div class="border rounded-xl overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2">Pickup WH</th><th class="p-2 text-right">Ordered</th><th class="p-2 text-right">Left</th><th class="p-2 text-center w-28">Deliver Now</th></tr></thead>
              <tbody class="divide-y">
                ${f.normalized.map((it, idx) => {
                  const rem = Math.max(0, it.qty - it.deliveredQty);
                  const prod = products.find(p => p.id === it.productId);
                  return `<tr class="${rem === 0 ? 'opacity-50' : ''}"><td class="p-2 font-semibold">${it.name}${prod?.type === 'bom' ? ' <span class="badge bg-purple-100 text-purple-700 text-[10px]">BOM → Parts</span>' : ''}</td><td class="p-2"><select data-pdwh="${idx}" class="input-field text-xs py-1" ${rem === 0 ? 'disabled' : ''}>${warehouses.map(w => `<option value="${w.id}" ${w.id === it.warehouseId ? 'selected' : ''}>${w.code || w.name}</option>`).join('')}</select></td><td class="p-2 text-right">${it.qty}</td><td class="p-2 text-right font-bold text-rose-600">${rem}</td><td class="p-2"><input type="number" min="0" max="${rem}" step="any" value="${rem}" data-pdq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto" ${rem === 0 ? 'disabled' : ''}></td></tr>`;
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
          const lines = [];
          for (const el of document.querySelectorAll('[data-pdq]')) {
            const idx = Number(el.dataset.pdq), dq = Number(el.value || 0);
            if (dq <= 0) continue;
            const orig = f.normalized[idx], rem = Math.max(0, orig.qty - orig.deliveredQty);
            if (dq > rem) return Utils.toast(`Max remaining is ${rem} for ${orig.name}`, 'error');
            const whId = document.querySelector(`[data-pdwh="${idx}"]`).value;
            lines.push({ lineIndex: idx, qty: dq, binId: '' });
            if (whId && whId !== orig.warehouseId) {
              s.items[idx].warehouseId = whId;
              s.items[idx].warehouseName = warehouses.find(w => w.id === whId)?.name || whId;
            }
          }
          if (!lines.length) return Utils.toast('Enter delivery qty for at least one item', 'error');

          const targetWhId = document.querySelector('[data-pdwh]')?.value || s.warehouseId;
          const res = await WMSEngine.dispatchForSO({
            saleId: s.id,
            warehouseId: targetWhId,
            date: dispDate,
            driverName: document.getElementById('pd-drv').value.trim(),
            method: document.getElementById('pd-meth').value.trim(),
            note: dispNote,
            lines
          });
          Utils.closeModal(); Utils.toast(`Dispatched ${res.delivery.deliveryNo} & synced to WMS!`);
          await window.ERP?.refreshWmsBadges?.();
          onRefresh();
        } catch (err) { Utils.toast(`Dispatch failed: ${err.message}`, 'error'); }
      };
    };
  }
}

/* =========================================================
1. PROFESSIONAL SALES ORDERS (SELLS PRODUCT + BOM ONLY, NO PART/RAW)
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

  // Sellable items: Standard Products + BOM Products only (exclude Part / Raw)
  const sellableProducts = products.filter(p => p.type !== 'part');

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
          <option value="25">25 / pg</option><option value="50" selected>50 / pg</option><option value="100">100 / pg</option><option value="99999">All</option>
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
      date: Utils.today(), customerId: customers[0]?.id || '', priceTierId: initTier?.id || '',
      taxTierId: defTax?.id || taxTiers[0]?.id || '',
      paymentTermId: payTerms[0]?.id || '', paymentMethod: payMethods[0]?.name || 'Cash', promoId: '',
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
    let activePickers = [];

    const tierList = tiers.length ? tiers : [{ id: 'ct_reg', name: 'Regular', discountPct: 0 }];

    Utils.openModal(existing ? `Edit Sales Order: ${so.invoiceNo}` : 'New Sales Order', `
      <form id="f-so" class="space-y-2.5 text-xs" novalidate>
        <div class="grid grid-cols-2 md:grid-cols-5 gap-2">
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Order Date</label><input id="so-date" type="date" class="input-field text-xs py-1.5" value="${so.date}"></div>
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Customer / Member</label><select id="so-cust" class="input-field text-xs py-1.5">${customers.map(c => {
            const t = resolveCustomerTier(c, tierList);
            const mPts = Number(c.pointsBalance || 0);
            return `<option value="${c.id}" data-tier="${t.id}" data-addr="${(c.address || '').replace(/"/g, '&quot;')}" ${c.id === so.customerId ? 'selected' : ''}>${c.name}${c.isMember !== false && mPts > 0 ? ` (${mPts} pts)` : ''}</option>`;
          }).join('')}</select></div>
          <div><label class="text-[11px] font-semibold text-indigo-700 block mb-0.5"><i class="fa-solid fa-medal mr-0.5"></i>Price Tier</label><select id="so-tier" class="input-field text-xs py-1.5 font-semibold text-indigo-900">${tierList.map(t => `<option value="${t.id}" data-disc="${t.discountPct || 0}" ${t.id === (so.priceTierId || initTier?.id) ? 'selected' : ''}>${t.name}${Number(t.discountPct) > 0 ? ` (-${t.discountPct}%)` : ''}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Tax Tier</label><select id="so-tax" class="input-field text-xs py-1.5">${taxTiers.map(t => `<option value="${t.id}" data-rate="${t.rate}" data-incl="${t.inclusive ? '1' : '0'}" ${t.id === so.taxTierId ? 'selected' : ''}>${t.name} (${t.inclusive ? 'Incl.' : 'Excl.'})</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Payment Term</label><select id="so-term" class="input-field text-xs py-1.5">${payTerms.map(t => `<option value="${t.id}" data-days="${t.days}" ${t.id === so.paymentTermId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
        </div>

        <div id="so-credit-banner" class="hidden px-2.5 py-1.5 rounded-lg text-[11px] font-semibold border"></div>
        <div id="so-stock-alert" class="hidden px-2.5 py-1.5 rounded-lg bg-rose-50 border border-rose-300 text-rose-700 text-[11px] font-semibold"></div>

        <div class="border border-slate-200 rounded-xl overflow-hidden bg-white">
          <div class="px-2.5 py-1.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
            <div class="flex items-center gap-2">
              <span class="font-bold text-slate-700"><i class="fa-solid fa-boxes-stacked mr-1 text-blue-600"></i>Line Items</span>
              <select id="so-fulfill-mode" class="input-field text-[11px] py-1 px-2 font-semibold text-blue-700 bg-white" style="width:auto;">
                <option value="PENDING" ${initMode === 'PENDING' ? 'selected' : ''}>Reserve → WMS Outbound</option>
                <option value="PARTIAL" ${initMode === 'PARTIAL' ? 'selected' : ''}>Partial Delivery Now</option>
                <option value="FULL" ${initMode === 'FULL' ? 'selected' : ''}>Deliver All Now</option>
              </select>
            </div>
            <div id="so-del-preview" class="flex items-center gap-1.5 text-[11px] font-semibold text-indigo-800"></div>
          </div>

          <div class="overflow-x-auto max-h-64">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50/70 border-b text-slate-500 text-[11px]">
                <tr>
                  <th class="p-1.5 min-w-[210px]">Product / BOM (Type keyword to shortlist)</th>
                  <th class="p-1.5 w-32">Pickup WH</th>
                  <th class="p-1.5 text-center w-16">Qty</th>
                  <th class="p-1.5 text-center text-blue-700 w-16">Del Now</th>
                  <th class="p-1.5 text-right w-24">Price</th>
                  <th class="p-1.5 w-32">Line Disc</th>
                  <th class="p-1.5 text-right w-24">Net</th>
                  <th class="p-1.5 w-8"></th>
                </tr>
              </thead>
              <tbody id="so-lines-body" class="divide-y divide-slate-100"></tbody>
            </table>
          </div>

          <div class="px-2.5 py-1.5 bg-slate-50/80 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2">
            <div class="flex items-center gap-1.5">
              <button type="button" id="so-add-ln" class="btn-primary text-[11px] py-1 px-2.5"><i class="fa-solid fa-plus"></i> Add Item</button>
              <button type="button" id="so-scan-add" class="btn-secondary text-[11px] py-1 px-2.5 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode"></i> Scan QR / Barcode</button>
            </div>
            <span class="text-[10px] text-slate-400">Type SKU or Product Name in Item box to filter shortlist</span>
          </div>
        </div>

        <div class="grid grid-cols-1 lg:grid-cols-12 gap-2.5 items-start">
          <div class="lg:col-span-4 p-2.5 bg-slate-50 rounded-xl border border-slate-200 space-y-2">
            <div class="grid grid-cols-2 gap-2">
              <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Delivery Option</label><select id="so-del-meth" class="input-field text-[11px] py-1"><option value="Company Delivery Van" ${so.deliveryMethod === 'Company Delivery Van' ? 'selected' : ''}>Delivery Van</option><option value="Self-Pickup" ${so.deliveryMethod === 'Self-Pickup' ? 'selected' : ''}>Self-Pickup</option><option value="Cross-Location Pickup" ${so.deliveryMethod === 'Cross-Location Pickup' ? 'selected' : ''}>Cross-Location</option><option value="Courier / Express" ${so.deliveryMethod === 'Courier / Express' ? 'selected' : ''}>Courier</option></select></div>
              <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Delivery Fee</label><input id="so-del-fee" type="number" min="0" step="any" class="input-field text-[11px] py-1" value="${so.deliveryFee || 0}"></div>
            </div>
            <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Delivery Address</label><textarea id="so-del-addr" rows="2" class="input-field text-[11px] py-1">${so.deliveryAddress || ''}</textarea></div>
            <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Order Remarks</label><input id="so-note" class="input-field text-[11px] py-1" value="${(so.note || '').replace(/"/g, '&quot;')}" placeholder="Optional remarks..." /></div>
          </div>

          <div class="lg:col-span-4 p-2.5 bg-slate-50 rounded-xl border border-slate-200 space-y-2">
            <div class="grid grid-cols-2 gap-2">
              <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Voucher Disc</label><div class="disc-combo"><input id="so-vdisc-val" type="number" min="0" step="any" class="input-field text-[11px] py-1" value="${so.voucherDiscVal || 0}"><select id="so-vdisc-type" class="input-field text-[11px] py-1"><option value="amt" ${so.voucherDiscType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${so.voucherDiscType === 'pct' ? 'selected' : ''}>%</option></select></div></div>
              <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Promo Campaign</label><select id="so-promo" class="input-field text-[11px] py-1"><option value="">-- None --</option>${activePromos.map(pr => `<option value="${pr.id}" ${pr.id === so.promoId ? 'selected' : ''}>${pr.code} (${pr.name})</option>`).join('')}</select></div>
            </div>
            <div class="grid grid-cols-2 gap-2">
              <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Payment Method</label><select id="so-pm" class="input-field text-[11px] py-1">${payMethods.filter(m => m.active !== false).map(m => `<option value="${m.name}" ${m.name === so.paymentMethod ? 'selected' : ''}>${m.name}</option>`).join('')}</select></div>
              <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Paid Now</label><input id="so-paid" type="number" min="0" step="any" class="input-field text-[11px] py-1 font-bold" value="${so.paidAmount || 0}"></div>
            </div>
            <div id="so-loyalty-box" class="${loyaltyCfg.enabled ? '' : 'hidden'} p-2 rounded-lg bg-purple-50/80 border border-purple-200 space-y-1 text-[11px]">
              <div class="flex justify-between items-center">
                <span class="font-bold text-purple-900"><i class="fa-solid fa-crown text-amber-500 mr-1"></i>Points</span>
                <span id="so-mbr-bal-lbl" class="font-bold text-indigo-700">0 pts</span>
              </div>
              <div class="flex gap-1 items-center">
                <input id="so-redeem-pts" type="number" min="0" step="1" class="input-field text-[11px] py-0.5 flex-1" value="${so.pointsRedeemed || 0}" placeholder="Redeem pts" />
                <button type="button" id="so-redeem-max-btn" class="btn-secondary text-[10px] py-0.5 px-2 text-purple-700 border-purple-300 shrink-0">Max</button>
              </div>
              <div id="so-earn-preview" class="text-[10px] text-purple-800 font-semibold"></div>
            </div>
          </div>

          <div id="so-summary" class="lg:col-span-4 p-3 bg-blue-50/70 rounded-xl border border-blue-200 text-right text-xs space-y-1"></div>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary text-xs">${i18n.t('cancel')}</button>
          <button type="submit" id="btn-so-submit" class="btn-primary text-xs"><i class="fa-solid fa-check"></i> Save Sales Order</button>
        </div>
      </form>`, 'xl');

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
        box.innerHTML = `<span><i class="fa-solid fa-shield-halved mr-1"></i>Credit Limit: ${Utils.formatMoney(info.creditLimit)} | A/R: ${Utils.formatMoney(info.currentDue)}</span><span>Avail: ${Utils.formatMoney(info.available)}</span>`;
      } catch (_) {
        box.classList.add('hidden');
      }
    };

    const getAvail = (prodId, whId) => {
      if (!prodId) return 0;
      const prod = products.find(p => p.id === prodId);
      const st = StockControl.getAvailableForSale(prod, whId, allSales, existing?.id || null, products);
      let avail = prod?.type === 'bom' ? st.available : st.onHand;
      if (existing) avail += (existing.items || []).filter(i => i.productId === prodId && i.warehouseId === whId).reduce((a, b) => a + Number(b.deliveredQty !== undefined ? b.deliveredQty : b.qty), 0);
      return avail;
    };

    let lastMaxRedeemable = 0;

    const updateTotalsOnly = () => {
      const tierOpt = document.getElementById('so-tier').selectedOptions[0];
      const tierPct = Number(tierOpt?.dataset.disc || 0);
      const taxTierObj = taxTiers.find(t => t.id === document.getElementById('so-tax').value) || { rate: 0, inclusive: false };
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
        l.deliverNowQty = delNow; totalOrdQty += qty; totalDelNow += delNow;
        const gross = qty * (Number(l.price) || 0);
        l.discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
        const net = Math.max(0, gross - l.discAmt);
        subtotal += net; totalLineDisc += l.discAmt; estCost += qty * l.cost;
        if (prod && !l.isCustomTierPrice) tierDisc += net * (tierPct / 100);
        const cell = document.getElementById(`so-lt-${idx}`);
        if (cell) cell.textContent = prod ? Utils.formatMoney(net) : '-';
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
      const previewEl = document.getElementById('so-del-preview');
      if (previewEl) {
        previewEl.innerHTML = totalDelNow <= 0
          ? `<span class="badge bg-amber-100 text-amber-800"><i class="fa-solid fa-truck-ramp-box mr-1"></i>WMS Outbound Queue (${totalOrdQty} pcs)</span>`
          : remTotal > 0
            ? `<span class="badge bg-blue-100 text-blue-800">Partial: ${totalDelNow} Now • ${remTotal} WMS</span>`
            : `<span class="badge bg-emerald-100 text-emerald-700">Deliver Now: ${totalDelNow} pcs</span>`;
      }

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
      const taxRes = Utils.calcTax(taxable, taxTierObj);
      const tax = taxRes.taxAmount;
      const grandTotal = Math.round(taxRes.totalWithTax + deliveryFee);

      const earnPreview = LoyaltyEngine.calculateEarnPreview({ netSpend: taxRes.netBeforeTax, customer: effCust, selectedPromo: promo, allPromos: activePromos, date: orderDate, settings });

      const balLbl = document.getElementById('so-mbr-bal-lbl');
      const earnLbl = document.getElementById('so-earn-preview');
      if (balLbl) {
        balLbl.textContent = effCust && effCust.isMember !== false
          ? `${effCust.memberTier} • ${effCust.pointsBalance.toLocaleString()} pts`
          : 'Non-Member';
      }
      if (earnLbl) {
        earnLbl.innerHTML = (!effCust || effCust.isMember === false)
          ? 'Select a Member to earn/redeem.'
          : `<span class="text-emerald-700">+${earnPreview.totalPoints} pts earned</span>${redCheck.reason ? ` <span class="text-rose-600">(${redCheck.reason})</span>` : ''}`;
      }

      if (!userEditedPaid) document.getElementById('so-paid').value = document.getElementById('so-pm').value.toLowerCase().includes('credit') ? 0 : grandTotal;
      const estGp = taxRes.netBeforeTax - estCost, estGm = taxRes.netBeforeTax > 0 ? ((estGp / taxRes.netBeforeTax) * 100).toFixed(1) : '0.0';
      document.getElementById('so-summary').innerHTML = `
        <div class="flex justify-between"><span>Subtotal:</span><strong>${Utils.formatMoney(subtotal)}</strong></div>
        <div class="flex justify-between text-emerald-700"><span>Tier / Voucher Disc:</span><span>-${Utils.formatMoney(tierDisc + voucherDiscAmt)}</span></div>
        ${promoDisc > 0 ? `<div class="flex justify-between text-purple-700"><span>Promo Disc:</span><span>-${Utils.formatMoney(promoDisc)}</span></div>` : ''}
        ${pointsDiscount > 0 ? `<div class="flex justify-between text-indigo-700 font-semibold"><span>Points (-${pointsRedeemed} pts):</span><span>-${Utils.formatMoney(pointsDiscount)}</span></div>` : ''}
        <div class="flex justify-between"><span>Tax (${taxRes.rate}% ${taxRes.inclusive ? 'Incl.' : 'Excl.'}):</span><span>${Utils.formatMoney(tax)}</span></div>
        ${deliveryFee > 0 ? `<div class="flex justify-between"><span>Delivery Fee:</span><span>${Utils.formatMoney(deliveryFee)}</span></div>` : ''}
        <div class="flex justify-between text-sm font-extrabold text-blue-700 pt-1.5 border-t border-blue-200"><span>Grand Total:</span><span>${Utils.formatMoney(grandTotal)}</span></div>
        ${earnPreview.totalPoints > 0 ? `<div class="text-[10px] font-bold text-purple-700">Earn: +${earnPreview.totalPoints} pts</div>` : ''}
        ${canMargin() ? `<div class="text-[10px] font-bold text-emerald-700">Est. GP: ${Utils.formatMoney(estGp)} (${estGm}% GM)</div>` : ''}`;

      return {
        subtotal, totalLineDisc, tierDisc, voucherDiscVal: vDiscVal, voucherDiscType: vDiscType,
        voucherDiscAmt, promoDisc, pointsRedeemed, pointsDiscount,
        pointsEarned: earnPreview.totalPoints,
        pointsPromoNote: earnPreview.appliedPromoNames.join(', '),
        tax, taxInclusive: taxRes.inclusive, taxRate: taxRes.rate, deliveryFee, grandTotal, stockErrors
      };
    };

    const renderLines = (syncTierPrices = false) => {
      activePickers.forEach(pk => pk?.destroy?.());
      activePickers = [];
      const tierId = document.getElementById('so-tier').value;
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
              ${l.fromBom ? `<span class="inline-block mt-0.5 text-[10px] text-purple-600 font-semibold">Part of BOM: ${l.fromBom}</span>` : ''}
              ${buildBomPreviewBox(prod, l.qty, idx, 'so', products, warehouses, false)}
            </td>
            <td class="p-1.5"><select data-sw="${idx}" class="input-field text-[11px] py-1">${warehouses.map(w => `<option value="${w.id}" ${w.id === l.warehouseId ? 'selected' : ''}>${w.code || w.name}${prod ? ` (${getAvail(l.productId, w.id)})` : ''}</option>`).join('')}</select></td>
            <td class="p-1.5"><input type="number" min="1" step="any" data-sq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}"></td>
            <td class="p-1.5"><input type="number" min="0" max="${l.qty}" step="any" data-sdn="${idx}" class="input-field text-xs py-1 text-center border-blue-300 font-bold text-blue-700" value="${l.deliverNowQty ?? 0}"><div id="so-rem-${idx}"></div></td>
            <td class="p-1.5"><input type="number" min="0" step="any" data-spr="${idx}" class="input-field text-xs py-1 text-right" value="${l.price || 0}"></td>
            <td class="p-1.5"><div class="disc-combo"><input type="number" min="0" step="any" data-sdv="${idx}" class="input-field text-[11px] py-1" value="${l.discVal || 0}"><select data-sdt="${idx}" class="input-field text-[11px] py-1"><option value="amt" ${l.discType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${l.discType === 'pct' ? 'selected' : ''}>%</option></select></div></td>
            <td class="p-1.5 text-right font-bold whitespace-nowrap pt-2" id="so-lt-${idx}">-</td>
            <td class="p-1.5 text-center pt-1.5"><button type="button" data-srm="${idx}" class="text-rose-500 hover:text-rose-700 p-1"><i class="fa-solid fa-trash"></i></button></td>
          </tr>`;
        }).join('');

      lines.forEach((l, idx) => {
        const host = document.getElementById(`so-pp-${idx}`);
        const pk = Utils.mountProductPicker(host, {
          products: sellableProducts,
          selectedId: l.productId || '',
          placeholder: 'Type SKU, Name, Barcode...',
          metaFn: (p) => {
            const tp = getTierUnitPrice(p, document.getElementById('so-tier').value);
            if (p.type === 'bom') {
              const totCanMake = warehouses.reduce((s, w) => s + getAvail(p.id, w.id), 0);
              return `${p.sku || '-'} • ${Utils.formatMoney(tp.price)} • Can Make: ${totCanMake}`;
            }
            const tot = warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
            return `${p.sku || '-'} • ${Utils.formatMoney(tp.price)} • OH: ${tot}`;
          },
          onSelect: (p) => {
            if (!p) {
              lines[idx] = { ...lines[idx], productId: '', price: 0, cost: 0, isCustomTierPrice: false, fromBom: '' };
              return renderLines(false);
            }
            const bestWh = warehouses.find(w => getAvail(p.id, w.id) > 0) || warehouses[0];
            const tp = getTierUnitPrice(p, document.getElementById('so-tier').value);
            const mode = document.getElementById('so-fulfill-mode').value;
            const qty = Math.max(1, Number(lines[idx].qty) || 1);
            lines[idx] = {
              ...lines[idx],
              productId: p.id,
              warehouseId: bestWh?.id || defWh,
              qty,
              deliverNowQty: mode === 'FULL' ? qty : (mode === 'PENDING' ? 0 : Math.min(qty, Number(lines[idx].deliverNowQty || 0))),
              price: tp.price,
              isCustomTierPrice: tp.isCustom,
              cost: p.cost || 0,
              fromBom: ''
            };
            renderLines(false);
          }
        });
        activePickers.push(pk);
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
      if (opt?.dataset.tier) document.getElementById('so-tier').value = opt.dataset.tier;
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
      renderLines(false);
      activePickers[activePickers.length - 1]?.focus?.();
    };

    document.getElementById('so-scan-add').onclick = () => runScan((code) => {
      const mbrHit = customers.find(c => c.memberCode && String(c.memberCode).toLowerCase() === String(code || '').trim().toLowerCase());
      if (mbrHit) {
        document.getElementById('so-cust').value = mbrHit.id;
        document.getElementById('so-cust').dispatchEvent(new Event('change'));
        return Utils.toast(`Selected Member: ${mbrHit.name} (${mbrHit.pointsBalance || 0} pts)`);
      }
      const m = findProdByCode(sellableProducts, code);
      if (!m) return Utils.toast(`Code "${code}" not found`, 'error');
      const mode = document.getElementById('so-fulfill-mode').value;
      const tierId = document.getElementById('so-tier').value;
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
        const selTierObj = tierList.find(t => t.id === document.getElementById('so-tier').value);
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
        const delNo = Utils.genDocNo('DO');
        let fifoCogs = 0; const fifoBreakdown = [], enrichedItems = [], dispatchBatchItems = [];
        for (let idx = 0; idx < validLines.length; idx++) {
          const l = validLines[idx], prod = products.find(p => p.id === l.productId), wh = warehouses.find(w => w.id === l.warehouseId);
          BranchGuard.assertWarehouseAccess(l.warehouseId);
          const delQty = Math.min(Number(l.qty), Math.max(0, Number(l.deliverNowQty || 0)));
          const gross = Number(l.qty) * Number(l.price || 0);
          const discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
          let lineCogs = 0, unitCost = Number(prod?.cost || 0);

          if (delQty > 0) {
            if (prod?.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
              // BOM immediate delivery explodes into Component Parts for FIFO, WMS & Delivery Order
              for (const comp of prod.bom) {
                const raw = products.find(x => x.id === comp.productId);
                const compQty = +(Number(comp.qty || 1) * delQty).toFixed(4);
                if (compQty <= 0) continue;
                const fRes = await FIFO.consume({ productId: comp.productId, warehouseId: l.warehouseId, qty: compQty, fallbackCost: Number(raw?.cost || 0) });
                lineCogs += fRes.totalCost;
                fifoCogs += fRes.totalCost;
                fifoBreakdown.push(...fRes.breakdown);
                dispatchBatchItems.push({
                  lineIndex: idx,
                  productId: comp.productId,
                  sku: raw?.sku || '',
                  name: raw?.name || comp.productId,
                  fromBomName: prod.name || '',
                  bomSetQty: delQty,
                  warehouseId: l.warehouseId,
                  warehouseName: wh?.name || l.warehouseId,
                  qty: compQty,
                  cost: fRes.avgUnitCost
                });
                await WMSEngine.logMovement({
                  type: 'OUT', date, warehouseId: l.warehouseId, warehouseName: wh?.name || l.warehouseId,
                  product: raw || { id: comp.productId, name: comp.productId }, qty: compQty,
                  refType: 'SO', refDocNo: `${invoiceNo} (${delNo})`, note: soNote || `Exploded from BOM: ${prod.name} (${cust?.name || 'Walk-in'})`
                });
              }
              unitCost = delQty > 0 ? (lineCogs / delQty) : unitCost;
            } else {
              const fRes = await FIFO.consume({ productId: l.productId, warehouseId: l.warehouseId, qty: delQty, fallbackCost: unitCost });
              lineCogs = fRes.totalCost; unitCost = fRes.avgUnitCost; fifoCogs += fRes.totalCost; fifoBreakdown.push(...fRes.breakdown);
              dispatchBatchItems.push({ lineIndex: idx, productId: l.productId, sku: prod?.sku || '', name: prod?.name || '', warehouseId: l.warehouseId, warehouseName: wh?.name || l.warehouseId, qty: delQty, cost: unitCost });
              await WMSEngine.logMovement({
                type: 'OUT', date, warehouseId: l.warehouseId, warehouseName: wh?.name || l.warehouseId,
                product: prod || { id: l.productId, name: l.name, sku: prod?.sku || '' }, qty: delQty,
                refType: 'SO', refDocNo: `${invoiceNo} (${delNo})`, note: soNote || `Sold to ${cust?.name || 'Walk-in'}`
              });
            }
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
          priceTierId: selTierObj?.id || '', priceTierName: selTierObj?.name || 'Regular',
          employeeId: emp?.id || '', employeeName: emp?.name || 'Admin', commissionAmount: totals.grandTotal * ((Number(emp?.commissionPct) || 0) / 100),
          taxTierId: document.getElementById('so-tax').value, taxInclusive: totals.taxInclusive, taxRate: totals.taxRate,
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
      rows: list, page: curPage, pageSize, tbodyEl: tbody, pagerEl: pager, renderRow: renderSaleRow,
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
  document.getElementById('btn-exp-so').onclick = () => ExcelTool.exportJSON(sales.map(s => { const f = getFulfillmentStats(s.items || []); return { Invoice: s.invoiceNo, Date: s.date, Customer: s.customerName, PriceTier: s.priceTierName || '', Stage: StockControl.resolveSalesStage(s, picklists, deliveries), Fulfillment: f.status, Delivered: f.delivered, Ordered: f.ordered, Remaining: f.remaining, PaymentStatus: s.paymentStatus, Paid: s.paidAmount, Due: s.dueAmount, Total: s.grandTotal }; }), `Sales_Orders_${Utils.today()}.xlsx`, 'SalesOrders');
  document.getElementById('inp-imp-so').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const prod = sellableProducts.find(p => p.sku === r.SKU || p.name === r.ProductName), cust = customers.find(c => c.name === r.Customer) || customers[0], wh = warehouses.find(w => w.name === r.Warehouse || w.code === r.Warehouse) || warehouses[0];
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
  }, { preset: 'sales' });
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
2. QUOTATIONS (PRODUCT + BOM ONLY, NO PART/RAW)
   ========================================================= */
export async function renderQuotations(container) {
  const [quotations, products, customers, tiers, allWarehouses, taxTiers, settingsList] = await Promise.all([
    DB.getAll('quotations'), DB.getAll('products'), DB.getAll('customers'), DB.getAll('customerTiers'),
    DB.getAll('warehouses'), DB.getAll('taxTiers'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const settings = settingsList[0] || {};
  const sellableProducts = products.filter(p => p.type !== 'part');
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
    const tierList = tiers.length ? tiers : [{ id: 'ct_reg', name: 'Regular', discountPct: 0 }];
    const initCust = customers.find(c => c.id === (existing?.customerId || customers[0]?.id));
    const initTier = existing?.priceTierId
      ? (tierList.find(t => t.id === existing.priceTierId) || resolveCustomerTier(initCust, tierList))
      : resolveCustomerTier(initCust, tierList);

    const q = existing || {
      date: Utils.today(), validUntil: Utils.addDays(Utils.today(), 14),
      customerId: customers[0]?.id || '', priceTierId: initTier?.id || '',
      taxTierId: defTax?.id || taxTiers[0]?.id || '',
      voucherDiscVal: 0, voucherDiscType: 'amt', note: preloadedNote,
      items: preloadedItems || [{ productId: '', qty: 1, price: 0, cost: 0, discVal: 0, discType: 'amt' }]
    };
    const lines = JSON.parse(JSON.stringify(q.items || []));
    let qtPickers = [];

    Utils.openModal(existing ? `Edit Quotation: ${q.quoteNo}` : 'New Quotation', `
      <form id="f-qt" class="space-y-2.5 text-xs" novalidate>
        <div class="grid grid-cols-2 md:grid-cols-5 gap-2">
          <div><label class="text-[11px] font-semibold">Date</label><input id="qt-d" type="date" class="input-field text-xs py-1.5" value="${q.date}"></div>
          <div><label class="text-[11px] font-semibold">Valid Until</label><input id="qt-v" type="date" class="input-field text-xs py-1.5" value="${q.validUntil}"></div>
          <div><label class="text-[11px] font-semibold">Customer</label><select id="qt-c" class="input-field text-xs py-1.5">${customers.map(c => {
            const t = resolveCustomerTier(c, tierList);
            return `<option value="${c.id}" data-tier="${t.id}" ${c.id === q.customerId ? 'selected' : ''}>${c.name}</option>`;
          }).join('')}</select></div>
          <div><label class="text-[11px] font-semibold text-indigo-700">Price Tier</label><select id="qt-tier" class="input-field text-xs py-1.5 font-semibold text-indigo-900">${tierList.map(t => `<option value="${t.id}" ${t.id === (q.priceTierId || initTier?.id) ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold">Tax Tier</label><select id="qt-tx" class="input-field text-xs py-1.5">${taxTiers.map(t => `<option value="${t.id}" ${t.id === q.taxTierId ? 'selected' : ''}>${t.name} (${t.inclusive ? 'Incl.' : 'Excl.'})</option>`).join('')}</select></div>
        </div>

        <div class="border border-slate-200 rounded-xl overflow-hidden bg-white">
          <div class="overflow-x-auto max-h-64">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600 text-[11px]"><tr><th class="p-1.5 min-w-[220px]">Product / BOM (Type keyword to shortlist)</th><th class="p-1.5 text-center w-16">Qty</th><th class="p-1.5 text-right w-24">Price</th><th class="p-1.5 w-32">Line Disc</th><th class="p-1.5 text-right w-24">Net</th><th class="p-1.5 w-8"></th></tr></thead>
              <tbody id="qt-lines" class="divide-y divide-slate-100"></tbody>
            </table>
          </div>
          <div class="px-2.5 py-1.5 bg-slate-50 border-t flex gap-1.5">
            <button type="button" id="qt-add" class="btn-primary text-[11px] py-1 px-2.5"><i class="fa-solid fa-plus"></i> Add Item</button>
            <button type="button" id="qt-scan" class="btn-secondary text-[11px] py-1 px-2.5 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode"></i> Scan</button>
          </div>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-2.5 items-start">
          <div class="space-y-2">
            <div><label class="text-[11px] font-semibold block mb-0.5">Voucher Discount</label><div class="disc-combo"><input id="qt-vdv" type="number" min="0" step="any" class="input-field text-xs py-1" value="${q.voucherDiscVal || 0}"><select id="qt-vdt" class="input-field text-xs py-1"><option value="amt" ${q.voucherDiscType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${q.voucherDiscType === 'pct' ? 'selected' : ''}>%</option></select></div></div>
            <div><label class="text-[11px] font-semibold">Terms / Remarks</label><textarea id="qt-note" rows="2" class="input-field text-xs py-1">${q.note || ''}</textarea></div>
          </div>
          <div id="qt-sum" class="p-3 bg-blue-50/70 rounded-xl border border-blue-200 text-right text-xs space-y-1"></div>
        </div>
        <div class="flex justify-end gap-2 pt-2 border-t"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" id="btn-qt-submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Quotation</button></div>
      </form>`, 'xl');

    const updateQtTotalsOnly = () => {
      let subtotal = 0, cost = 0;
      lines.forEach((l, idx) => {
        const prod = l.productId ? products.find(p => p.id === l.productId) : null;
        const qty = prod ? (Number(l.qty) || 0) : 0;
        const gross = qty * (Number(l.price) || 0);
        l.discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
        const net = Math.max(0, gross - l.discAmt); subtotal += net; cost += qty * (Number(l.cost) || 0);
        const cell = document.getElementById(`qt-lt-${idx}`); if (cell) cell.textContent = prod ? Utils.formatMoney(net) : '-';
        const bomBox = document.getElementById(`qt-bom-parts-${idx}`); if (bomBox && prod?.type === 'bom') bomBox.innerHTML = buildBomPartsListHtml(prod, qty, products, warehouses);
      });
      const vdv = Number(document.getElementById('qt-vdv').value || 0), vdt = document.getElementById('qt-vdt').value;
      const voucherDiscAmt = Utils.calcDiscount(subtotal, vdv, vdt), taxable = Math.max(0, subtotal - voucherDiscAmt);
      const taxTierObj = taxTiers.find(t => t.id === document.getElementById('qt-tx').value) || { rate: 0, inclusive: false };
      const taxRes = Utils.calcTax(taxable, taxTierObj);
      const grandTotal = Math.round(taxRes.totalWithTax), gp = taxRes.netBeforeTax - cost, marginPct = taxRes.netBeforeTax > 0 ? ((gp / taxRes.netBeforeTax) * 100).toFixed(1) : '0.0';
      document.getElementById('qt-sum').innerHTML = `<div class="flex justify-between"><span>Subtotal:</span><strong>${Utils.formatMoney(subtotal)}</strong></div><div class="flex justify-between text-emerald-700"><span>Voucher Disc:</span><span>-${Utils.formatMoney(voucherDiscAmt)}</span></div><div class="flex justify-between"><span>Tax (${taxRes.rate}% ${taxRes.inclusive ? 'Incl.' : 'Excl.'}):</span><span>${Utils.formatMoney(taxRes.taxAmount)}</span></div><div class="flex justify-between text-sm font-extrabold text-blue-700 border-t pt-1"><span>Quoted Total:</span><span>${Utils.formatMoney(grandTotal)}</span></div>${canMargin() ? `<div class="text-[11px] font-bold text-emerald-700 pt-1">Est. GP: ${Utils.formatMoney(gp)} (${marginPct}% GM)</div>` : ''}`;
      return { subtotal, voucherDiscVal: vdv, voucherDiscType: vdt, voucherDiscAmt, tax: taxRes.taxAmount, taxInclusive: taxRes.inclusive, grandTotal, marginPct };
    };

    const renderQtLines = (syncTier = false) => {
      qtPickers.forEach(pk => pk?.destroy?.());
      qtPickers = [];
      const tierId = document.getElementById('qt-tier').value;
      const tbody = document.getElementById('qt-lines');
      tbody.innerHTML = !lines.length ? `<tr><td colspan="6" class="p-4 text-center text-slate-400">Click "+ Add Item" or "Scan" below.</td></tr>` :
        lines.map((l, idx) => {
          const prod = l.productId ? products.find(p => p.id === l.productId) : null;
          if (prod && syncTier) l.price = getTierUnitPrice(prod, tierId).price;
          return `<tr class="align-top"><td class="p-1.5"><div id="qt-pp-${idx}"></div>${buildBomPreviewBox(prod, l.qty, idx, 'qt', products, warehouses, true)}</td><td class="p-1.5"><input type="number" min="1" step="any" data-qq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}"></td><td class="p-1.5"><input type="number" min="0" step="any" data-qpr="${idx}" class="input-field text-xs py-1 text-right" value="${l.price || 0}"></td><td class="p-1.5"><div class="disc-combo"><input type="number" min="0" step="any" data-qdv="${idx}" class="input-field text-[11px] py-1" value="${l.discVal || 0}"><select data-qdt="${idx}" class="input-field text-[11px] py-1"><option value="amt" ${l.discType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${l.discType === 'pct' ? 'selected' : ''}>%</option></select></div></td><td class="p-1.5 text-right font-bold pt-2" id="qt-lt-${idx}">-</td><td class="p-1.5 text-center pt-1.5"><button type="button" data-qrm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td></tr>`;
        }).join('');

      lines.forEach((l, idx) => {
        const pk = Utils.mountProductPicker(document.getElementById(`qt-pp-${idx}`), {
          products: sellableProducts, selectedId: l.productId || '', placeholder: 'Type SKU, Name, Barcode...',
          onSelect: (p) => {
            if (!p) { lines[idx] = { ...lines[idx], productId: '', price: 0, cost: 0 }; return renderQtLines(false); }
            lines[idx] = { ...lines[idx], productId: p.id, price: getTierUnitPrice(p, document.getElementById('qt-tier').value).price, cost: p.cost || 0 };
            renderQtLines(false);
          }
        });
        qtPickers.push(pk);
      });

      tbody.querySelectorAll('[data-qt-explode]').forEach(btn => btn.onclick = () => {
        const idx = Number(btn.dataset.qtExplode), line = lines[idx], bp = products.find(p => p.id === line?.productId);
        if (!bp) return;
        const exploded = explodeBomComponents(bp, Math.max(1, Number(line.qty) || 1), products, warehouses).map(it => ({ ...it, price: getTierUnitPrice(products.find(p => p.id === it.productId), tierId).price }));
        lines.splice(idx, 1, ...exploded); renderQtLines(false);
      });
      tbody.querySelectorAll('[data-qq]').forEach(el => el.oninput = () => { lines[el.dataset.qq].qty = Number(el.value) || 0; updateQtTotalsOnly(); });
      tbody.querySelectorAll('[data-qpr]').forEach(el => el.oninput = () => { lines[el.dataset.qpr].price = Number(el.value) || 0; updateQtTotalsOnly(); });
      tbody.querySelectorAll('[data-qdv]').forEach(el => el.oninput = () => { lines[el.dataset.qdv].discVal = Number(el.value) || 0; updateQtTotalsOnly(); });
      tbody.querySelectorAll('[data-qdt]').forEach(el => el.onchange = () => { lines[el.dataset.qdt].discType = el.value; updateQtTotalsOnly(); });
      tbody.querySelectorAll('[data-qrm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.qrm, 1); renderQtLines(false); });
      updateQtTotalsOnly();
    };
    renderQtLines(false);

    document.getElementById('qt-c').onchange = () => {
      const tId = document.getElementById('qt-c').selectedOptions[0]?.dataset.tier;
      if (tId) document.getElementById('qt-tier').value = tId;
      renderQtLines(true);
    };
    document.getElementById('qt-tier').onchange = () => renderQtLines(true);
    document.getElementById('qt-vdv').oninput = updateQtTotalsOnly;
    document.getElementById('qt-vdt').onchange = updateQtTotalsOnly;
    document.getElementById('qt-tx').onchange = updateQtTotalsOnly;
    document.getElementById('qt-add').onclick = () => {
      lines.push({ productId: '', qty: 1, price: 0, cost: 0, discVal: 0, discType: 'amt' });
      renderQtLines(false);
      qtPickers[qtPickers.length - 1]?.focus?.();
    };
    document.getElementById('qt-scan').onclick = () => runScan((code) => {
      const m = findProdByCode(sellableProducts, code);
      if (!m) return Utils.toast(`Code "${code}" not found`, 'error');
      const existingLine = lines.find(l => l.productId === m.id);
      if (existingLine) {
        existingLine.qty = Number(existingLine.qty || 0) + 1;
        Utils.toast(`+1 Qty: ${m.name} (Total: ${existingLine.qty})`);
      } else {
        const tierId = document.getElementById('qt-tier').value;
        const blankIdx = lines.findIndex(l => !l.productId);
        const nl = { productId: m.id, qty: 1, price: getTierUnitPrice(m, tierId).price, cost: m.cost || 0, discVal: 0, discType: 'amt' };
        if (blankIdx >= 0) lines[blankIdx] = nl; else lines.push(nl);
        Utils.toast(`Added: ${m.name}`);
      }
      renderQtLines(false);
    });
    document.getElementById('f-qt').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Select at least one item', 'error');
        const cust = customers.find(c => c.id === document.getElementById('qt-c').value), t = updateQtTotalsOnly(), quoteNo = existing?.quoteNo || Utils.genDocNo('QT');
        await DB.save('quotations', {
          ...(existing || { status: 'Open' }), quoteNo, date: document.getElementById('qt-d').value || Utils.today(), validUntil: document.getElementById('qt-v').value || Utils.addDays(Utils.today(), 14),
          customerId: cust?.id || '', customerName: cust?.name || 'Walk-in', priceTierId: document.getElementById('qt-tier').value,
          taxTierId: document.getElementById('qt-tx').value, taxInclusive: t.taxInclusive, note: document.getElementById('qt-note').value.trim(),
          items: validLines.map(l => ({ ...l, qty: Number(l.qty), price: Number(l.price || 0), sku: products.find(p => p.id === l.productId)?.sku || '', name: products.find(p => p.id === l.productId)?.name || '' })),
          subtotal: t.subtotal, voucherDiscVal: t.voucherDiscVal, voucherDiscType: t.voucherDiscType, voucherDiscAmt: t.voucherDiscAmt, tax: t.tax, grandTotal: t.grandTotal, marginPct: t.marginPct
        });
        qtPickers.forEach(pk => pk?.destroy?.());
        Utils.closeModal(); Utils.toast(`Quotation ${quoteNo} saved!`); renderQuotations(container);
      } catch (err) { Utils.toast(`Save failed: ${err.message}`, 'error'); }
    };
  };

  const renderQtRow = (q) => `<tr class="clickable-row"><td class="p-3 font-mono font-bold">${q.quoteNo}</td><td class="p-3">${q.date} → ${q.validUntil}</td><td class="p-3 font-semibold">${q.customerName}</td>${canMargin() ? `<td class="p-3 text-right font-bold text-emerald-700" data-sort="${q.marginPct || 0}">${q.marginPct || 0}%</td>` : ''}<td class="p-3 text-right font-bold text-blue-600" data-sort="${q.grandTotal || 0}">${Utils.formatMoney(q.grandTotal)}</td><td class="p-3"><span class="badge ${q.status === 'Converted' ? 'bg-emerald-100 text-emerald-700' : 'bg-blue-100 text-blue-700'}">${q.status}</span></td><td class="p-3 text-right whitespace-nowrap space-x-1">${q.status !== 'Converted' ? `<button data-cv-qt="${q.id}" class="px-2 py-1 bg-emerald-600 text-white rounded text-[11px] font-semibold">To SO</button>` : ''}<button data-pr-qt="${q.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>${canMod() ? `<button data-ed-qt="${q.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-qt="${q.id}" class="text-rose-600 px-1">Delete</button>` : ''}</td></tr>`;

  const drawList = () => {
    const qStr = document.getElementById('qt-search').value.trim().toLowerCase();
    const list = quotations.filter(q => !qStr || `${q.quoteNo} ${q.customerName}`.toLowerCase().includes(qStr)).slice().reverse();
    const tbody = document.getElementById('qt-tbody');
    const pager = document.getElementById('qt-pager');
    const res = Utils.paginateTable({
      rows: list, page: curPage, pageSize, tbodyEl: tbody, pagerEl: pager, renderRow: renderQtRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No quotations found.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawList(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-ed-qt]').forEach(b => b.onclick = () => openQtModal(quotations.find(x => x.id === b.dataset.edQt)));
    tbody.querySelectorAll('[data-dl-qt]').forEach(b => b.onclick = async () => { if (confirm('Delete quotation?')) { await DB.remove('quotations', b.dataset.dlQt); renderQuotations(container); } });
    tbody.querySelectorAll('[data-pr-qt]').forEach(b => b.onclick = () => {
      const q = quotations.find(x => x.id === b.dataset.prQt);
      Utils.printDocument({ title: 'QUOTATION', docNo: q.quoteNo, date: q.date, dueDate: q.validUntil, statusBadge: (q.status || 'OPEN').toUpperCase(), partyTitle: 'Prepared For', partyName: q.customerName, partyMeta: Utils.nl2br(q.note || ''), bodyHTML: `<table><thead><tr><th>Description</th><th style="text-align:right;">Qty</th><th style="text-align:right;">Price</th><th style="text-align:right;">Total</th></tr></thead><tbody>${(q.items || []).map(i => `<tr><td><strong>${i.name}</strong>${i.sku ? `<div style="font-size:10px;color:#94a3b8;font-family:monospace;">SKU: ${i.sku}</div>` : ''}</td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.price)}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney((i.qty * i.price) - (i.discAmt || 0))}</td></tr>`).join('')}</tbody></table>`, totalsHTML: `<div>Subtotal: ${Utils.formatMoney(q.subtotal)}</div><div>Tax${q.taxInclusive ? ' (Incl.)' : ''}: ${Utils.formatMoney(q.tax || 0)}</div><div style="font-size:15px;font-weight:800;">TOTAL: ${Utils.formatMoney(q.grandTotal)}</div>`, settings, forceA4: true });
    });
    tbody.querySelectorAll('[data-cv-qt]').forEach(b => b.onclick = async () => {
      const q = quotations.find(x => x.id === b.dataset.cvQt); if (!q) return;
      q.status = 'Converted'; await DB.save('quotations', q);
      window.ERP.pendingOrderExplosion = { targetRoute: 'sales', bomName: `Quotation ${q.quoteNo}`, items: (q.items || []).map(i => ({ ...i, warehouseId: warehouses[0]?.id || '', deliverNowQty: 0 })) };
      window.ERP.navigate('sales');
    });
    Utils.enableTableSort?.(container);
  };
  document.getElementById('qt-search').oninput = Utils.debounce(() => { curPage = 1; drawList(); }, 220);
  document.getElementById('qt-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawList(); };
  document.getElementById('btn-new-qt').onclick = () => openQtModal();
  document.getElementById('btn-exp-qt').onclick = () => ExcelTool.exportJSON(quotations, `Quotations_${Utils.today()}.xlsx`, 'Quotations');
  drawList();
  if (window.ERP?.pendingOrderExplosion?.targetRoute === 'quotations') { const exp = window.ERP.pendingOrderExplosion; window.ERP.pendingOrderExplosion = null; openQtModal(null, exp.items, `Exploded from BOM: ${exp.bomName}`); }
}

/* =========================================================
3. SALES RETURNS (2-WAY WMS SYNC)
   ========================================================= */
export async function renderSalesReturns(container) {
  const [allReturns, allSales, products, allWarehouses, settingsList] = await Promise.all([DB.getAll('returns'), DB.getAll('sales'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const sales = BranchGuard.filterRecords(allSales);
  const settings = settingsList[0] || {};
  const saleReturns = allReturns.filter(r => r.type === 'SALE_RETURN');
  let curPage = 1;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex gap-2"><button id="btn-new-sret" class="btn-primary"><i class="fa-solid fa-rotate-left"></i> New Sales Return</button><button id="btn-exp-sret" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button></div>
      <input id="sr-search" class="input-field w-52 text-xs" placeholder="Search Credit Note..." />
    </div>
    <div class="card overflow-hidden">
      <div class="overflow-x-auto"><table class="w-full text-xs text-left"><thead class="bg-slate-50 border-b text-slate-600"><tr><th class="p-3">Credit Note</th><th class="p-3">Date</th><th class="p-3">Ref Invoice</th><th class="p-3">Customer</th><th class="p-3">Settlement</th><th class="p-3 text-right">Amount</th><th class="p-3 text-right">Actions</th></tr></thead><tbody id="sr-tbody" class="divide-y"></tbody></table></div>
      <div id="sr-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>`;

  const reverseSaleReturn = async (ret) => {
    await adjustStock((ret.items || []).map(i => ({ ...i, warehouseId: ret.warehouseId, deliveredQty: i.qty })), -1);
    await FIFO.removeByRef(ret.returnNo);
    await WMSEngine.removeLogsByRef(ret.returnNo);
    if (ret.refundMethod === 'Deduct Credit Due') {
      const s = (await DB.getAll('sales')).find(x => x.id === ret.refDocId);
      if (s) { s.dueAmount = Number(s.dueAmount || 0) + Number(ret.totalAmount || 0); s.paymentStatus = s.dueAmount > 0 ? 'Partial' : 'Paid'; await DB.save('sales', s); }
    } else {
      for (const py of (await DB.getAll('payments')).filter(x => x.refNo === ret.returnNo)) await DB.remove('payments', py.id);
    }
  };

  const openSretModal = (existing = null) => {
    if (!sales.length) return Utils.toast('No sales invoices available', 'error');
    const selectedId = existing?.refDocId || sales[sales.length - 1].id;
    Utils.openModal(existing ? `Edit Return: ${existing.returnNo}` : 'Create Sales Return (Credit Note)', `
      <form id="f-sret" class="space-y-3" novalidate>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div><label class="text-xs font-semibold">Date</label><input id="sr-date" type="date" class="input-field text-xs" value="${existing?.date || Utils.today()}"></div>
          <div><label class="text-xs font-semibold">Ref Invoice</label><select id="sr-doc" class="input-field text-xs" ${existing ? 'disabled' : ''}>${sales.slice().reverse().map(s => `<option value="${s.id}" ${s.id === selectedId ? 'selected' : ''}>${s.invoiceNo} — ${s.customerName}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">Restock WH</label><select id="sr-wh" class="input-field text-xs">${warehouses.map(w => `<option value="${w.id}" ${w.id === existing?.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>
        <div class="border rounded-xl overflow-x-auto max-h-56"><table class="w-full text-xs text-left"><thead class="bg-slate-50 border-b"><tr><th class="p-2">Item</th><th class="p-2 text-right">Delivered</th><th class="p-2 text-right">Rate</th><th class="p-2 text-center">Return Qty</th><th class="p-2 text-right">Credit</th></tr></thead><tbody id="sr-items" class="divide-y"></tbody></table></div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Settlement</label><select id="sr-meth" class="input-field text-xs"><option value="Deduct Credit Due" ${existing?.refundMethod === 'Deduct Credit Due' ? 'selected' : ''}>Deduct A/R Due</option><option value="Cash Refund" ${existing?.refundMethod === 'Cash Refund' ? 'selected' : ''}>Cash Refund</option><option value="Bank/Wallet Refund" ${existing?.refundMethod === 'Bank/Wallet Refund' ? 'selected' : ''}>Bank / Wallet Refund</option></select></div>
          <div><label class="text-xs font-semibold">Reason *</label><textarea id="sr-reason" rows="2" class="input-field text-xs">${existing?.reason || ''}</textarea></div>
        </div>
        <div class="flex justify-between items-center pt-2 border-t">
          <div class="font-bold text-sm">Credit Total: <span id="sr-tot" class="text-rose-600">0</span></div>
          <div class="flex gap-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary">Save Credit Note</button>
          </div>
        </div>
      </form>`, 'xl');
    const draw = () => {
      const sale = sales.find(s => s.id === document.getElementById('sr-doc').value), tbody = document.getElementById('sr-items');
      tbody.innerHTML = (sale?.items || []).map((i, idx) => {
        const maxQ = i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0);
        const netRate = i.qty > 0 ? ((Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0)) / Number(i.qty) : Number(i.price);
        const prev = existing?.items?.find(x => x.productId === i.productId)?.qty || 0;
        return `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right">${maxQ}</td><td class="p-2 text-right">${Utils.formatMoney(netRate)}</td><td class="p-2"><input type="number" min="0" max="${maxQ}" value="${prev}" data-sri="${idx}" data-srr="${netRate}" class="input-field line-qty-input text-xs py-1 mx-auto"></td><td class="p-2 text-right font-bold" id="sr-lt-${idx}">${Utils.formatMoney(prev * netRate)}</td></tr>`;
      }).join('');
      const calc = () => { let s = 0; tbody.querySelectorAll('[data-sri]').forEach(el => { const v = (Number(el.value) || 0) * Number(el.dataset.srr); s += v; const c = document.getElementById(`sr-lt-${el.dataset.sri}`); if (c) c.textContent = Utils.formatMoney(v); }); document.getElementById('sr-tot').textContent = Utils.formatMoney(s); };
      tbody.querySelectorAll('[data-sri]').forEach(el => el.oninput = calc); calc();
    };
    document.getElementById('sr-doc').onchange = draw; draw();
    document.getElementById('f-sret').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const sale = sales.find(s => s.id === document.getElementById('sr-doc').value), whId = document.getElementById('sr-wh').value, wh = warehouses.find(w => w.id === whId), date = document.getElementById('sr-date').value || Utils.today(), method = document.getElementById('sr-meth').value, reason = document.getElementById('sr-reason').value.trim();
        if (!reason) return Utils.toast('Enter return reason', 'error');
        const retItems = []; let totalAmount = 0;
        document.querySelectorAll('[data-sri]').forEach(el => { const qty = Number(el.value || 0); if (qty > 0) { const orig = sale.items[el.dataset.sri], rate = Number(el.dataset.srr); retItems.push({ productId: orig.productId, name: orig.name, warehouseId: whId, qty, deliveredQty: qty, unitRate: rate, cost: Number(orig.cost || 0) }); totalAmount += qty * rate; } });
        if (!retItems.length) return Utils.toast('Enter return qty', 'error');
        if (existing) await reverseSaleReturn(existing);
        const returnNo = existing?.returnNo || Utils.genDocNo('CN');
        await adjustStock(retItems, 1);
        for (const ri of retItems) {
          await FIFO.addLayer({ productId: ri.productId, warehouseId: whId, qty: ri.qty, unitCost: ri.cost, date, refNo: returnNo, source: 'SALE_RETURN' });
          const pObj = products.find(p => p.id === ri.productId);
          await WMSEngine.logMovement({
            type: 'IN', date, warehouseId: whId, warehouseName: wh?.name || whId,
            product: pObj || { id: ri.productId, name: ri.name }, qty: ri.qty,
            refType: 'RETURN', refDocNo: `${returnNo} (${sale.invoiceNo})`, note: reason
          });
        }
        if (method === 'Deduct Credit Due') { sale.dueAmount = Math.max(0, Number(sale.dueAmount || 0) - totalAmount); sale.paymentStatus = sale.dueAmount <= 0 ? 'Paid' : 'Partial'; await DB.save('sales', sale); }
        else await DB.save('payments', { date, refNo: returnNo, partyName: `${sale.customerName} (Return)`, direction: 'OUT', method, amount: totalAmount });
        await DB.save('returns', { ...(existing || {}), returnNo, date, type: 'SALE_RETURN', refDocId: sale.id, refDocNo: sale.invoiceNo, partyName: sale.customerName, warehouseId: whId, refundMethod: method, reason, items: retItems, totalAmount });
        Utils.closeModal(); Utils.toast(`Credit Note ${returnNo} saved & synced to WMS!`);
        await window.ERP?.refreshWmsBadges?.();
        renderSalesReturns(container);
      } catch (err) { Utils.toast(`Save failed: ${err.message}`, 'error'); }
    };
  };

  const renderSrRow = (r) => `<tr><td class="p-3 font-mono font-bold">${r.returnNo}</td><td class="p-3">${r.date}</td><td class="p-3 font-mono">${r.refDocNo}</td><td class="p-3 font-semibold">${r.partyName}</td><td class="p-3">${r.refundMethod}</td><td class="p-3 text-right font-bold text-rose-600" data-sort="${r.totalAmount || 0}">${Utils.formatMoney(r.totalAmount)}</td><td class="p-3 text-right whitespace-nowrap space-x-1"><button data-pr-sr="${r.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>${canMod() ? `<button data-ed-sr="${r.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-sr="${r.id}" class="text-rose-600 px-1">Delete</button>` : ''}</td></tr>`;

  const drawList = () => {
    const q = document.getElementById('sr-search').value.trim().toLowerCase();
    const list = saleReturns.filter(r => !q || `${r.returnNo} ${r.refDocNo} ${r.partyName}`.toLowerCase().includes(q)).slice().reverse();
    const tbody = document.getElementById('sr-tbody');
    const pager = document.getElementById('sr-pager');
    const res = Utils.paginateTable({
      rows: list, page: curPage, pageSize: 50, tbodyEl: tbody, pagerEl: pager, renderRow: renderSrRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No sales returns recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawList(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-ed-sr]').forEach(b => b.onclick = () => openSretModal(saleReturns.find(x => x.id === b.dataset.edSr)));
    tbody.querySelectorAll('[data-dl-sr]').forEach(b => b.onclick = async () => { const r = saleReturns.find(x => x.id === b.dataset.dlSr); if (r && confirm(`Delete ${r.returnNo}?`)) { await reverseSaleReturn(r); await DB.remove('returns', r.id); await window.ERP?.refreshWmsBadges?.(); renderSalesReturns(container); } });
    tbody.querySelectorAll('[data-pr-sr]').forEach(b => b.onclick = () => {
      const r = saleReturns.find(x => x.id === b.dataset.prSr);
      Utils.printDocument({ title: 'CREDIT NOTE', docNo: r.returnNo, date: r.date, statusBadge: 'PROCESSED', partyTitle: 'Customer', partyName: r.partyName, partyMeta: `Ref: ${r.refDocNo}<br/>${Utils.nl2br(r.reason)}`, bodyHTML: `<table><thead><tr><th>Item</th><th style="text-align:right;">Qty</th><th style="text-align:right;">Rate</th><th style="text-align:right;">Credit</th></tr></thead><tbody>${(r.items || []).map(i => `<tr><td>${i.name}</td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.unitRate)}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney(i.qty * i.unitRate)}</td></tr>`).join('')}</tbody></table>`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL CREDIT: ${Utils.formatMoney(r.totalAmount)}</div>`, settings, forceA4: true });
    });
    Utils.enableTableSort?.(container);
  };
  document.getElementById('sr-search').oninput = Utils.debounce(() => { curPage = 1; drawList(); }, 220);
  document.getElementById('btn-new-sret').onclick = () => openSretModal();
  document.getElementById('btn-exp-sret').onclick = () => ExcelTool.exportJSON(saleReturns, `Sales_Returns_${Utils.today()}.xlsx`, 'SalesReturns');
  drawList();
}
// === END OF sales.js ===
