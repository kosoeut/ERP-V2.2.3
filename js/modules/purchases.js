import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { StockControl } from '../core/stock-control.js';
import { WMSEngine } from '../core/wms-engine.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const PO_STAGES = ['Draft', 'Ordered', 'Partial GRN', 'Received', 'Billed'];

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

function getReceivingStats(items = []) {
  const normalized = items.map(i => ({
    ...i,
    qty: Number(i.qty || 0),
    receivedQty: i.receivedQty !== undefined ? Number(i.receivedQty) : Number(i.qty || 0)
  }));
  const ordered = normalized.reduce((a, i) => a + i.qty, 0);
  const received = normalized.reduce((a, i) => a + i.receivedQty, 0);
  const remaining = Math.max(0, ordered - received);
  const pct = ordered > 0 ? Math.min(100, Math.round((received / ordered) * 100)) : 0;
  const status = received <= 0 ? 'Pending' : (received >= ordered ? 'Received' : 'Partial');
  return { normalized, ordered, received, remaining, pct, status };
}

// BOM-aware stock adjustment: BOM PO lines adjust underlying Component Parts
async function adjustPurchaseStock(items, warehouseId, multiplier) {
  const allProds = await DB.getAll('products');
  for (const it of (items || [])) {
    const qty = Number(it.receivedQty !== undefined ? it.receivedQty : it.qty) || 0;
    if (qty <= 0 || !it.productId || !warehouseId) continue;
    const p = allProds.find(x => x.id === it.productId);
    if (!p) continue;

    if (p.type === 'bom' && Array.isArray(p.bom) && p.bom.length) {
      const totalBomMatCost = p.bom.reduce((s, c) => {
        const r = allProds.find(x => x.id === c.productId);
        return s + (Number(r?.cost || 0) * Number(c.qty || 0));
      }, 0);
      const effBomUnitCost = Number(it.netUnitCost || it.cost || 0);

      for (const comp of p.bom) {
        const raw = allProds.find(x => x.id === comp.productId);
        const compQty = +(Number(comp.qty || 0) * qty).toFixed(4);
        if (!raw || compQty <= 0) continue;
        raw.stock = raw.stock || {};
        raw.stock[warehouseId] = Math.max(0, Number(raw.stock[warehouseId] || 0) + (multiplier * compQty));
        if (multiplier > 0 && effBomUnitCost > 0 && totalBomMatCost > 0) {
          const compUnitCost = Math.round((Number(raw.cost || 0) / totalBomMatCost) * effBomUnitCost);
          if (compUnitCost > 0) raw.cost = compUnitCost;
        }
        await DB.save('products', raw);
      }
    } else {
      p.stock = p.stock || {};
      p.stock[warehouseId] = Math.max(0, Number(p.stock[warehouseId] || 0) + (multiplier * qty));
      if (multiplier > 0 && Number(it.netUnitCost || it.cost) > 0) {
        p.cost = Math.round(Number(it.netUnitCost || it.cost));
      }
      await DB.save('products', p);
    }
  }
}

async function openPurchaseInspector(poId, settings, onEdit, onRefresh) {
  const [purchases, payments, payMethods, allWarehouses, products] = await Promise.all([
    DB.getAll('purchases'), DB.getAll('payments'), DB.getAll('paymentMethods'), DB.getAll('warehouses'), DB.getAll('products')
  ]);
  const po = purchases.find(x => x.id === poId);
  if (!po) return;
  const wh = allWarehouses.find(w => w.id === po.warehouseId);
  const relPays = payments.filter(p => p.refNo === po.poNo);
  const f = getReceivingStats(po.items || []);
  const stage = StockControl.resolvePurchaseStage ? StockControl.resolvePurchaseStage(po) : f.status;

  Utils.openModal(`360° Purchase Order — ${po.poNo}`, `
    <div class="space-y-4 text-xs">
      <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
        <div class="p-3 rounded-xl border bg-slate-50">
          <div class="text-[10px] font-bold uppercase text-slate-500">Supplier &amp; Location</div>
          <div class="font-bold text-slate-800 mt-0.5">${po.supplierName}</div>
          <div class="text-[11px] text-slate-500">${wh?.name || po.warehouseId}</div>
        </div>
        <div class="p-3 rounded-xl border ${f.remaining > 0 ? 'bg-amber-50 border-amber-200' : 'bg-emerald-50 border-emerald-200'}">
          <div class="text-[10px] font-bold uppercase text-slate-500">Receiving (${stage})</div>
          <div class="font-extrabold text-sm mt-0.5">${f.received} / ${f.ordered} pcs</div>
          <div class="text-[11px] text-slate-500">${f.remaining > 0 ? `${f.remaining} pcs in WMS Inbound` : 'Fully Received ✓'}</div>
        </div>
        <div class="p-3 rounded-xl border ${Number(po.dueAmount) > 0 ? 'bg-rose-50 border-rose-200' : 'bg-emerald-50 border-emerald-200'}">
          <div class="text-[10px] font-bold uppercase text-slate-500">Payment (${po.paymentStatus || 'Paid'})</div>
          <div class="font-extrabold text-sm mt-0.5">Paid: ${Utils.formatMoney(po.paidAmount)}</div>
          <div class="text-[11px] text-rose-600 font-semibold">Due: ${Utils.formatMoney(po.dueAmount)}</div>
        </div>
        <div class="p-3 rounded-xl border bg-indigo-50 border-indigo-200">
          <div class="text-[10px] font-bold uppercase text-slate-500">Grand Total</div>
          <div class="text-base font-extrabold text-indigo-800 mt-0.5">${Utils.formatMoney(po.grandTotal)}</div>
          <div class="text-[11px] text-slate-500">${po.date} • Due: ${po.dueDate || po.date}</div>
        </div>
      </div>

      <div class="border rounded-xl overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-2">Product</th><th class="p-2 text-right">Ordered</th><th class="p-2 text-right">Received</th><th class="p-2 text-right">Left</th><th class="p-2 text-right">Unit Cost</th><th class="p-2 text-right">Disc</th><th class="p-2 text-right">Net Total</th></tr>
          </thead>
          <tbody class="divide-y">
            ${f.normalized.map(i => {
              const pObj = products.find(p => p.id === i.productId);
              const rem = Math.max(0, i.qty - i.receivedQty);
              const lNet = Math.max(0, (i.qty * Number(i.cost || 0)) - Number(i.discAmt || 0));
              return `<tr><td class="p-2 font-semibold">${i.name}${pObj?.type === 'bom' ? ' <span class="badge bg-purple-100 text-purple-700 text-[10px]">BOM → Parts on GRN</span>' : ''}${i.sku ? ` <span class="text-[10px] text-slate-400 font-mono">(${i.sku})</span>` : ''}</td><td class="p-2 text-right font-bold">${i.qty}</td><td class="p-2 text-right font-bold text-emerald-700">${i.receivedQty}</td><td class="p-2 text-right font-bold ${rem > 0 ? 'text-amber-700' : 'text-slate-400'}">${rem}</td><td class="p-2 text-right">${Utils.formatMoney(i.cost)}</td><td class="p-2 text-right text-emerald-700">${Number(i.discAmt || 0) > 0 ? '-' + Utils.formatMoney(i.discAmt) : '-'}</td><td class="p-2 text-right font-bold">${Utils.formatMoney(lNet)}</td></tr>`;
            }).join('')}
          </tbody>
        </table>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
        <div class="card p-3">
          <div class="font-bold text-slate-700 mb-1">Payments (${relPays.length})</div>
          ${!relPays.length ? '<p class="text-slate-400">No payments recorded.</p>' : relPays.map(p => `<div class="flex justify-between py-1 border-b last:border-0"><span>${p.date} • ${p.method}</span><strong class="text-rose-600">-${Utils.formatMoney(p.amount)}</strong></div>`).join('')}
        </div>
        <div class="p-3 bg-slate-50 rounded-xl border text-right space-y-1">
          <div>Subtotal: <strong>${Utils.formatMoney(po.subtotal)}</strong></div>
          ${po.voucherDiscAmt > 0 ? `<div class="text-emerald-700">Voucher Disc: -${Utils.formatMoney(po.voucherDiscAmt)}</div>` : ''}
          <div>Tax${po.taxInclusive ? ' (Incl.)' : ''}: ${Utils.formatMoney(po.tax || 0)}</div>
          <div class="text-base font-extrabold text-blue-700 border-t pt-1">GRAND TOTAL: ${Utils.formatMoney(po.grandTotal)}</div>
        </div>
      </div>

      <div class="flex flex-wrap justify-end gap-2 pt-3 border-t">
        ${Number(po.dueAmount) > 0 ? `<button id="insp-po-pay" class="btn-primary text-xs bg-emerald-600"><i class="fa-solid fa-money-bill-wave"></i> Pay Supplier</button>` : ''}
        ${f.remaining > 0 ? `<button id="insp-po-wms" class="btn-primary text-xs bg-indigo-600"><i class="fa-solid fa-dolly"></i> Open WMS Inbound</button>` : ''}
        <button id="insp-po-pr" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Print PO</button>
        ${canMod() ? `<button id="insp-po-ed" class="btn-primary text-xs"><i class="fa-solid fa-pen"></i> Edit PO</button>` : ''}
      </div>
    </div>`, 'xl');

  document.getElementById('insp-po-pr').onclick = () => printPurchaseOrder(po, settings);
  if (canMod()) document.getElementById('insp-po-ed').onclick = () => { Utils.closeModal(); onEdit(po); };
  const wmsBtn = document.getElementById('insp-po-wms');
  if (wmsBtn) wmsBtn.onclick = () => { Utils.closeModal(); window.ERP_WMS_STATE?.setSubTab?.('inbound'); window.ERP.navigate('wms'); };

  if (Number(po.dueAmount) > 0) {
    document.getElementById('insp-po-pay').onclick = () => {
      Utils.openModal(`Pay Supplier — ${po.poNo}`, `
        <form id="f-po-pay" class="space-y-3 text-xs" novalidate>
          <div class="p-3 bg-rose-50 border border-rose-200 rounded-xl"><strong>${po.supplierName}</strong> • Payable Due: <strong class="text-rose-700">${Utils.formatMoney(po.dueAmount)}</strong></div>
          <div class="grid grid-cols-2 gap-3">
            <div><label class="font-semibold">Date</label><input id="pop-d" type="date" class="input-field" value="${Utils.today()}"></div>
            <div><label class="font-semibold">Amount</label><input id="pop-a" type="number" min="1" max="${po.dueAmount}" step="any" class="input-field" value="${po.dueAmount}"></div>
          </div>
          <div><label class="font-semibold">Method</label><select id="pop-m" class="input-field">${payMethods.filter(m => m.active !== false && m.type !== 'Credit').map(m => `<option>${m.name}</option>`).join('')}</select></div>
          <div><label class="font-semibold">Remark</label><input id="pop-n" class="input-field" /></div>
          <div class="flex justify-end gap-2 pt-2 border-t"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary">Confirm Payment</button></div>
        </form>`, 'md');
      document.getElementById('f-po-pay').onsubmit = async (e) => {
        e.preventDefault();
        const amt = Number(document.getElementById('pop-a').value) || 0;
        if (amt <= 0) return Utils.toast('Enter valid amount', 'error');
        const applied = Math.min(Number(po.dueAmount), amt);
        po.paidAmount = Number(po.paidAmount || 0) + applied;
        po.dueAmount = Math.max(0, Number(po.grandTotal) - po.paidAmount);
        po.paymentStatus = po.dueAmount <= 0 ? 'Paid' : 'Partial';
        await DB.save('purchases', po);
        await DB.save('payments', { date: document.getElementById('pop-d').value || Utils.today(), refNo: po.poNo, partyName: po.supplierName, direction: 'OUT', method: document.getElementById('pop-m').value, amount: applied, note: document.getElementById('pop-n').value.trim() });
        Utils.closeModal(); Utils.toast(`Paid ${Utils.formatMoney(applied)} to ${po.supplierName}!`); onRefresh();
      };
    };
  }
}

export function printPurchaseOrder(po, settings) {
  if (!po) return;
  const f = getReceivingStats(po.items || []);
  const hasAnyDisc = f.normalized.some(i => Number(i.discAmt || 0) > 0);
  const totalLineDiscSum = f.normalized.reduce((a, i) => a + Number(i.discAmt || 0), 0);

  Utils.printDocument({
    title: 'PURCHASE ORDER', docNo: po.poNo, date: po.date, dueDate: po.dueDate,
    statusBadge: (po.receivingStatus || f.status).toUpperCase(),
    partyTitle: 'Supplier', partyName: po.supplierName,
    partyMeta: `Payment: ${po.paymentMethod || 'Cash'}${po.note ? '<br/>' + Utils.nl2br(po.note) : ''}`,
    bodyHTML: `<table style="table-layout:fixed;width:100%;">
      <thead>
        <tr>
          <th style="width:42%;">Item</th>
          <th style="text-align:right;width:11%;">Qty</th>
          <th style="text-align:right;width:15%;">Cost</th>
          <th style="text-align:right;width:15%;">Disc</th>
          <th style="text-align:right;width:17%;">Net</th>
        </tr>
      </thead>
      <tbody>
        ${f.normalized.map(i => {
          const dAmt = Number(i.discAmt || 0);
          const net = Math.max(0, (i.qty * Number(i.cost || 0)) - dAmt);
          return `<tr>
            <td style="word-break:break-word;overflow-wrap:anywhere;">
              <div style="font-weight:700;color:#0f172a;">${i.name}</div>
              ${i.sku ? `<div style="font-size:10px;color:#94a3b8;font-family:monospace;margin-top:1px;">SKU: ${i.sku}</div>` : ''}
            </td>
            <td style="text-align:right;font-weight:700;">${i.qty}</td>
            <td style="text-align:right;">${Utils.formatMoney(i.cost || 0)}</td>
            <td style="text-align:right;color:${dAmt > 0 ? '#047857' : '#94a3b8'};">${dAmt > 0 ? '-' + Utils.formatMoney(dAmt) : '-'}</td>
            <td style="text-align:right;font-weight:700;">${Utils.formatMoney(net)}</td>
          </tr>`;
        }).join('')}
      </tbody>
    </table>`,
    totalsHTML: `<div>Subtotal: <strong>${Utils.formatMoney(po.subtotal)}</strong></div>${hasAnyDisc ? `<div style="color:#047857;">Line Disc: -${Utils.formatMoney(totalLineDiscSum)}</div>` : ''}${po.voucherDiscAmt > 0 ? `<div style="color:#047857;">Voucher Disc: -${Utils.formatMoney(po.voucherDiscAmt)}</div>` : ''}<div>Tax${po.taxInclusive ? ' (Incl.)' : ''}: ${Utils.formatMoney(po.tax || 0)}</div><div style="font-size:15px;font-weight:800;margin-top:6px;border-top:2px solid #0f172a;padding-top:4px;">TOTAL: ${Utils.formatMoney(po.grandTotal)}</div><div>Paid: ${Utils.formatMoney(po.paidAmount || 0)}</div>${po.dueAmount > 0 ? `<div style="font-weight:800;color:#b91c1c;">DUE: ${Utils.formatMoney(po.dueAmount)}</div>` : ''}`,
    settings, forceA4: true
  });
}

/* =========================================================
1. PURCHASE ORDERS (BUYS PRODUCT + BOM ONLY; EXPLODES TO PARTS ON GRN)
   ========================================================= */
export async function renderPurchases(container) {
  const [allPurchases, suppliers, products, allWarehouses, taxTiers, payTerms, payMethods, settingsList] = await Promise.all([
    DB.getAll('purchases'), DB.getAll('suppliers'), DB.getAll('products'), DB.getAll('warehouses'),
    DB.getAll('taxTiers'), DB.getAll('paymentTerms'), DB.getAll('paymentMethods'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const purchases = BranchGuard.filterRecords(allPurchases);
  const settings = settingsList[0] || {};

  // Purchase Orders buy Products & BOMs (GRN explodes BOM into Component Parts)
  const purchasableProducts = products.filter(p => p.type !== 'part');

  const totalCost = purchases.reduce((a, p) => a + Number(p.grandTotal || 0), 0);
  const totalDue = purchases.reduce((a, p) => a + Number(p.dueAmount || 0), 0);
  const pendingIn = purchases.filter(p => getReceivingStats(p.items || []).status !== 'Received').length;

  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Purchase Orders</p><p class="text-xl font-bold text-slate-800">${purchases.length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Purchase Value</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(totalCost)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Payables Due (A/P)</p><p class="text-xl font-bold text-rose-600">${Utils.formatMoney(totalDue)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Pending WMS Inbound</p><p class="text-xl font-bold text-amber-600">${pendingIn} PO(s)</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-po" class="btn-primary"><i class="fa-solid fa-cart-plus"></i> New Purchase Order</button>
        <button id="btn-exp-po" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-po" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="po-pgsize" class="input-field w-24 text-xs"><option value="25">25 / pg</option><option value="50" selected>50 / pg</option><option value="100">100 / pg</option><option value="99999">All</option></select>
        <select id="po-rec-flt" class="input-field w-32 text-xs"><option value="">All Receiving</option><option value="Pending">Pending</option><option value="Partial">Partial</option><option value="Received">Received</option></select>
        <select id="po-pay-flt" class="input-field w-28 text-xs"><option value="">All Pay</option><option value="Paid">Paid</option><option value="Partial">Partial</option><option value="Unpaid">Unpaid</option></select>
        <input id="po-search" class="input-field w-44 sm:w-52 text-xs" placeholder="Search PO No, Supplier..." />
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">PO No / Date</th><th class="p-3">Supplier &amp; Location</th><th class="p-3">Receiving Status</th><th class="p-3">Payment Status</th><th class="p-3 text-right">Total</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody id="po-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="po-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>`;

  const openPurchaseOrderModal = (existing = null, preloadedItems = null, preloadedNote = '') => {
    const defWh = BranchGuard.getDefaultWarehouseId(allWarehouses);
    const defTax = Utils.getDefaultTaxTier(taxTiers);
    const initItems = existing
      ? (existing.items || []).map(i => ({ ...i, receiveNowQty: i.receivedQty !== undefined ? Number(i.receivedQty) : Number(i.qty || 0) }))
      : (preloadedItems
        ? preloadedItems.map(i => ({ ...i, receiveNowQty: 0 }))
        : [{ productId: '', qty: 1, receiveNowQty: 0, cost: 0, discVal: 0, discType: 'amt' }]);

    const po = existing || {
      date: Utils.today(), supplierId: suppliers[0]?.id || '', warehouseId: defWh,
      taxTierId: defTax?.id || taxTiers[0]?.id || '',
      paymentTermId: payTerms[0]?.id || '', paymentMethod: payMethods[0]?.name || 'Cash',
      voucherDiscVal: 0, voucherDiscType: 'amt', paidAmount: 0, note: preloadedNote
    };
    const lines = JSON.parse(JSON.stringify(initItems));
    const initSt = getReceivingStats(lines.filter(l => l.productId).map(l => ({ qty: l.qty, receivedQty: l.receiveNowQty })));
    const initMode = existing ? (initSt.status === 'Received' ? 'FULL' : initSt.status === 'Pending' ? 'PENDING' : 'PARTIAL') : 'PENDING';
    let userEditedPaid = !!existing;
    let poPickers = [];

    Utils.openModal(existing ? `Edit Purchase Order: ${po.poNo}` : 'New Purchase Order', `
      <form id="f-po" class="space-y-2.5 text-xs" novalidate>
        <div class="grid grid-cols-2 md:grid-cols-5 gap-2">
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">PO Date</label><input id="po-date" type="date" class="input-field text-xs py-1.5" value="${po.date}"></div>
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Supplier</label><select id="po-sup" class="input-field text-xs py-1.5">${suppliers.map(s => `<option value="${s.id}" ${s.id === po.supplierId ? 'selected' : ''}>${s.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Receiving WH</label><select id="po-wh" class="input-field text-xs py-1.5">${warehouses.map(w => `<option value="${w.id}" ${w.id === po.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Tax Tier</label><select id="po-tax" class="input-field text-xs py-1.5">${taxTiers.map(t => `<option value="${t.id}" ${t.id === po.taxTierId ? 'selected' : ''}>${t.name} (${t.inclusive ? 'Incl.' : 'Excl.'})</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold text-slate-600 block mb-0.5">Payment Term</label><select id="po-term" class="input-field text-xs py-1.5">${payTerms.map(t => `<option value="${t.id}" data-days="${t.days}" ${t.id === po.paymentTermId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
        </div>

        <div class="border border-slate-200 rounded-xl overflow-hidden bg-white">
          <div class="px-2.5 py-1.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
            <div class="flex items-center gap-2">
              <span class="font-bold text-slate-700"><i class="fa-solid fa-boxes-stacked mr-1 text-emerald-600"></i>Purchase Items</span>
              <select id="po-rec-mode" class="input-field text-[11px] py-1 px-2 font-semibold text-emerald-700 bg-white" style="width:auto;">
                <option value="PENDING" ${initMode === 'PENDING' ? 'selected' : ''}>Send to WMS Inbound (Default)</option>
                <option value="PARTIAL" ${initMode === 'PARTIAL' ? 'selected' : ''}>Partial Receive Now</option>
                <option value="FULL" ${initMode === 'FULL' ? 'selected' : ''}>Receive All Now</option>
              </select>
            </div>
            <div id="po-rec-preview" class="text-[11px] font-semibold"></div>
          </div>

          <div class="overflow-x-auto max-h-64">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50/70 border-b text-slate-500 text-[11px]">
                <tr>
                  <th class="p-1.5 min-w-[230px]">Product / BOM (Type keyword to shortlist)</th>
                  <th class="p-1.5 text-center w-16">Order Qty</th>
                  <th class="p-1.5 text-center text-emerald-700 w-16">Recv Now</th>
                  <th class="p-1.5 text-right w-24">Unit Cost</th>
                  <th class="p-1.5 w-32">Line Disc</th>
                  <th class="p-1.5 text-right w-24">Net Cost</th>
                  <th class="p-1.5 w-8"></th>
                </tr>
              </thead>
              <tbody id="po-lines-body" class="divide-y divide-slate-100"></tbody>
            </table>
          </div>

          <div class="px-2.5 py-1.5 bg-slate-50/80 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2">
            <div class="flex items-center gap-1.5">
              <button type="button" id="po-add-ln" class="btn-primary text-[11px] py-1 px-2.5"><i class="fa-solid fa-plus"></i> Add Item</button>
              <button type="button" id="po-scan-add" class="btn-secondary text-[11px] py-1 px-2.5 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode"></i> Scan QR / Barcode</button>
            </div>
            <span class="text-[10px] text-slate-400">Type SKU or Product Name in Item box to filter shortlist</span>
          </div>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-start">
          <div class="md:col-span-4 p-2.5 bg-slate-50 rounded-xl border space-y-2">
            <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Voucher Discount</label><div class="disc-combo"><input id="po-vdv" type="number" min="0" step="any" class="input-field text-[11px] py-1" value="${po.voucherDiscVal || 0}"><select id="po-vdt" class="input-field text-[11px] py-1"><option value="amt" ${po.voucherDiscType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${po.voucherDiscType === 'pct' ? 'selected' : ''}>%</option></select></div></div>
            <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">PO Remarks</label><input id="po-note" class="input-field text-[11px] py-1" value="${(po.note || '').replace(/"/g, '&quot;')}" placeholder="Supplier ref / notes..." /></div>
          </div>
          <div class="md:col-span-4 p-2.5 bg-slate-50 rounded-xl border space-y-2">
            <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Payment Method</label><select id="po-pm" class="input-field text-[11px] py-1">${payMethods.filter(m => m.active !== false).map(m => `<option value="${m.name}" ${m.name === po.paymentMethod ? 'selected' : ''}>${m.name}</option>`).join('')}</select></div>
            <div><label class="text-[10px] font-semibold text-slate-600 block mb-0.5">Paid Now</label><input id="po-paid" type="number" min="0" step="any" class="input-field text-[11px] py-1 font-bold" value="${po.paidAmount || 0}"></div>
          </div>
          <div id="po-summary" class="md:col-span-4 p-3 bg-blue-50/70 rounded-xl border border-blue-200 text-right text-xs space-y-1"></div>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary text-xs">${i18n.t('cancel')}</button>
          <button type="submit" id="btn-po-submit" class="btn-primary text-xs"><i class="fa-solid fa-check"></i> Save Purchase Order</button>
        </div>
      </form>`, 'xl');

    const updateTotalsOnly = () => {
      let subtotal = 0, totalOrd = 0, totalRec = 0;
      lines.forEach((l, idx) => {
        const prod = l.productId ? products.find(p => p.id === l.productId) : null;
        const qty = prod ? Math.max(0, Number(l.qty) || 0) : 0;
        const rec = prod ? Math.min(qty, Math.max(0, Number(l.receiveNowQty) || 0)) : 0;
        l.receiveNowQty = rec; totalOrd += qty; totalRec += rec;
        const gross = qty * (Number(l.cost) || 0);
        l.discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
        const net = Math.max(0, gross - l.discAmt);
        l.netUnitCost = qty > 0 ? net / qty : Number(l.cost || 0);
        subtotal += net;
        const cell = document.getElementById(`po-lt-${idx}`);
        if (cell) cell.textContent = prod ? Utils.formatMoney(net) : '-';
      });

      const remTotal = Math.max(0, totalOrd - totalRec);
      const prevEl = document.getElementById('po-rec-preview');
      if (prevEl) {
        prevEl.innerHTML = totalRec <= 0
          ? `<span class="badge bg-amber-100 text-amber-800"><i class="fa-solid fa-dolly mr-1"></i>WMS Inbound Queue (${totalOrd} pcs)</span>`
          : remTotal > 0
            ? `<span class="badge bg-blue-100 text-blue-800">Partial: ${totalRec} Now • ${remTotal} WMS</span>`
            : `<span class="badge bg-emerald-100 text-emerald-700">Receive All Now: ${totalRec} pcs</span>`;
      }

      const vdv = Number(document.getElementById('po-vdv').value || 0);
      const vdt = document.getElementById('po-vdt').value;
      const voucherDiscAmt = Utils.calcDiscount(subtotal, vdv, vdt);
      const taxable = Math.max(0, subtotal - voucherDiscAmt);
      const taxTierObj = taxTiers.find(t => t.id === document.getElementById('po-tax').value) || { rate: 0, inclusive: false };
      const taxRes = Utils.calcTax(taxable, taxTierObj);
      const grandTotal = Math.round(taxRes.totalWithTax);

      if (!userEditedPaid) document.getElementById('po-paid').value = document.getElementById('po-pm').value.toLowerCase().includes('credit') ? 0 : grandTotal;

      document.getElementById('po-summary').innerHTML = `
        <div class="flex justify-between"><span>Subtotal:</span><strong>${Utils.formatMoney(subtotal)}</strong></div>
        ${voucherDiscAmt > 0 ? `<div class="flex justify-between text-emerald-700"><span>Voucher Disc:</span><span>-${Utils.formatMoney(voucherDiscAmt)}</span></div>` : ''}
        <div class="flex justify-between"><span>Tax (${taxRes.rate}% ${taxRes.inclusive ? 'Incl.' : 'Excl.'}):</span><span>${Utils.formatMoney(taxRes.taxAmount)}</span></div>
        <div class="flex justify-between text-sm font-extrabold text-blue-700 pt-1.5 border-t border-blue-200"><span>Grand Total:</span><span>${Utils.formatMoney(grandTotal)}</span></div>`;

      return { subtotal, voucherDiscVal: vdv, voucherDiscType: vdt, voucherDiscAmt, tax: taxRes.taxAmount, taxInclusive: taxRes.inclusive, taxRate: taxRes.rate, grandTotal };
    };

    const renderLines = () => {
      poPickers.forEach(pk => pk?.destroy?.());
      poPickers = [];
      const tbody = document.getElementById('po-lines-body');
      tbody.innerHTML = !lines.length
        ? `<tr><td colspan="7" class="p-4 text-center text-slate-400">Click "+ Add Item" or "Scan" below.</td></tr>`
        : lines.map((l, idx) => {
            const prod = l.productId ? products.find(p => p.id === l.productId) : null;
            const bomTag = prod?.type === 'bom' && (prod.bom || []).length
              ? `<div class="mt-1 px-2 py-1 rounded bg-purple-50 border border-purple-200 text-[10px] text-purple-800 font-semibold"><i class="fa-solid fa-layer-group mr-1"></i>BOM (${prod.bom.length} Parts → Explodes on GRN)</div>`
              : '';
            return `<tr class="align-top">
              <td class="p-1.5"><div id="po-pp-${idx}"></div>${bomTag}</td>
              <td class="p-1.5"><input type="number" min="1" step="any" data-pq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}"></td>
              <td class="p-1.5"><input type="number" min="0" max="${l.qty}" step="any" data-prn="${idx}" class="input-field text-xs py-1 text-center border-emerald-300 font-bold text-emerald-700" value="${l.receiveNowQty ?? 0}"></td>
              <td class="p-1.5"><input type="number" min="0" step="any" data-pc="${idx}" class="input-field text-xs py-1 text-right" value="${l.cost || 0}"></td>
              <td class="p-1.5"><div class="disc-combo"><input type="number" min="0" step="any" data-pdv="${idx}" class="input-field text-[11px] py-1" value="${l.discVal || 0}"><select data-pdt="${idx}" class="input-field text-[11px] py-1"><option value="amt" ${l.discType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${l.discType === 'pct' ? 'selected' : ''}>%</option></select></div></td>
              <td class="p-1.5 text-right font-bold whitespace-nowrap pt-2" id="po-lt-${idx}">-</td>
              <td class="p-1.5 text-center pt-1.5"><button type="button" data-prm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
            </tr>`;
          }).join('');

      lines.forEach((l, idx) => {
        const pk = Utils.mountProductPicker(document.getElementById(`po-pp-${idx}`), {
          products: purchasableProducts, selectedId: l.productId || '', placeholder: 'Type SKU, Name, Barcode...',
          metaFn: (p) => `${p.sku || '-'} • Cost: ${Utils.formatMoney(p.cost || 0)}`,
          onSelect: (p) => {
            if (!p) { lines[idx] = { ...lines[idx], productId: '', cost: 0 }; return renderLines(); }
            const mode = document.getElementById('po-rec-mode').value;
            const qty = Math.max(1, Number(lines[idx].qty) || 1);
            lines[idx] = { ...lines[idx], productId: p.id, cost: Number(p.cost || 0), qty, receiveNowQty: mode === 'FULL' ? qty : (mode === 'PENDING' ? 0 : Math.min(qty, Number(lines[idx].receiveNowQty || 0))) };
            renderLines();
          }
        });
        poPickers.push(pk);
      });

      tbody.querySelectorAll('[data-pq]').forEach(el => el.oninput = () => {
        const idx = el.dataset.pq, q = Number(el.value) || 0, mode = document.getElementById('po-rec-mode').value;
        lines[idx].qty = q;
        const rnEl = tbody.querySelector(`[data-prn="${idx}"]`);
        if (mode === 'FULL' || lines[idx].receiveNowQty > q) { lines[idx].receiveNowQty = q; if (rnEl) rnEl.value = q; }
        if (rnEl) rnEl.max = q;
        updateTotalsOnly();
      });
      tbody.querySelectorAll('[data-prn]').forEach(el => el.oninput = () => {
        const idx = el.dataset.prn;
        lines[idx].receiveNowQty = Math.min(Number(lines[idx].qty || 0), Math.max(0, Number(el.value) || 0));
        const st = getReceivingStats(lines.filter(l => l.productId).map(l => ({ qty: l.qty, receivedQty: l.receiveNowQty })));
        document.getElementById('po-rec-mode').value = st.status === 'Received' ? 'FULL' : st.status === 'Pending' ? 'PENDING' : 'PARTIAL';
        updateTotalsOnly();
      });
      tbody.querySelectorAll('[data-pc]').forEach(el => el.oninput = () => { lines[el.dataset.pc].cost = Number(el.value) || 0; updateTotalsOnly(); });
      tbody.querySelectorAll('[data-pdv]').forEach(el => el.oninput = () => { lines[el.dataset.pdv].discVal = Number(el.value) || 0; updateTotalsOnly(); });
      tbody.querySelectorAll('[data-pdt]').forEach(el => el.onchange = () => { lines[el.dataset.pdt].discType = el.value; updateTotalsOnly(); });
      tbody.querySelectorAll('[data-prm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.prm, 1); renderLines(); });
      updateTotalsOnly();
    };

    renderLines();

    document.getElementById('po-rec-mode').onchange = (e) => {
      if (e.target.value === 'FULL') lines.forEach(l => { l.receiveNowQty = Number(l.qty || 0); });
      else if (e.target.value === 'PENDING') lines.forEach(l => { l.receiveNowQty = 0; });
      renderLines();
    };
    document.getElementById('po-paid').oninput = () => { userEditedPaid = true; };
    ['po-tax', 'po-pm', 'po-vdt'].forEach(id => document.getElementById(id).onchange = () => { if (id === 'po-pm') userEditedPaid = false; updateTotalsOnly(); });
    document.getElementById('po-vdv').oninput = updateTotalsOnly;

    document.getElementById('po-add-ln').onclick = () => {
      const mode = document.getElementById('po-rec-mode').value;
      lines.push({ productId: '', qty: 1, receiveNowQty: mode === 'FULL' ? 1 : 0, cost: 0, discVal: 0, discType: 'amt' });
      renderLines();
      poPickers[poPickers.length - 1]?.focus?.();
    };
    document.getElementById('po-scan-add').onclick = () => runScan((code) => {
      const m = findProdByCode(purchasableProducts, code);
      if (!m) return Utils.toast(`Code "${code}" not found`, 'error');
      const mode = document.getElementById('po-rec-mode').value;
      const hit = lines.find(l => l.productId === m.id);
      if (hit) {
        hit.qty = Number(hit.qty || 0) + 1;
        if (mode === 'FULL') hit.receiveNowQty = hit.qty;
        Utils.toast(`+1 Qty: ${m.name}`);
      } else {
        const blankIdx = lines.findIndex(l => !l.productId);
        const nl = { productId: m.id, qty: 1, receiveNowQty: mode === 'FULL' ? 1 : 0, cost: Number(m.cost || 0), discVal: 0, discType: 'amt' };
        if (blankIdx >= 0) lines[blankIdx] = nl; else lines.push(nl);
        Utils.toast(`Added: ${m.name}`);
      }
      renderLines();
    });

    document.getElementById('f-po').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('btn-po-submit');
      try {
        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Select at least one item', 'error');
        const totals = updateTotalsOnly();
        const date = document.getElementById('po-date').value || Utils.today();
        const dueDate = Utils.addDays(date, Number(document.getElementById('po-term').selectedOptions[0]?.dataset.days || 0));
        const sup = suppliers.find(s => s.id === document.getElementById('po-sup').value);
        const whId = document.getElementById('po-wh').value;
        const wh = warehouses.find(w => w.id === whId);
        BranchGuard.assertWarehouseAccess(whId);
        const method = document.getElementById('po-pm').value;
        const paidAmount = Math.min(totals.grandTotal, Math.max(0, Number(document.getElementById('po-paid').value) || 0));
        const dueAmount = Math.max(0, totals.grandTotal - paidAmount);
        const paymentStatus = dueAmount <= 0 ? 'Paid' : (paidAmount > 0 ? 'Partial' : 'Unpaid');
        const note = document.getElementById('po-note').value.trim();

        btn.disabled = true; btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Saving...`;

        if (existing) {
          await adjustPurchaseStock(existing.items, existing.warehouseId, -1);
          await FIFO.removeByRef(existing.poNo);
          await WMSEngine.removeLogsByRef(existing.poNo);
          const oldPays = await DB.getAll('payments');
          for (const py of oldPays.filter(x => x.refNo === existing.poNo)) await DB.remove('payments', py.id);
        }

        const poNo = existing?.poNo || Utils.genDocNo('PO');
        const discRatio = totals.subtotal > 0 ? Math.max(0, (totals.subtotal - totals.voucherDiscAmt) / totals.subtotal) : 1;
        const enrichedItems = [];
        const recBatch = [];

        for (const l of validLines) {
          const prod = products.find(p => p.id === l.productId);
          const qty = Number(l.qty);
          const recQty = Math.min(qty, Math.max(0, Number(l.receiveNowQty || 0)));
          const gross = qty * Number(l.cost || 0);
          const discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
          const netUnitCost = qty > 0 ? ((gross - discAmt) / qty) * discRatio : Number(l.cost || 0);

          enrichedItems.push({
            ...l, qty, receivedQty: recQty, cost: Number(l.cost || 0), discAmt, netUnitCost,
            sku: prod?.sku || '', name: prod?.name || ''
          });

          if (recQty > 0) {
            if (prod?.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
              // BOM immediate receive explodes into Component Parts for FIFO & WMS
              const totalBomMatCost = prod.bom.reduce((s, c) => {
                const r = products.find(x => x.id === c.productId);
                return s + (Number(r?.cost || 0) * Number(c.qty || 0));
              }, 0);
              for (const comp of prod.bom) {
                const raw = products.find(x => x.id === comp.productId);
                const compQty = +(Number(comp.qty || 1) * recQty).toFixed(4);
                if (!raw || compQty <= 0) continue;
                const compCost = totalBomMatCost > 0 && netUnitCost > 0
                  ? Math.round((Number(raw.cost || 0) / totalBomMatCost) * netUnitCost)
                  : Number(raw.cost || 0);
                await FIFO.addLayer({ productId: comp.productId, warehouseId: whId, qty: compQty, unitCost: compCost, date, refNo: poNo, source: 'PO_RECEIVE' });
                await WMSEngine.logMovement({
                  type: 'IN', date, warehouseId: whId, warehouseName: wh?.name || whId,
                  product: raw, qty: compQty,
                  refType: 'PO', refDocNo: poNo, note: note || `Exploded from BOM: ${prod.name} (${sup?.name || 'Supplier'})`
                });
                recBatch.push({ productId: comp.productId, name: raw.name, fromBomName: prod.name, warehouseId: whId, qty: compQty, cost: compCost });
              }
            } else {
              await FIFO.addLayer({ productId: l.productId, warehouseId: whId, qty: recQty, unitCost: netUnitCost, date, refNo: poNo, source: 'PO_RECEIVE' });
              await WMSEngine.logMovement({
                type: 'IN', date, warehouseId: whId, warehouseName: wh?.name || whId,
                product: prod || { id: l.productId, name: l.name }, qty: recQty,
                refType: 'PO', refDocNo: poNo, note: note || `Received from ${sup?.name || 'Supplier'}`
              });
              recBatch.push({ productId: l.productId, name: prod?.name || '', warehouseId: whId, qty: recQty, cost: netUnitCost });
            }
          }
        }

        await adjustPurchaseStock(enrichedItems, whId, 1);
        const fStats = getReceivingStats(enrichedItems);
        const receipts = recBatch.length
          ? [{ grnNo: Utils.genDocNo('GRN'), date, warehouseId: whId, warehouseName: wh?.name || whId, items: recBatch, note: note || 'Initial PO Receive' }]
          : [];

        const record = await DB.save('purchases', {
          ...(existing || {}), poNo, date, dueDate, warehouseId: whId, warehouseName: wh?.name || whId,
          supplierId: sup?.id || '', supplierName: sup?.name || 'Supplier',
          taxTierId: document.getElementById('po-tax').value, taxInclusive: totals.taxInclusive, taxRate: totals.taxRate,
          paymentTermId: document.getElementById('po-term').value, paymentMethod: method,
          paidAmount, dueAmount, paymentStatus, receivingStatus: fStats.status,
          purchaseStage: fStats.status === 'Received' ? 'Received' : (fStats.status === 'Partial' ? 'Partial GRN' : 'Ordered'),
          receipts, items: enrichedItems, note,
          subtotal: totals.subtotal, voucherDiscVal: totals.voucherDiscVal, voucherDiscType: totals.voucherDiscType,
          voucherDiscAmt: totals.voucherDiscAmt, tax: totals.tax, grandTotal: totals.grandTotal
        });

        if (paidAmount > 0) await DB.save('payments', { date, refNo: poNo, partyName: record.supplierName, direction: 'OUT', method, amount: paidAmount });
        await Audit.log(existing ? 'PO_EDITED' : 'PO_CREATED', 'purchases', `${poNo} (${fStats.status})`);
        poPickers.forEach(pk => pk?.destroy?.());
        Utils.closeModal();
        Utils.toast(fStats.status !== 'Received' ? `PO ${poNo} sent to WMS Inbound!` : `PO ${poNo} saved & received!`);
        await window.ERP?.refreshWmsBadges?.();
        renderPurchases(container);
      } catch (err) {
        btn.disabled = false; btn.innerHTML = `<i class="fa-solid fa-check"></i> Save Purchase Order`;
        Utils.toast(`Save failed: ${err.message}`, 'error');
      }
    };
  };

  const renderPoRow = (p) => {
    const f = getReceivingStats(p.items || []);
    const wh = allWarehouses.find(w => w.id === p.warehouseId);
    const rCls = f.status === 'Received' ? 'bg-emerald-100 text-emerald-700' : f.status === 'Partial' ? 'bg-blue-100 text-blue-700' : 'bg-amber-100 text-amber-800';
    return `<tr class="clickable-row" data-insp-po="${p.id}">
      <td class="p-3"><div class="font-mono font-bold text-slate-800">${p.poNo}</div><div class="text-[11px] text-slate-400">${p.date}</div></td>
      <td class="p-3"><div class="font-semibold">${p.supplierName}</div><div class="text-[10px] text-slate-400">${wh?.name || p.warehouseId}</div></td>
      <td class="p-3"><span class="badge ${rCls}">${f.status}</span> <span class="text-[11px] font-bold ml-1">${f.received}/${f.ordered}</span></td>
      <td class="p-3"><span class="badge ${Number(p.dueAmount) > 0 ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'}">${p.paymentStatus || 'Paid'}${Number(p.dueAmount) > 0 ? ` (${Utils.formatMoney(p.dueAmount)})` : ''}</span></td>
      <td class="p-3 text-right font-bold text-blue-600 text-sm" data-sort="${p.grandTotal || 0}">${Utils.formatMoney(p.grandTotal)}</td>
      <td class="p-3 text-right whitespace-nowrap space-x-1"><button data-pr-po="${p.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>${canMod() ? `<button data-ed-po="${p.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-po="${p.id}" class="text-rose-600 px-1">Delete</button>` : ''}</td>
    </tr>`;
  };

  const drawTable = () => {
    const q = document.getElementById('po-search').value.trim().toLowerCase();
    const rf = document.getElementById('po-rec-flt').value;
    const pf = document.getElementById('po-pay-flt').value;
    const list = purchases.filter(p =>
      (!rf || getReceivingStats(p.items || []).status === rf) &&
      (!pf || (p.paymentStatus || 'Paid') === pf) &&
      (!q || `${p.poNo} ${p.supplierName}`.toLowerCase().includes(q))
    ).slice().reverse();

    const tbody = document.getElementById('po-tbody');
    const pager = document.getElementById('po-pager');
    const res = Utils.paginateTable({
      rows: list, page: curPage, pageSize, tbodyEl: tbody, pagerEl: pager, renderRow: renderPoRow,
      emptyHtml: `<tr><td colspan="6" class="p-8 text-center text-slate-400">No purchase orders recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawTable(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-po]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openPurchaseInspector(tr.dataset.inspPo, settings, (obj) => openPurchaseOrderModal(obj), () => renderPurchases(container)); });
    tbody.querySelectorAll('[data-pr-po]').forEach(b => b.onclick = () => printPurchaseOrder(purchases.find(x => x.id === b.dataset.prPo), settings));
    tbody.querySelectorAll('[data-ed-po]').forEach(b => b.onclick = () => openPurchaseOrderModal(purchases.find(x => x.id === b.dataset.edPo)));
    tbody.querySelectorAll('[data-dl-po]').forEach(b => b.onclick = async () => {
      const p = purchases.find(x => x.id === b.dataset.dlPo);
      if (!p || !confirm(`Delete Purchase Order ${p.poNo} and reverse stock, FIFO & WMS logs?`)) return;
      await adjustPurchaseStock(p.items, p.warehouseId, -1);
      await FIFO.removeByRef(p.poNo);
      await WMSEngine.removeLogsByRef(p.poNo);
      const pays = await DB.getAll('payments');
      for (const py of pays.filter(x => x.refNo === p.poNo)) await DB.remove('payments', py.id);
      await DB.remove('purchases', p.id);
      Utils.toast('Purchase Order deleted!');
      await window.ERP?.refreshWmsBadges?.();
      renderPurchases(container);
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('po-search').oninput = Utils.debounce(() => { curPage = 1; drawTable(); }, 220);
  document.getElementById('po-rec-flt').onchange = () => { curPage = 1; drawTable(); };
  document.getElementById('po-pay-flt').onchange = () => { curPage = 1; drawTable(); };
  document.getElementById('po-pgsize').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawTable(); };
  document.getElementById('btn-new-po').onclick = () => openPurchaseOrderModal();
  document.getElementById('btn-exp-po').onclick = () => ExcelTool.exportJSON(purchases.map(p => { const f = getReceivingStats(p.items || []); return { PO_No: p.poNo, Date: p.date, Supplier: p.supplierName, Receiving: f.status, Received: f.received, Ordered: f.ordered, PaymentStatus: p.paymentStatus, Paid: p.paidAmount, Due: p.dueAmount, Total: p.grandTotal }; }), `Purchase_Orders_${Utils.today()}.xlsx`, 'PurchaseOrders');
  document.getElementById('inp-imp-po').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const prod = purchasableProducts.find(p => p.sku === r.SKU || p.name === r.ProductName), sup = suppliers.find(s => s.name === r.Supplier) || suppliers[0], wh = warehouses.find(w => w.name === r.Warehouse || w.code === r.Warehouse) || warehouses[0];
      const qty = Number(r.Qty) || 0, cost = Number(r.Cost) || prod?.cost || 0;
      if (prod && wh && qty > 0) {
        const total = qty * cost, poNo = Utils.genDocNo('PO'), d = r.Date || Utils.today();
        const items = [{ productId: prod.id, sku: prod.sku || '', name: prod.name, qty, receivedQty: qty, cost, netUnitCost: cost, discVal: 0, discType: 'amt', discAmt: 0 }];
        await adjustPurchaseStock(items, wh.id, 1);
        await FIFO.addLayer({ productId: prod.id, warehouseId: wh.id, qty, unitCost: cost, date: d, refNo: poNo, source: 'PO_IMPORT' });
        await WMSEngine.logMovement({ type: 'IN', date: d, warehouseId: wh.id, warehouseName: wh.name, product: prod, qty, refType: 'PO', refDocNo: poNo, note: 'Excel Import' });
        await DB.save('purchases', { poNo, date: d, dueDate: d, warehouseId: wh.id, warehouseName: wh.name, supplierId: sup?.id || '', supplierName: sup?.name || 'Supplier', paymentMethod: 'Cash', paidAmount: total, dueAmount: 0, paymentStatus: 'Paid', receivingStatus: 'Received', purchaseStage: 'Received', items, subtotal: total, voucherDiscAmt: 0, tax: 0, grandTotal: total });
      }
    }
    renderPurchases(container);
  }, { preset: 'purchases' });
  drawTable();
  if (window.ERP?.pendingOrderExplosion?.targetRoute === 'purchases') {
    const exp = window.ERP.pendingOrderExplosion;
    window.ERP.pendingOrderExplosion = null;
    openPurchaseOrderModal(null, exp.items, `Exploded from BOM: ${exp.bomName}`);
  }
}

/* =========================================================
2. PURCHASE RETURNS (DEBIT NOTES + 2-WAY WMS SYNC)
   ========================================================= */
export async function renderPurchaseReturns(container) {
  const [allReturns, allPurchases, products, allWarehouses, settingsList] = await Promise.all([
    DB.getAll('returns'), DB.getAll('purchases'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const purchases = BranchGuard.filterRecords(allPurchases);
  const settings = settingsList[0] || {};
  const poReturns = allReturns.filter(r => r.type === 'PURCHASE_RETURN');
  let curPage = 1;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex gap-2"><button id="btn-new-pret" class="btn-primary"><i class="fa-solid fa-rotate-left"></i> New Purchase Return</button><button id="btn-exp-pret" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button></div>
      <input id="pr-search" class="input-field w-52 text-xs" placeholder="Search Debit Note..." />
    </div>
    <div class="card overflow-hidden">
      <div class="overflow-x-auto"><table class="w-full text-xs text-left"><thead class="bg-slate-50 border-b text-slate-600"><tr><th class="p-3">Debit Note</th><th class="p-3">Date</th><th class="p-3">Ref PO</th><th class="p-3">Supplier</th><th class="p-3">Settlement</th><th class="p-3 text-right">Amount</th><th class="p-3 text-right">Actions</th></tr></thead><tbody id="pr-tbody" class="divide-y"></tbody></table></div>
      <div id="pr-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>`;

  const reversePurchaseReturn = async (ret) => {
    await adjustPurchaseStock((ret.items || []).map(i => ({ ...i, receivedQty: i.qty })), ret.warehouseId, 1);
    if (ret.fifoBreakdown?.length) await FIFO.reverseConsumption(ret.fifoBreakdown);
    await WMSEngine.removeLogsByRef(ret.returnNo);
    if (ret.refundMethod === 'Deduct Payable Due') {
      const po = (await DB.getAll('purchases')).find(x => x.id === ret.refDocId);
      if (po) { po.dueAmount = Number(po.dueAmount || 0) + Number(ret.totalAmount || 0); po.paymentStatus = po.dueAmount > 0 ? 'Partial' : 'Paid'; await DB.save('purchases', po); }
    } else {
      for (const py of (await DB.getAll('payments')).filter(x => x.refNo === ret.returnNo)) await DB.remove('payments', py.id);
    }
  };

  const openPretModal = (existing = null) => {
    if (!purchases.length) return Utils.toast('No purchase orders available', 'error');
    const selectedId = existing?.refDocId || purchases[purchases.length - 1].id;
    Utils.openModal(existing ? `Edit Return: ${existing.returnNo}` : 'Create Purchase Return (Debit Note)', `
      <form id="f-pret" class="space-y-3 text-xs" novalidate>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div><label class="font-semibold">Date</label><input id="pr-date" type="date" class="input-field" value="${existing?.date || Utils.today()}"></div>
          <div><label class="font-semibold">Ref PO</label><select id="pr-doc" class="input-field" ${existing ? 'disabled' : ''}>${purchases.slice().reverse().map(p => `<option value="${p.id}" ${p.id === selectedId ? 'selected' : ''}>${p.poNo} — ${p.supplierName}</option>`).join('')}</select></div>
          <div><label class="font-semibold">Return From WH</label><select id="pr-wh" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === existing?.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>
        <div class="border rounded-xl overflow-x-auto max-h-56"><table class="w-full text-xs text-left"><thead class="bg-slate-50 border-b"><tr><th class="p-2">Item</th><th class="p-2 text-right">Received</th><th class="p-2 text-right">Unit Cost</th><th class="p-2 text-center">Return Qty</th><th class="p-2 text-right">Debit</th></tr></thead><tbody id="pr-items" class="divide-y"></tbody></table></div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="font-semibold">Settlement</label><select id="pr-meth" class="input-field"><option value="Deduct Payable Due" ${existing?.refundMethod === 'Deduct Payable Due' ? 'selected' : ''}>Deduct A/P Due</option><option value="Cash Refund" ${existing?.refundMethod === 'Cash Refund' ? 'selected' : ''}>Cash Refund</option><option value="Bank/Wallet Refund" ${existing?.refundMethod === 'Bank/Wallet Refund' ? 'selected' : ''}>Bank / Wallet Refund</option></select></div>
          <div><label class="font-semibold">Reason *</label><textarea id="pr-reason" rows="2" class="input-field">${existing?.reason || ''}</textarea></div>
        </div>
        <div class="flex justify-between items-center pt-2 border-t">
          <div class="font-bold text-sm">Debit Total: <span id="pr-tot" class="text-rose-600">0</span></div>
          <div class="flex gap-2"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary">Save Debit Note</button></div>
        </div>
      </form>`, 'xl');

    const draw = () => {
      const po = purchases.find(p => p.id === document.getElementById('pr-doc').value);
      const tbody = document.getElementById('pr-items');
      tbody.innerHTML = (po?.items || []).map((i, idx) => {
        const maxQ = i.receivedQty !== undefined ? Number(i.receivedQty) : Number(i.qty || 0);
        const rate = Number(i.netUnitCost || i.cost || 0);
        const prev = existing?.items?.find(x => x.productId === i.productId)?.qty || 0;
        return `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right">${maxQ}</td><td class="p-2 text-right">${Utils.formatMoney(rate)}</td><td class="p-2"><input type="number" min="0" max="${maxQ}" value="${prev}" data-pri="${idx}" data-prr="${rate}" class="input-field text-xs py-1 text-center mx-auto w-20"></td><td class="p-2 text-right font-bold" id="pr-lt-${idx}">${Utils.formatMoney(prev * rate)}</td></tr>`;
      }).join('');
      const calc = () => { let s = 0; tbody.querySelectorAll('[data-pri]').forEach(el => { const v = (Number(el.value) || 0) * Number(el.dataset.prr); s += v; const c = document.getElementById(`pr-lt-${el.dataset.pri}`); if (c) c.textContent = Utils.formatMoney(v); }); document.getElementById('pr-tot').textContent = Utils.formatMoney(s); };
      tbody.querySelectorAll('[data-pri]').forEach(el => el.oninput = calc); calc();
    };
    document.getElementById('pr-doc').onchange = draw; draw();

    document.getElementById('f-pret').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const po = purchases.find(p => p.id === document.getElementById('pr-doc').value), whId = document.getElementById('pr-wh').value, wh = warehouses.find(w => w.id === whId), date = document.getElementById('pr-date').value || Utils.today(), method = document.getElementById('pr-meth').value, reason = document.getElementById('pr-reason').value.trim();
        if (!reason) return Utils.toast('Enter return reason', 'error');
        const retItems = []; let totalAmount = 0;
        document.querySelectorAll('[data-pri]').forEach(el => { const qty = Number(el.value || 0); if (qty > 0) { const orig = po.items[el.dataset.pri], rate = Number(el.dataset.prr); retItems.push({ productId: orig.productId, name: orig.name, qty, receivedQty: qty, unitRate: rate, cost: rate }); totalAmount += qty * rate; } });
        if (!retItems.length) return Utils.toast('Enter return qty', 'error');
        if (existing) await reversePurchaseReturn(existing);
        const returnNo = existing?.returnNo || Utils.genDocNo('DN');
        const fifoBreakdown = [];
        for (const ri of retItems) {
          const fRes = await FIFO.consume({ productId: ri.productId, warehouseId: whId, qty: ri.qty, fallbackCost: ri.cost });
          fifoBreakdown.push(...fRes.breakdown);
          const pObj = products.find(p => p.id === ri.productId);
          await WMSEngine.logMovement({ type: 'OUT', date, warehouseId: whId, warehouseName: wh?.name || whId, product: pObj || { id: ri.productId, name: ri.name }, qty: ri.qty, refType: 'RETURN', refDocNo: `${returnNo} (${po.poNo})`, note: reason });
        }
        await adjustPurchaseStock(retItems, whId, -1);
        if (method === 'Deduct Payable Due') { po.dueAmount = Math.max(0, Number(po.dueAmount || 0) - totalAmount); po.paymentStatus = po.dueAmount <= 0 ? 'Paid' : 'Partial'; await DB.save('purchases', po); }
        else await DB.save('payments', { date, refNo: returnNo, partyName: `${po.supplierName} (Return)`, direction: 'IN', method, amount: totalAmount });
        await DB.save('returns', { ...(existing || {}), returnNo, date, type: 'PURCHASE_RETURN', refDocId: po.id, refDocNo: po.poNo, partyName: po.supplierName, warehouseId: whId, refundMethod: method, reason, items: retItems, fifoBreakdown, totalAmount });
        Utils.closeModal(); Utils.toast(`Debit Note ${returnNo} saved!`);
        await window.ERP?.refreshWmsBadges?.();
        renderPurchaseReturns(container);
      } catch (err) { Utils.toast(`Save failed: ${err.message}`, 'error'); }
    };
  };

  const drawList = () => {
    const q = document.getElementById('pr-search').value.trim().toLowerCase();
    const list = poReturns.filter(r => !q || `${r.returnNo} ${r.refDocNo} ${r.partyName}`.toLowerCase().includes(q)).slice().reverse();
    const tbody = document.getElementById('pr-tbody');
    const pager = document.getElementById('pr-pager');
    const res = Utils.paginateTable({
      rows: list, page: curPage, pageSize: 50, tbodyEl: tbody, pagerEl: pager,
      renderRow: (r) => `<tr><td class="p-3 font-mono font-bold">${r.returnNo}</td><td class="p-3">${r.date}</td><td class="p-3 font-mono">${r.refDocNo}</td><td class="p-3 font-semibold">${r.partyName}</td><td class="p-3">${r.refundMethod}</td><td class="p-3 text-right font-bold text-rose-600" data-sort="${r.totalAmount || 0}">${Utils.formatMoney(r.totalAmount)}</td><td class="p-3 text-right whitespace-nowrap space-x-1"><button data-pr-pr="${r.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>${canMod() ? `<button data-ed-pr="${r.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-pr="${r.id}" class="text-rose-600 px-1">Delete</button>` : ''}</td></tr>`,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No purchase returns recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawList(); }
    });
    curPage = res.page;
    tbody.querySelectorAll('[data-ed-pr]').forEach(b => b.onclick = () => openPretModal(poReturns.find(x => x.id === b.dataset.edPr)));
    tbody.querySelectorAll('[data-dl-pr]').forEach(b => b.onclick = async () => { const r = poReturns.find(x => x.id === b.dataset.dlPr); if (r && confirm(`Delete ${r.returnNo}?`)) { await reversePurchaseReturn(r); await DB.remove('returns', r.id); await window.ERP?.refreshWmsBadges?.(); renderPurchaseReturns(container); } });
    tbody.querySelectorAll('[data-pr-pr]').forEach(b => b.onclick = () => {
      const r = poReturns.find(x => x.id === b.dataset.prPr);
      Utils.printDocument({ title: 'DEBIT NOTE', docNo: r.returnNo, date: r.date, statusBadge: 'PROCESSED', partyTitle: 'Supplier', partyName: r.partyName, partyMeta: `Ref: ${r.refDocNo}<br/>${Utils.nl2br(r.reason)}`, bodyHTML: `<table><thead><tr><th>Item</th><th style="text-align:right;">Qty</th><th style="text-align:right;">Rate</th><th style="text-align:right;">Debit</th></tr></thead><tbody>${(r.items || []).map(i => `<tr><td>${i.name}</td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.unitRate)}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney(i.qty * i.unitRate)}</td></tr>`).join('')}</tbody></table>`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL DEBIT: ${Utils.formatMoney(r.totalAmount)}</div>`, settings, forceA4: true });
    });
    Utils.enableTableSort?.(container);
  };
  document.getElementById('pr-search').oninput = Utils.debounce(() => { curPage = 1; drawList(); }, 220);
  document.getElementById('btn-new-pret').onclick = () => openPretModal();
  document.getElementById('btn-exp-pret').onclick = () => ExcelTool.exportJSON(poReturns, `Purchase_Returns_${Utils.today()}.xlsx`, 'PurchaseReturns');
  drawList();
}

/* =========================================================
3. SUPPLIERS & VENDOR MASTER (360° PAYABLE LEDGER + EXCEL IMPORT/EXPORT)
   ========================================================= */
export async function renderSuppliers(container) {
  const [suppliers, allPurchases, allPayments, payMethods] = await Promise.all([
    DB.getAll('suppliers'),
    DB.getAll('purchases').catch(() => []),
    DB.getAll('payments').catch(() => []),
    DB.getAll('paymentMethods').catch(() => [])
  ]);

  const getSupplierStats = (sup) => {
    const pos = allPurchases.filter(p => p.supplierId === sup.id || (!p.supplierId && p.supplierName === sup.name));
    const totalPurchased = pos.reduce((a, p) => a + Number(p.grandTotal ?? p.total ?? 0), 0);
    const totalPaid = pos.reduce((a, p) => a + Number(p.paidAmount || 0), 0);
    const totalDue = pos.reduce((a, p) => a + Number(p.dueAmount || 0), 0);
    return { pos, poCount: pos.length, totalPurchased, totalPaid, totalDue };
  };

  const grandPurchased = suppliers.reduce((a, s) => a + getSupplierStats(s).totalPurchased, 0);
  const grandDue = suppliers.reduce((a, s) => a + getSupplierStats(s).totalDue, 0);
  const activeCount = suppliers.filter(s => s.active !== false).length;

  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Suppliers</p><p class="text-xl font-bold text-slate-800">${suppliers.length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Active Vendors</p><p class="text-xl font-bold text-emerald-600">${activeCount}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Purchase Volume</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(grandPurchased)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Payables Due (A/P)</p><p class="text-xl font-bold text-rose-600">${Utils.formatMoney(grandDue)}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        ${canMod() ? `<button id="btn-new-sup" class="btn-primary"><i class="fa-solid fa-plus"></i> Add Supplier</button>` : ''}
        <button id="btn-exp-sup" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        ${canMod() ? `<label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-sup" accept=".xlsx,.csv" class="hidden" /></label>` : ''}
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="sup-pgsize" class="input-field w-24 text-xs"><option value="25">25 / pg</option><option value="50" selected>50 / pg</option><option value="100">100 / pg</option><option value="99999">All</option></select>
        <select id="sup-due-flt" class="input-field w-32 text-xs"><option value="">All Vendors</option><option value="DUE">Payable Due</option><option value="CLEAR">Settled</option></select>
        <input id="sup-search" class="input-field w-44 sm:w-52 text-xs" placeholder="Search Code, Name, Phone..." />
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">Code / Supplier Name</th>
              <th class="p-3">Contact &amp; Phone</th>
              <th class="p-3">Email &amp; Address</th>
              <th class="p-3 text-right">Total Purchased</th>
              <th class="p-3 text-right">Payable Due (A/P)</th>
              <th class="p-3 text-right">Actions</th>
            </tr>
          </thead>
          <tbody id="sup-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="sup-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const openSupplierModal = (existing = null) => {
    const s = existing || {
      code: `SUP-${1001 + suppliers.length}`,
      name: '',
      contact: '',
      phone: '',
      email: '',
      address: '',
      note: '',
      active: true
    };

    Utils.openModal(existing ? `Edit Supplier: ${s.name}` : 'Add New Supplier', `
      <form id="f-sup" class="space-y-3 text-xs" novalidate>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-2.5">
          <div><label class="font-semibold block mb-0.5">Supplier Code</label><input id="sup-code" class="input-field font-mono uppercase" value="${s.code || ''}" /></div>
          <div class="md:col-span-2"><label class="font-semibold block mb-0.5">Supplier / Company Name *</label><input id="sup-name" class="input-field" value="${(s.name || '').replace(/"/g, '&quot;')}" required /></div>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-2.5">
          <div><label class="font-semibold block mb-0.5">Contact Person</label><input id="sup-contact" class="input-field" value="${(s.contact || '').replace(/"/g, '&quot;')}" /></div>
          <div><label class="font-semibold block mb-0.5">Phone</label><input id="sup-phone" class="input-field" value="${(s.phone || '').replace(/"/g, '&quot;')}" /></div>
          <div><label class="font-semibold block mb-0.5">Email</label><input id="sup-email" type="email" class="input-field" value="${(s.email || '').replace(/"/g, '&quot;')}" /></div>
        </div>
        <div><label class="font-semibold block mb-0.5">Address</label><textarea id="sup-addr" rows="2" class="input-field">${s.address || ''}</textarea></div>
        <div><label class="font-semibold block mb-0.5">Bank Info / Remarks</label><textarea id="sup-note" rows="2" class="input-field" placeholder="Bank account, payment terms, notes...">${s.note || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Supplier</button>
        </div>
      </form>`, 'md');

    document.getElementById('f-sup').onsubmit = async (e) => {
      e.preventDefault();
      const name = document.getElementById('sup-name').value.trim();
      if (!name) return Utils.toast('Supplier name is required', 'error');
      const code = document.getElementById('sup-code').value.trim().toUpperCase() || `SUP-${1001 + suppliers.length}`;

      await DB.save('suppliers', {
        ...s,
        code,
        name,
        contact: document.getElementById('sup-contact').value.trim(),
        phone: document.getElementById('sup-phone').value.trim(),
        email: document.getElementById('sup-email').value.trim(),
        address: document.getElementById('sup-addr').value.trim(),
        note: document.getElementById('sup-note').value.trim()
      });
      await Audit.log(existing ? 'SUPPLIER_UPDATED' : 'SUPPLIER_CREATED', 'purchases', `${code} - ${name}`);
      Utils.closeModal();
      Utils.toast(`Supplier "${name}" saved!`);
      renderSuppliers(container);
    };
  };

  const openSupplierInspector = (supId) => {
    const s = suppliers.find(x => x.id === supId);
    if (!s) return;
    const st = getSupplierStats(s);
    const relPays = allPayments.filter(p => p.direction === 'OUT' && p.partyName === s.name);

    Utils.openModal(`360° Supplier Profile — ${s.name}`, `
      <div class="space-y-4 text-xs">
        <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
          <div class="p-3 rounded-xl border bg-slate-50">
            <div class="text-[10px] font-bold uppercase text-slate-500">Vendor Code</div>
            <div class="font-mono font-bold text-sm mt-0.5">${s.code || '-'}</div>
            <div class="text-[11px] text-slate-500">${s.phone || 'No phone'}</div>
          </div>
          <div class="p-3 rounded-xl border bg-blue-50 border-blue-200">
            <div class="text-[10px] font-bold uppercase text-slate-500">Total Purchased</div>
            <div class="font-extrabold text-sm text-blue-700 mt-0.5">${Utils.formatMoney(st.totalPurchased)}</div>
            <div class="text-[11px] text-slate-500">${st.poCount} Purchase Order(s)</div>
          </div>
          <div class="p-3 rounded-xl border bg-emerald-50 border-emerald-200">
            <div class="text-[10px] font-bold uppercase text-slate-500">Total Paid</div>
            <div class="font-extrabold text-sm text-emerald-700 mt-0.5">${Utils.formatMoney(st.totalPaid)}</div>
            <div class="text-[11px] text-slate-500">${relPays.length} payment(s)</div>
          </div>
          <div class="p-3 rounded-xl border ${st.totalDue > 0 ? 'bg-rose-50 border-rose-200' : 'bg-slate-50'}">
            <div class="text-[10px] font-bold uppercase text-slate-500">Payable Due (A/P)</div>
            <div class="font-extrabold text-sm ${st.totalDue > 0 ? 'text-rose-600' : 'text-slate-700'} mt-0.5">${Utils.formatMoney(st.totalDue)}</div>
            <div class="text-[11px] text-slate-500">${st.totalDue > 0 ? 'Outstanding balance' : 'All settled ✓'}</div>
          </div>
        </div>

        ${s.address || s.note ? `
          <div class="p-3 rounded-xl bg-slate-50 border space-y-1">
            ${s.address ? `<div><strong>Address:</strong> ${Utils.nl2br(s.address)}</div>` : ''}
            ${s.note ? `<div><strong>Notes / Bank Info:</strong> ${Utils.nl2br(s.note)}</div>` : ''}
          </div>` : ''}

        <div class="border rounded-xl overflow-x-auto max-h-56">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr><th class="p-2">PO No</th><th class="p-2">Date</th><th class="p-2 text-right">Total</th><th class="p-2 text-right">Paid</th><th class="p-2 text-right">Due</th><th class="p-2">Status</th></tr>
            </thead>
            <tbody class="divide-y">
              ${!st.pos.length
                ? `<tr><td colspan="6" class="p-4 text-center text-slate-400">No purchase orders from this supplier yet.</td></tr>`
                : st.pos.slice().reverse().map(po => `
                    <tr>
                      <td class="p-2 font-mono font-bold">${po.poNo}</td>
                      <td class="p-2">${po.date}</td>
                      <td class="p-2 text-right font-bold">${Utils.formatMoney(po.grandTotal)}</td>
                      <td class="p-2 text-right text-emerald-700">${Utils.formatMoney(po.paidAmount || 0)}</td>
                      <td class="p-2 text-right font-bold ${Number(po.dueAmount) > 0 ? 'text-rose-600' : 'text-slate-400'}">${Utils.formatMoney(po.dueAmount || 0)}</td>
                      <td class="p-2"><span class="badge ${Number(po.dueAmount) > 0 ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'}">${po.paymentStatus || 'Paid'}</span></td>
                    </tr>`).join('')}
            </tbody>
          </table>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          ${st.totalDue > 0 ? `<button id="insp-sup-pay" class="btn-primary text-xs bg-emerald-600"><i class="fa-solid fa-money-bill-wave"></i> Settle A/P Due (${Utils.formatMoney(st.totalDue)})</button>` : ''}
          ${canMod() ? `<button id="insp-sup-ed" class="btn-primary text-xs"><i class="fa-solid fa-pen"></i> Edit Supplier</button>` : ''}
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary text-xs">Close</button>
        </div>
      </div>`, 'lg');

    if (canMod()) {
      document.getElementById('insp-sup-ed').onclick = () => { Utils.closeModal(); openSupplierModal(s); };
    }
    const payBtn = document.getElementById('insp-sup-pay');
    if (payBtn) {
      payBtn.onclick = () => {
        Utils.openModal(`Pay Supplier — ${s.name}`, `
          <form id="f-sup-bulkpay" class="space-y-3 text-xs" novalidate>
            <div class="p-3 bg-rose-50 border border-rose-200 rounded-xl">Total A/P Due: <strong class="text-rose-700">${Utils.formatMoney(st.totalDue)}</strong></div>
            <div class="grid grid-cols-2 gap-3">
              <div><label class="font-semibold">Payment Date</label><input id="sbp-d" type="date" class="input-field" value="${Utils.today()}"></div>
              <div><label class="font-semibold">Amount</label><input id="sbp-a" type="number" min="1" max="${st.totalDue}" step="any" class="input-field" value="${st.totalDue}"></div>
            </div>
            <div><label class="font-semibold">Payment Method</label><select id="sbp-m" class="input-field">${payMethods.filter(m => m.active !== false && m.type !== 'Credit').map(m => `<option>${m.name}</option>`).join('')}</select></div>
            <div><label class="font-semibold">Remark</label><input id="sbp-n" class="input-field" placeholder="Supplier payment reference..." /></div>
            <div class="flex justify-end gap-2 pt-2 border-t"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary">Confirm Payment</button></div>
          </form>`, 'md');

        document.getElementById('f-sup-bulkpay').onsubmit = async (e) => {
          e.preventDefault();
          let rem = Math.min(st.totalDue, Math.max(0, Number(document.getElementById('sbp-a').value) || 0));
          if (rem <= 0) return Utils.toast('Enter valid amount', 'error');
          const payDate = document.getElementById('sbp-d').value || Utils.today();
          const payMeth = document.getElementById('sbp-m').value;
          const payNote = document.getElementById('sbp-n').value.trim();

          const unpaidPos = st.pos.filter(p => Number(p.dueAmount || 0) > 0).sort((a, b) => String(a.date).localeCompare(String(b.date)));
          for (const po of unpaidPos) {
            if (rem <= 0) break;
            const alloc = Math.min(Number(po.dueAmount), rem);
            po.paidAmount = Number(po.paidAmount || 0) + alloc;
            po.dueAmount = Math.max(0, Number(po.grandTotal) - po.paidAmount);
            po.paymentStatus = po.dueAmount <= 0 ? 'Paid' : 'Partial';
            await DB.save('purchases', po);
            await DB.save('payments', { date: payDate, refNo: po.poNo, partyName: s.name, direction: 'OUT', method: payMeth, amount: alloc, note: payNote });
            rem -= alloc;
          }
          Utils.closeModal();
          Utils.toast('Supplier payment recorded!');
          renderSuppliers(container);
        };
      };
    }
  };

  const renderSupRow = (s) => {
    const st = getSupplierStats(s);
    return `
      <tr class="clickable-row" data-insp-sup="${s.id}">
        <td class="p-3">
          <div class="font-bold text-slate-800">${s.name}</div>
          <div class="font-mono text-[10px] text-slate-400">${s.code || '-'} • ${st.poCount} PO(s)</div>
        </td>
        <td class="p-3">
          <div class="font-semibold text-slate-700">${s.contact || '-'}</div>
          <div class="text-[11px] text-slate-500">${s.phone || '-'}</div>
        </td>
        <td class="p-3">
          <div class="text-slate-600">${s.email || '-'}</div>
          <div class="text-[11px] text-slate-400 max-w-[220px] truncate">${s.address || '-'}</div>
        </td>
        <td class="p-3 text-right font-bold text-blue-700" data-sort="${st.totalPurchased}">${Utils.formatMoney(st.totalPurchased)}</td>
        <td class="p-3 text-right font-bold ${st.totalDue > 0 ? 'text-rose-600' : 'text-emerald-600'}" data-sort="${st.totalDue}">${Utils.formatMoney(st.totalDue)}</td>
        <td class="p-3 text-right whitespace-nowrap space-x-1">
          ${canMod() ? `<button data-ed-sup="${s.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-sup="${s.id}" class="text-rose-600 px-1">Delete</button>` : ''}
        </td>
      </tr>`;
  };

  const drawTable = () => {
    const q = document.getElementById('sup-search').value.trim().toLowerCase();
    const df = document.getElementById('sup-due-flt').value;
    const list = suppliers.filter(s => {
      const st = getSupplierStats(s);
      if (df === 'DUE' && st.totalDue <= 0) return false;
      if (df === 'CLEAR' && st.totalDue > 0) return false;
      return !q || `${s.code || ''} ${s.name || ''} ${s.contact || ''} ${s.phone || ''} ${s.email || ''}`.toLowerCase().includes(q);
    });

    const tbody = document.getElementById('sup-tbody');
    const pager = document.getElementById('sup-pager');
    const res = Utils.paginateTable({
      rows: list, page: curPage, pageSize, tbodyEl: tbody, pagerEl: pager, renderRow: renderSupRow,
      emptyHtml: `<tr><td colspan="6" class="p-8 text-center text-slate-400">No suppliers found.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawTable(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-sup]').forEach(tr => tr.onclick = (e) => {
      if (!e.target.closest('button')) openSupplierInspector(tr.dataset.inspSup);
    });
    tbody.querySelectorAll('[data-ed-sup]').forEach(b => b.onclick = () => openSupplierModal(suppliers.find(x => x.id === b.dataset.edSup)));
    tbody.querySelectorAll('[data-dl-sup]').forEach(b => b.onclick = async () => {
      const s = suppliers.find(x => x.id === b.dataset.dlSup);
      if (!s || !confirm(`Delete supplier "${s.name}"?`)) return;
      await DB.remove('suppliers', s.id);
      await Audit.log('SUPPLIER_DELETED', 'purchases', `${s.code || ''} - ${s.name}`);
      Utils.toast('Supplier deleted!');
      renderSuppliers(container);
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('sup-search').oninput = Utils.debounce(() => { curPage = 1; drawTable(); }, 220);
  document.getElementById('sup-due-flt').onchange = () => { curPage = 1; drawTable(); };
  document.getElementById('sup-pgsize').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawTable(); };
  if (canMod()) {
    document.getElementById('btn-new-sup').onclick = () => openSupplierModal();
    document.getElementById('inp-imp-sup').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
      for (const r of rows) {
        const name = String(r.Name || r.Supplier || '').trim();
        if (!name) continue;
        const code = String(r.Code || '').trim().toUpperCase();
        const existing = suppliers.find(x => (code && String(x.code || '').toUpperCase() === code) || String(x.name || '').toLowerCase() === name.toLowerCase());
        await DB.save('suppliers', {
          ...(existing || {}),
          code: code || existing?.code || `SUP-${1001 + suppliers.length}`,
          name,
          contact: String(r.Contact || existing?.contact || '').trim(),
          phone: String(r.Phone || existing?.phone || '').trim(),
          email: String(r.Email || existing?.email || '').trim(),
          address: String(r.Address || existing?.address || '').trim(),
          note: String(r.Note || existing?.note || '').trim(),
          active: true
        });
      }
      renderSuppliers(container);
    }, { preset: 'suppliers' });
  }
  document.getElementById('btn-exp-sup').onclick = () => {
    const rows = suppliers.map(s => {
      const st = getSupplierStats(s);
      return {
        Code: s.code || '',
        Name: s.name || '',
        Contact: s.contact || '',
        Phone: s.phone || '',
        Email: s.email || '',
        Address: s.address || '',
        TotalPurchased: st.totalPurchased,
        PayableDue: st.totalDue,
        Note: s.note || ''
      };
    });
    ExcelTool.exportJSON(rows, `Suppliers_${Utils.today()}.xlsx`, 'Suppliers');
  };
  drawTable();
}

export const renderSupplierList = renderSuppliers;
// === END OF purchases.js ===
