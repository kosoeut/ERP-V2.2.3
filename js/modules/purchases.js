import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { StockControl, PURCHASE_PIPELINE_STAGES } from '../core/stock-control.js';
import { WMSEngine } from '../core/wms-engine.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Audit } from '../core/audit.js';
import { explodeBomComponents } from './bom.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;

async function launchScanInto(onCode) {
  try {
    const mod = await import('../core/scanner.js');
    const sc = mod.Scanner || mod.default;
    if (sc?.open) return sc.open(onCode);
    if (sc?.scan) return sc.scan(onCode);
    if (sc?.start) return sc.start(onCode);
    Utils.toast('Scanner module not configured', 'error');
  } catch (err) {
    Utils.toast('Scanner error: ' + err.message, 'error');
  }
}

async function adjustWarehouseStock(whId, items, multiplier) {
  const allProds = await DB.getAll('products');
  for (const l of (items || [])) {
    const qty = Number(l.qty || 0);
    if (qty <= 0) continue;
    const targetWh = l.warehouseId || whId;
    const p = allProds.find(x => x.id === l.productId);
    if (p && targetWh) {
      p.stock = p.stock || {};
      p.stock[targetWh] = Number(p.stock[targetWh] || 0) + (multiplier * qty);
      if (multiplier > 0 && Number(l.netUnitCost || l.cost) > 0) {
        p.cost = Math.round(Number(l.netUnitCost || l.cost));
      }
      await DB.save('products', p);
    }
  }
}

async function reversePoStock(po) {
  if (Array.isArray(po.receipts) && po.receipts.length > 0) {
    for (const r of po.receipts) {
      await adjustWarehouseStock(r.warehouseId || po.warehouseId, r.items || [], -1);
    }
  } else {
    const receivedLines = (po.items || []).map(i => ({
      ...i,
      qty: i.receivedQty !== undefined ? Number(i.receivedQty) : Number(i.qty || 0)
    }));
    await adjustWarehouseStock(po.warehouseId, receivedLines, -1);
  }
}

function calcReceivingStatus(items = []) {
  const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
  const received = items.reduce((a, i) => a + Number(i.receivedQty || 0), 0);
  if (received <= 0) return 'Pending';
  if (received >= ordered) return 'Received';
  return 'Partial';
}

function buildPurchasePipelineBar(stageId) {
  const curIdx = Math.max(0, PURCHASE_PIPELINE_STAGES.findIndex(st => st.id === stageId));
  return PURCHASE_PIPELINE_STAGES.map((st, idx) => {
    const active = idx <= curIdx;
    return `<div class="p-1.5 rounded-lg text-center font-bold ${active ? 'bg-indigo-600 text-white shadow-xs' : 'bg-slate-100 text-slate-400'}">
      <div class="text-[9px] opacity-80">Step ${idx + 1}</div>
      <div class="text-[10px] truncate">${st.id}</div>
    </div>`;
  }).join('');
}

function buildPoBomPartsHtml(bomProd, qty, allProducts, warehouses) {
  const sets = Math.max(1, Number(qty) || 1);
  return (bomProd.bom || []).map(comp => {
    const raw = allProducts.find(x => x.id === comp.productId);
    const needQty = +(Number(comp.qty || 0) * sets).toFixed(2);
    const totalStk = warehouses.reduce((s, w) => s + Number(raw?.stock?.[w.id] || 0), 0);
    const unitCost = Number(raw?.cost || 0);
    return `<div class="flex justify-between gap-2 text-[10px] leading-tight">
      <span class="truncate text-purple-900">• ${raw?.name || comp.productId}</span>
      <span class="whitespace-nowrap text-slate-600">×${needQty} <span class="opacity-75">@${Utils.formatMoney(unitCost)} (Stk: ${totalStk})</span></span>
    </div>`;
  }).join('');
}

function buildPoBomPreviewBox(bomProd, qty, idx, allProducts, warehouses) {
  if (!bomProd || bomProd.type !== 'bom' || !(bomProd.bom || []).length) return '';
  return `
    <div class="mt-1.5 p-2 rounded-lg bg-purple-50 border border-purple-200 space-y-1">
      <div class="flex justify-between items-center gap-2">
        <span class="text-[10px] font-bold text-purple-800 uppercase">
          <i class="fa-solid fa-layer-group mr-1"></i>BOM Parts (${bomProd.bom.length})
        </span>
        <button type="button" data-po-explode="${idx}"
          class="px-2 py-0.5 bg-purple-600 hover:bg-purple-700 text-white rounded text-[10px] font-semibold transition">
          <i class="fa-solid fa-diagram-project mr-1"></i>Explode to Parts
        </button>
      </div>
      <div id="po-bom-parts-${idx}" class="space-y-0.5">
        ${buildPoBomPartsHtml(bomProd, qty, allProducts, warehouses)}
      </div>
    </div>`;
}

function printGRN(po, grn, settings) {
  if (!po || !grn) return;
  const totAcc = (grn.items || []).reduce((a, x) => a + Number(x.qty || 0), 0);
  const totRej = (grn.items || []).reduce((a, x) => a + Number(x.rejectedQty || 0), 0);
  Utils.printDocument({
    title: 'GOODS RECEIVED NOTE (GRN & QC)',
    docNo: grn.grnNo,
    date: grn.date || Utils.today(),
    statusBadge: (grn.qcStatus || 'QC PASSED').toUpperCase(),
    partyTitle: 'Supplier / Reference PO',
    partyName: `${po.supplierName} (Ref: ${po.poNo})`,
    partyMeta: `Warehouse: ${grn.warehouseName || po.warehouseName} | Inspector: ${grn.qcBy || 'Warehouse Team'}${grn.note ? '<br/>' + Utils.nl2br(grn.note) : ''}`,
    bodyHTML: `<table>
      <thead><tr><th>#</th><th>Product</th><th style="text-align:right;">Accepted Qty</th><th style="text-align:right;">Rejected / Dmg</th><th style="text-align:right;">Unit Cost</th></tr></thead>
      <tbody>
        ${(grn.items || []).map((i, idx) => `
          <tr>
            <td>${idx + 1}</td>
            <td><strong>${i.name}</strong></td>
            <td style="text-align:right;font-weight:700;color:#047857;">${i.qty || 0}</td>
            <td style="text-align:right;color:${Number(i.rejectedQty || 0) > 0 ? '#dc2626' : '#64748b'};">${i.rejectedQty || 0}</td>
            <td style="text-align:right;">${Utils.formatMoney(i.cost || 0)}</td>
          </tr>`).join('')}
      </tbody>
    </table>`,
    totalsHTML: `<div>Total Accepted (Stocked): <strong>${totAcc}</strong></div><div>Total Rejected: <strong>${totRej}</strong></div>`,
    settings,
    forceA4: true
  });
}

/* =========================================================
1. SUPPLIERS (PAGINATED + DEBOUNCED SEARCH)
   ========================================================= */
export async function renderSuppliers(container) {
  const [suppliers, terms, purchases] = await Promise.all([
    DB.getAll('suppliers'), DB.getAll('paymentTerms'), DB.getAll('purchases')
  ]);

  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-add-sup" class="btn-primary"><i class="fa-solid fa-plus"></i> Add Supplier</button>
        <button id="btn-exp-sup" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-sup" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="sup-page-size" class="input-field w-24 text-xs" title="Rows per page">
          <option value="25">25 / pg</option>
          <option value="50" selected>50 / pg</option>
          <option value="100">100 / pg</option>
          <option value="99999">All</option>
        </select>
        <input id="sup-search" class="input-field w-56 text-xs" placeholder="Search supplier..." />
      </div>
    </div>
    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Supplier (Click for 360° Profile)</th><th class="p-3">Contact</th><th class="p-3">Address</th><th class="p-3">Payment Term</th><th class="p-3 text-right">Payable (A/P)</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody id="sup-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="sup-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const openSupModal = (existing = null) => {
    const s = existing || { code: `SUP-${Math.floor(100 + Math.random() * 900)}`, name: '', contact: '', phone: '', email: '', address: '', note: '', paymentTermId: terms[0]?.id || '' };
    Utils.openModal(existing ? 'Edit Supplier' : 'Add Supplier', `
      <form id="f-sup" class="space-y-3" novalidate>
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Code</label><input id="s-code" class="input-field" value="${s.code || ''}"></div>
          <div><label class="text-xs font-semibold">Supplier Name *</label><input id="s-name" class="input-field" value="${s.name}"></div>
          <div><label class="text-xs font-semibold">Contact Person</label><input id="s-con" class="input-field" value="${s.contact || ''}"></div>
          <div><label class="text-xs font-semibold">Phone</label><input id="s-ph" class="input-field" value="${s.phone || ''}"></div>
          <div><label class="text-xs font-semibold">Email</label><input id="s-em" type="email" class="input-field" value="${s.email || ''}"></div>
          <div><label class="text-xs font-semibold">Payment Term</label><select id="s-term" class="input-field">${terms.map(t => `<option value="${t.id}" ${t.id === s.paymentTermId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
        </div>
        <div><label class="text-xs font-semibold">Full Address (Paragraph)</label><textarea id="s-addr" rows="3" class="input-field">${s.address || ''}</textarea></div>
        <div><label class="text-xs font-semibold">Supplier Remarks / Bank Info (Paragraph)</label><textarea id="s-note" rows="2" class="input-field">${s.note || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Save Supplier</button>
        </div>
      </form>`, 'md');

    document.getElementById('f-sup').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const name = document.getElementById('s-name').value.trim();
        if (!name) return Utils.toast('Enter Supplier Name', 'error');
        await DB.save('suppliers', {
          ...s,
          code: document.getElementById('s-code').value.trim() || `SUP-${Math.floor(100 + Math.random() * 900)}`,
          name,
          contact: document.getElementById('s-con').value.trim(),
          phone: document.getElementById('s-ph').value.trim(),
          email: document.getElementById('s-em').value.trim(),
          paymentTermId: document.getElementById('s-term').value,
          address: document.getElementById('s-addr').value.trim(),
          note: document.getElementById('s-note').value.trim()
        });
        await Audit.log(existing ? 'SUPPLIER_UPDATED' : 'SUPPLIER_CREATED', 'purchases', name);
        Utils.closeModal(); Utils.toast('Supplier saved!'); renderSuppliers(container);
      } catch (err) { Utils.toast(`Save failed: ${err.message}`, 'error'); }
    };
  };

  const apBySup = {};
  purchases.forEach(p => {
    if (p.supplierId) apBySup[p.supplierId] = (apBySup[p.supplierId] || 0) + Number(p.dueAmount || 0);
  });

  const renderSupRow = (s) => {
    const term = terms.find(t => t.id === s.paymentTermId);
    const apDue = Number(apBySup[s.id] || 0);
    return `
      <tr class="clickable-row" data-insp-sup="${s.id}">
        <td class="p-3"><div class="font-bold text-slate-800">${s.name}</div><div class="font-mono text-[11px] text-slate-400">${s.code || '-'}</div></td>
        <td class="p-3"><div>${s.contact || '-'}</div><div class="text-slate-400">${s.phone || ''}</div></td>
        <td class="p-3 text-slate-500 max-w-[200px] whitespace-pre-line">${s.address || '-'}</td>
        <td class="p-3"><span class="badge bg-slate-100 text-slate-700">${term?.name || 'COD'}</span></td>
        <td class="p-3 text-right font-bold ${apDue > 0 ? 'text-rose-600' : 'text-emerald-600'}" data-sort="${apDue}">${Utils.formatMoney(apDue)}</td>
        <td class="p-3 text-right whitespace-nowrap space-x-2">${canMod() ? `<button data-ed-s="${s.id}" class="text-blue-600 font-semibold">Edit</button><button data-dl-s="${s.id}" class="text-rose-600">Delete</button>` : ''}</td>
      </tr>`;
  };

  const drawSup = () => {
    const q = document.getElementById('sup-search').value.trim().toLowerCase();
    const list = suppliers.filter(s => !q || `${s.code || ''} ${s.name} ${s.phone || ''}`.toLowerCase().includes(q));
    const tbody = document.getElementById('sup-tbody');
    const pager = document.getElementById('sup-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderSupRow,
      emptyHtml: `<tr><td colspan="6" class="p-6 text-center text-slate-400">No suppliers found.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawSup(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-sup]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      const s = suppliers.find(x => x.id === tr.dataset.inspSup);
      const sPOs = purchases.filter(p => p.supplierId === s.id).slice(-8).reverse();
      const totalBought = purchases.filter(p => p.supplierId === s.id).reduce((a, b) => a + Number(b.total || 0), 0);
      const apDue = Number(apBySup[s.id] || 0);
      Utils.openModal(`360° Supplier Profile — ${s.name}`, `
        <div class="space-y-3 text-xs">
          <div class="grid grid-cols-3 gap-2.5">
            <div class="p-3 bg-blue-50 rounded-xl border border-blue-200"><div class="text-slate-500">Total POs</div><div class="text-lg font-extrabold text-blue-700">${purchases.filter(p => p.supplierId === s.id).length}</div></div>
            <div class="p-3 bg-slate-50 rounded-xl border"><div class="text-slate-500">Total Purchased</div><div class="text-lg font-extrabold text-slate-800">${Utils.formatMoney(totalBought)}</div></div>
            <div class="p-3 bg-rose-50 rounded-xl border border-rose-200"><div class="text-slate-500">Payable Due (A/P)</div><div class="text-lg font-extrabold text-rose-700">${Utils.formatMoney(apDue)}</div></div>
          </div>
          <div class="p-3 bg-slate-50 rounded-xl border"><div><strong>Address:</strong> ${Utils.nl2br(s.address || '-')}</div>${s.note ? `<div class="mt-1"><strong>Notes:</strong> ${Utils.nl2br(s.note)}</div>` : ''}</div>
          <div class="card p-3"><div class="font-bold mb-1.5">Recent Purchase Orders</div>${!sPOs.length ? '<p class="text-slate-400">No POs yet.</p>' : sPOs.map(po => `<div class="py-1 border-b last:border-0 flex justify-between"><span><strong class="font-mono">${po.poNo}</strong> (${po.date}) • ${po.warehouseName}</span><span><span class="badge bg-slate-100 mr-1">${po.paymentStatus}</span><strong>${Utils.formatMoney(po.total)}</strong></span></div>`).join('')}</div>
        </div>`, 'lg');
    });
    tbody.querySelectorAll('[data-ed-s]').forEach(b => b.onclick = () => openSupModal(suppliers.find(x => x.id === b.dataset.edS)));
    tbody.querySelectorAll('[data-dl-s]').forEach(b => b.onclick = async () => { if (confirm('Delete supplier?')) { await DB.remove('suppliers', b.dataset.dlS); renderSuppliers(container); } });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('sup-search').oninput = Utils.debounce(() => { curPage = 1; drawSup(); }, 220);
  document.getElementById('sup-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawSup(); };
  document.getElementById('btn-add-sup').onclick = () => openSupModal();
  document.getElementById('btn-exp-sup').onclick = () => ExcelTool.exportJSON(suppliers, `Suppliers_${Utils.today()}.xlsx`, 'Suppliers');
  document.getElementById('inp-imp-sup').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) if (r.Name) await DB.save('suppliers', { code: r.Code || `SUP-${Math.floor(100 + Math.random() * 900)}`, name: r.Name, contact: r.Contact || '', phone: r.Phone || '', email: r.Email || '', address: r.Address || '', note: r.Note || '', paymentTermId: terms[0]?.id || '' });
    renderSuppliers(container);
  });
  drawSup();
}

/* =========================================================
2. PURCHASE ORDERS (DEFAULT INCOMING FOR WMS + 2-WAY WMS SYNC)
   ========================================================= */
export async function renderPurchases(container) {
  const [allPurchases, suppliers, products, allWarehouses, taxTiers, payTerms, payMethods, settingsList] = await Promise.all([
    DB.getAll('purchases'), DB.getAll('suppliers'), DB.getAll('products'), DB.getAll('warehouses'),
    DB.getAll('taxTiers'), DB.getAll('paymentTerms'), DB.getAll('paymentMethods'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(allWarehouses) : allWarehouses;
  const purchases = BranchGuard.filterRecords ? BranchGuard.filterRecords(allPurchases) : allPurchases;
  const settings = settingsList[0] || {};

  const totalSpend = purchases.reduce((a, p) => a + Number(p.total || 0), 0);
  const totalAP = purchases.reduce((a, p) => a + Number(p.dueAmount || 0), 0);
  const pendingGRN = purchases.filter(p => (p.receivingStatus || 'Received') !== 'Received').length;
  const unbilledCount = purchases.filter(p => !p.vendorBillNo).length;

  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Purchase Orders</p><p class="text-xl font-bold text-slate-800">${purchases.length} <span class="text-xs text-purple-600">(${unbilledCount} unbilled)</span></p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Purchase Spend</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(totalSpend)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Payables Due (A/P)</p><p class="text-xl font-bold text-rose-600">${Utils.formatMoney(totalAP)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Pending / Partial Receiving</p><p class="text-xl font-bold text-indigo-600">${pendingGRN}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-po" class="btn-primary"><i class="fa-solid fa-cart-plus"></i> New Purchase Order</button>
        <button id="btn-exp-po" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-po" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="po-page-size" class="input-field w-24 text-xs" title="Rows per page">
          <option value="25">25 / pg</option>
          <option value="50" selected>50 / pg</option>
          <option value="100">100 / pg</option>
          <option value="99999">All</option>
        </select>
        <select id="po-stage-flt" class="input-field w-36 text-xs">
          <option value="">All Pipeline Stages</option>
          ${PURCHASE_PIPELINE_STAGES.map(st => `<option value="${st.id}">${st.label}</option>`).join('')}
        </select>
        <select id="po-pay-flt" class="input-field w-32 text-xs">
          <option value="">All Payment</option><option value="Paid">Paid</option><option value="Partial">Partial</option><option value="Unpaid">Unpaid</option>
        </select>
        <select id="po-rec-flt" class="input-field w-36 text-xs">
          <option value="">All Receiving</option><option value="Pending">Pending</option><option value="Partial">Partial GRN</option><option value="Received">Received</option>
        </select>
        <input id="po-search" class="input-field w-44 sm:w-48 text-xs" placeholder="Search PO, Bill, Supplier..." />
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">PO No (Click for 360° Pipeline)</th><th class="p-3">Date / Due</th>
              <th class="p-3">Supplier</th><th class="p-3">Pipeline &amp; GRN</th>
              <th class="p-3">Payment / Bill (A/P)</th><th class="p-3 text-right">Total</th><th class="p-3 text-right">Actions</th>
            </tr>
          </thead>
          <tbody id="po-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="po-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const openPoInspector = async (poId) => {
    const [allPOs, payments, returns, layers] = await Promise.all([
      DB.getAll('purchases'), DB.getAll('payments'), DB.getAll('returns'), DB.getAll('fifoLayers')
    ]);
    const po = allPOs.find(x => x.id === poId);
    if (!po) return;

    const items = (po.items || []).map(i => ({
      ...i,
      receivedQty: i.receivedQty !== undefined ? Number(i.receivedQty) : Number(i.qty || 0),
      rejectedQty: Number(i.rejectedQty || 0)
    }));
    const recStatus = po.receivingStatus || calcReceivingStatus(items);
    const stageId = StockControl.resolvePurchaseStage(po);
    const hasUnreceived = items.some(i => Number(i.qty || 0) > Number(i.receivedQty || 0));
    const relPays = payments.filter(p => p.refNo === po.poNo);
    const relRets = returns.filter(r => r.refDocId === po.id || r.refDocNo === po.poNo);
    const relLayers = layers.filter(l => l.refNo === po.poNo);
    const receipts = po.receipts || [];
    const recBadge = recStatus === 'Received' ? 'bg-emerald-100 text-emerald-700' : recStatus === 'Partial' ? 'bg-blue-100 text-blue-700' : 'bg-amber-100 text-amber-800';
    const receivedValue = Math.round(items.reduce((s, i) => s + (Number(i.receivedQty || 0) * Number(i.netUnitCost || i.cost || 0)), 0));
    const billVariance = po.vendorBillNo ? Math.round(Number(po.vendorBillAmount || 0) - Number(po.total || 0)) : 0;

    Utils.openModal(`360° Purchase Pipeline — ${po.poNo}`, `
      <div class="space-y-4 text-xs">
        <div class="grid grid-cols-3 md:grid-cols-6 gap-1.5">
          ${buildPurchasePipelineBar(stageId)}
        </div>

        <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
          <div class="p-3 rounded-xl border bg-blue-50 border-blue-200">
            <div class="text-[10px] font-bold uppercase text-slate-500">Goods Receiving (GRN)</div>
            <div class="mt-0.5"><span class="badge ${recBadge} text-xs">${recStatus}</span></div>
            <div class="text-[11px] text-slate-500 mt-0.5">${po.warehouseName} • ${relLayers.length} FIFO batch(es)</div>
          </div>
          <div class="p-3 rounded-xl border ${Number(po.dueAmount) > 0 ? 'bg-rose-50 border-rose-200' : 'bg-emerald-50 border-emerald-200'}">
            <div class="text-[10px] font-bold uppercase text-slate-500">Payment (A/P)</div>
            <div class="text-sm font-extrabold ${Number(po.dueAmount) > 0 ? 'text-rose-700' : 'text-emerald-700'} mt-0.5">${po.paymentStatus || 'Paid'}</div>
            <div class="text-[11px] text-slate-500">Paid: ${Utils.formatMoney(po.paidAmount)} | Due: ${Utils.formatMoney(po.dueAmount)}</div>
          </div>
          <div class="p-3 rounded-xl border ${po.vendorBillNo ? 'bg-purple-50 border-purple-200' : 'bg-slate-50'}">
            <div class="text-[10px] font-bold uppercase text-slate-500">Vendor Bill (3-Way)</div>
            <div class="text-sm font-extrabold ${po.vendorBillNo ? 'text-purple-800' : 'text-slate-500'} mt-0.5 truncate">${po.vendorBillNo || 'Not Billed Yet'}</div>
            <div class="text-[11px] text-slate-500">${po.vendorBillNo ? (billVariance === 0 ? 'Matched ✓' : `Var: ${Utils.formatMoney(billVariance)}`) : `${relRets.length} Debit Note(s)`}</div>
          </div>
          <div class="p-3 rounded-xl border bg-indigo-50 border-indigo-200">
            <div class="text-[10px] font-bold uppercase text-slate-500">PO Grand Total</div>
            <div class="text-base font-extrabold text-indigo-800 mt-0.5">${Utils.formatMoney(po.total)}</div>
            <div class="text-[11px] text-slate-500">Date: ${po.date} • Due: ${po.dueDate || po.date}</div>
          </div>
        </div>

        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr>
                <th class="p-2">Product</th><th class="p-2 text-right">Ordered</th>
                <th class="p-2 text-right">Accepted (GRN)</th><th class="p-2 text-right">Rejected</th>
                <th class="p-2 text-right">Unit Cost</th><th class="p-2 text-right">Net Total</th>
              </tr>
            </thead>
            <tbody class="divide-y">
              ${items.map(i => {
                const rem = Math.max(0, Number(i.qty) - Number(i.receivedQty || 0));
                const net = Math.max(0, (Number(i.qty) * Number(i.cost)) - Number(i.discAmt || 0));
                return `
                  <tr>
                    <td class="p-2 font-semibold">${i.name} ${i.fromBom ? `<span class="badge bg-purple-100 text-purple-700 ml-1">BOM:${i.fromBom}</span>` : ''}</td>
                    <td class="p-2 text-right font-bold">${i.qty}</td>
                    <td class="p-2 text-right font-bold ${rem > 0 ? 'text-amber-600' : 'text-emerald-600'}">${i.receivedQty} ${rem > 0 ? `(${rem} left)` : '✓'}</td>
                    <td class="p-2 text-right ${i.rejectedQty > 0 ? 'text-rose-600 font-bold' : 'text-slate-400'}">${i.rejectedQty || 0}</td>
                    <td class="p-2 text-right">${Utils.formatMoney(i.cost)}</td>
                    <td class="p-2 text-right font-bold">${Utils.formatMoney(net)}</td>
                  </tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div class="space-y-2">
            <div class="card p-3">
              <div class="font-bold text-slate-700 mb-1">Payments Made (${relPays.length})</div>
              ${!relPays.length ? '<p class="text-slate-400">No payments yet.</p>' : relPays.map(p => `<div class="py-1 border-b last:border-0 flex justify-between"><span>${p.date} • ${p.method}</span><strong class="text-rose-600">-${Utils.formatMoney(p.amount)}</strong></div>`).join('')}
            </div>
            <div class="card p-3">
              <div class="font-bold text-slate-700 mb-1">Goods Received Notes / QC (${receipts.length})</div>
              ${!receipts.length ? '<p class="text-slate-400">No GRN batches recorded yet.</p>' : receipts.map((r, rIdx) => {
                const accSum = (r.items || []).reduce((a, x) => a + Number(x.qty || 0), 0);
                const rejSum = (r.items || []).reduce((a, x) => a + Number(x.rejectedQty || 0), 0);
                return `<div class="py-1.5 border-b last:border-0 flex justify-between items-center gap-2">
                  <div>
                    <strong class="font-mono">${r.grnNo}</strong> (${r.date}) • ${r.warehouseName}
                    <div class="text-[10px] text-slate-500">Acc: <strong class="text-emerald-700">+${accSum}</strong>${rejSum > 0 ? ` • Rej: <strong class="text-rose-600">${rejSum}</strong>` : ''} • ${r.qcStatus || 'QC Passed'}</div>
                  </div>
                  <button type="button" data-pr-grn="${rIdx}" class="btn-secondary text-[10px] py-0.5 px-2"><i class="fa-solid fa-print"></i> GRN</button>
                </div>`;
              }).join('')}
            </div>
          </div>
          <div class="space-y-2">
            <div class="p-3 bg-slate-50 rounded-xl border text-right space-y-1">
              <div>Subtotal: <strong>${Utils.formatMoney(po.subtotal || po.total)}</strong></div>
              ${po.voucherDiscAmt > 0 ? `<div class="text-emerald-700">Voucher Discount: -${Utils.formatMoney(po.voucherDiscAmt)}</div>` : ''}
              <div>Tax: ${Utils.formatMoney(po.taxAmount || 0)}</div>
              <div class="text-base font-extrabold text-blue-700 border-t pt-1">GRAND TOTAL: ${Utils.formatMoney(po.total)}</div>
              <div class="text-emerald-700">Paid: ${Utils.formatMoney(po.paidAmount || 0)}</div>
              ${Number(po.dueAmount) > 0 ? `<div class="font-extrabold text-rose-600">Balance Due (A/P): ${Utils.formatMoney(po.dueAmount)}</div>` : ''}
            </div>
            ${po.note ? `<div class="p-3 bg-slate-50 rounded-xl border"><strong>Remarks:</strong><br/>${Utils.nl2br(po.note)}</div>` : ''}
          </div>
        </div>

        <div class="flex flex-wrap justify-end gap-2 pt-3 border-t">
          ${hasUnreceived ? `<button id="insp-po-grn" class="btn-primary text-xs bg-indigo-600 hover:bg-indigo-700"><i class="fa-solid fa-boxes-packing"></i> Receive &amp; QC (GRN)</button>` : ''}
          <button id="insp-po-bill" class="btn-secondary text-xs text-purple-700 border-purple-200 bg-purple-50/70"><i class="fa-solid fa-file-invoice"></i> ${po.vendorBillNo ? 'Update Vendor Bill' : 'Record Vendor Bill (3-Way)'}</button>
          ${Number(po.dueAmount) > 0 ? `<button id="insp-po-pay" class="btn-primary text-xs bg-emerald-600 hover:bg-emerald-700"><i class="fa-solid fa-money-bill-wave"></i> Record Partial Payment</button>` : ''}
          <button id="insp-po-pr" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Print PO</button>
          ${canMod() ? `<button id="insp-po-ed" class="btn-primary text-xs"><i class="fa-solid fa-pen"></i> Edit PO</button>` : ''}
        </div>
      </div>`, 'xl');

    document.querySelectorAll('[data-pr-grn]').forEach(btn => {
      btn.onclick = () => printGRN(po, receipts[Number(btn.dataset.prGrn)], settings);
    });
    document.getElementById('insp-po-pr').onclick = () => printPO(po, settings);
    if (canMod()) document.getElementById('insp-po-ed').onclick = () => { Utils.closeModal(); openPoModal(po); };

    document.getElementById('insp-po-bill').onclick = () => {
      Utils.openModal(`Vendor Bill & 3-Way Match — ${po.poNo}`, `
        <form id="f-po-bill" class="space-y-3 text-xs" novalidate>
          <div class="p-3 bg-purple-50 border border-purple-200 rounded-xl grid grid-cols-3 gap-2 text-center">
            <div><div class="text-[10px] text-slate-500">PO Total</div><div class="font-extrabold text-slate-800">${Utils.formatMoney(po.total)}</div></div>
            <div><div class="text-[10px] text-slate-500">GRN Received Val</div><div class="font-extrabold text-indigo-700">${Utils.formatMoney(receivedValue)}</div></div>
            <div><div class="text-[10px] text-slate-500">GRN Status</div><div class="font-extrabold text-emerald-700">${recStatus}</div></div>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div><label class="font-semibold block mb-1">Supplier Invoice / Bill No. *</label><input id="vb-no" class="input-field font-mono" value="${po.vendorBillNo || ''}" placeholder="SUP-INV-001" required /></div>
            <div><label class="font-semibold block mb-1">Bill Date</label><input id="vb-date" type="date" class="input-field" value="${po.vendorBillDate || Utils.today()}" /></div>
          </div>
          <div><label class="font-semibold block mb-1">Supplier Bill Amount (Base)</label><input id="vb-amt" type="number" step="any" min="0" class="input-field" value="${po.vendorBillAmount ?? po.total}" required /></div>
          <div><label class="font-semibold block mb-1">3-Way Match Note</label><textarea id="vb-note" rows="2" class="input-field" placeholder="Verified against PO & GRN...">${po.vendorBillNote || ''}</textarea></div>
          <div class="flex justify-end gap-2 pt-2 border-t">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary">Confirm Vendor Bill</button>
          </div>
        </form>
      `, 'md');

      document.getElementById('f-po-bill').onsubmit = async (e) => {
        e.preventDefault();
        const billNo = document.getElementById('vb-no').value.trim();
        if (!billNo) return Utils.toast('Enter Supplier Invoice / Bill No.', 'error');
        po.vendorBillNo = billNo;
        po.vendorBillDate = document.getElementById('vb-date').value || Utils.today();
        po.vendorBillAmount = Number(document.getElementById('vb-amt').value || po.total);
        po.vendorBillNote = document.getElementById('vb-note').value.trim();
        po.purchaseStage = StockControl.resolvePurchaseStage(po);
        await DB.save('purchases', po);
        await Audit.log('PO_VENDOR_BILL', 'purchases', `${po.poNo} matched with Bill ${billNo}`);
        Utils.closeModal();
        Utils.toast(`Vendor Bill ${billNo} recorded (${po.purchaseStage})!`);
        renderPurchases(container);
      };
    };

    if (Number(po.dueAmount) > 0) {
      document.getElementById('insp-po-pay').onclick = () => {
        Utils.openModal(`Record Partial Payment (A/P) — ${po.poNo}`, `
          <form id="f-po-ppay" class="space-y-3" novalidate>
            <div class="p-3 bg-rose-50 border border-rose-200 rounded-xl text-xs">
              <strong>${po.supplierName}</strong> • Remaining Payable Due: <strong class="text-rose-700">${Utils.formatMoney(po.dueAmount)}</strong>
            </div>
            <div class="grid grid-cols-2 gap-3">
              <div><label class="text-xs font-semibold">Payment Date</label><input id="pop-date" type="date" class="input-field" value="${Utils.today()}"></div>
              <div><label class="text-xs font-semibold">Amount Paid Now (Base)</label><input id="pop-amt" type="number" min="1" max="${po.dueAmount}" step="any" class="input-field" value="${po.dueAmount}"></div>
            </div>
            <div><label class="text-xs font-semibold">Payment Method</label>
              <select id="pop-meth" class="input-field">${payMethods.filter(m => m.active !== false && m.type !== 'Credit').map(m => `<option>${m.name}</option>`).join('')}</select>
            </div>
            <div><label class="text-xs font-semibold">Payment Remarks (Paragraph)</label><textarea id="pop-note" rows="2" class="input-field"></textarea></div>
            <div class="flex justify-end gap-2 pt-2 border-t">
              <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
              <button type="submit" class="btn-primary">Confirm Payment</button>
            </div>
          </form>`, 'md');

        document.getElementById('f-po-ppay').onsubmit = async (e) => {
          e.preventDefault();
          try {
            const amt = Number(document.getElementById('pop-amt').value) || 0;
            if (amt <= 0) return Utils.toast('Enter valid payment amount', 'error');
            const applied = Math.min(Number(po.dueAmount), amt);
            const method = document.getElementById('pop-meth').value;
            const date = document.getElementById('pop-date').value || Utils.today();

            po.paidAmount = Number(po.paidAmount || 0) + applied;
            po.dueAmount = Math.max(0, Number(po.total) - po.paidAmount);
            po.paymentStatus = po.dueAmount <= 0 ? 'Paid' : 'Partial';
            po.purchaseStage = StockControl.resolvePurchaseStage(po);
            await DB.save('purchases', po);
            await DB.save('payments', { date, refNo: po.poNo, partyName: po.supplierName, direction: 'OUT', method, amount: applied, note: document.getElementById('pop-note').value.trim() });
            await Audit.log('PO_PARTIAL_PAY', 'purchases', `${po.poNo}: Paid ${applied} (${po.paymentStatus})`);
            Utils.closeModal(); Utils.toast(`Paid ${Utils.formatMoney(applied)} to ${po.supplierName}!`);
            renderPurchases(container);
          } catch (err) { Utils.toast(`Payment failed: ${err.message}`, 'error'); }
        };
      };
    }

    if (hasUnreceived) {
      document.getElementById('insp-po-grn').onclick = () => {
        Utils.openModal(`Goods Receiving & QC Inspection (GRN) — ${po.poNo}`, `
          <form id="f-po-grn" class="space-y-3" novalidate>
            <div class="grid grid-cols-1 md:grid-cols-4 gap-3 items-end">
              <div><label class="text-xs font-semibold">Receive Date</label><input id="grn-date" type="date" class="input-field text-xs" value="${Utils.today()}"></div>
              <div><label class="text-xs font-semibold">Receive Into Warehouse</label>
                <select id="grn-wh" class="input-field text-xs">${warehouses.map(w => `<option value="${w.id}" ${w.id === po.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select>
              </div>
              <div><label class="text-xs font-semibold">QC Inspector</label>
                <input id="grn-qc-by" class="input-field text-xs" value="${window.ERP?.currentEmployee?.name || ''}" placeholder="Inspector name" />
              </div>
              <div class="flex justify-end">
                <button type="button" id="grn-scan-btn" class="btn-secondary text-xs w-full justify-center text-blue-700 border-blue-200 bg-blue-50/70">
                  <i class="fa-solid fa-barcode mr-1"></i> Scan to Accept (+1)
                </button>
              </div>
            </div>
            <div class="border rounded-xl overflow-x-auto">
              <table class="w-full text-xs text-left">
                <thead class="bg-slate-50 border-b">
                  <tr><th class="p-2">Product</th><th class="p-2 text-right">Ordered</th><th class="p-2 text-right">Already Recv</th><th class="p-2 text-right">Left</th><th class="p-2 text-center w-24 text-emerald-700">Accept Now</th><th class="p-2 text-center w-24 text-rose-600">Reject/Dmg</th></tr>
                </thead>
                <tbody class="divide-y">
                  ${items.map((it, idx) => {
                    const rem = Math.max(0, Number(it.qty) - Number(it.receivedQty || 0));
                    return `<tr>
                      <td class="p-2 font-semibold">${it.name}</td>
                      <td class="p-2 text-right">${it.qty}</td>
                      <td class="p-2 text-right text-slate-500">${it.receivedQty}</td>
                      <td class="p-2 text-right font-bold text-amber-700">${rem}</td>
                      <td class="p-2"><input type="number" min="0" max="${rem}" step="any" value="${rem}" data-grnq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto border-emerald-300 font-bold text-emerald-700" ${rem === 0 ? 'disabled' : ''}></td>
                      <td class="p-2"><input type="number" min="0" max="${rem}" step="any" value="0" data-grnrej="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto border-rose-200 text-rose-600" ${rem === 0 ? 'disabled' : ''}></td>
                    </tr>`;
                  }).join('')}
                </tbody>
              </table>
            </div>
            <div><label class="text-xs font-semibold">Receiving / QC Remarks (Paragraph)</label><textarea id="grn-note" rows="2" class="input-field text-xs" placeholder="Quality check notes, damaged packaging details..."></textarea></div>
            <div class="flex justify-end gap-2 pt-2 border-t">
              <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
              <button type="submit" class="btn-primary">Confirm QC &amp; Put-away Stock</button>
            </div>
          </form>`, 'xl');

        document.getElementById('grn-scan-btn').onclick = () => {
          launchScanInto((code) => {
            const q = String(code || '').trim().toLowerCase();
            if (!q) return;
            const prod = products.find(p =>
              String(p.barcode || '').trim().toLowerCase() === q ||
              String(p.sku || '').trim().toLowerCase() === q
            );
            const matchIdx = items.findIndex(it =>
              (prod && it.productId === prod.id) ||
              String(it.name || '').toLowerCase() === q
            );
            if (matchIdx < 0) return Utils.toast(`Scanned item not in this PO: ${code}`, 'error');
            const inp = document.querySelector(`[data-grnq="${matchIdx}"]`);
            if (!inp || inp.disabled) return Utils.toast(`${items[matchIdx].name} is already fully received`, 'info');
            const max = Number(inp.max || 0);
            const next = Math.min(max, Number(inp.value || 0) + 1);
            inp.value = next;
            Utils.toast(`${items[matchIdx].name}: Accept Now = ${next} / ${max}`);
          });
        };

        document.getElementById('f-po-grn').onsubmit = async (e) => {
          e.preventDefault();
          try {
            const whId = document.getElementById('grn-wh').value;
            const wh = warehouses.find(w => w.id === whId);
            const date = document.getElementById('grn-date').value || Utils.today();
            const qcBy = document.getElementById('grn-qc-by').value.trim();
            const grnNote = document.getElementById('grn-note').value.trim();
            const discRatio = Number(po.subtotal) > 0 ? Math.max(0, (Number(po.subtotal) - Number(po.voucherDiscAmt || 0)) / Number(po.subtotal)) : 1;

            const batchLines = [];
            let totalRej = 0;
            for (const el of document.querySelectorAll('[data-grnq]')) {
              const idx = Number(el.dataset.grnq);
              const rq = Number(el.value || 0);
              const rejEl = document.querySelector(`[data-grnrej="${idx}"]`);
              const rejQ = Math.max(0, Number(rejEl?.value || 0));
              if (rq <= 0 && rejQ <= 0) continue;
              const orig = items[idx];
              const rem = Math.max(0, Number(orig.qty) - Number(orig.receivedQty || 0));
              if (rq > rem) return Utils.toast(`Cannot accept more than remaining (${rem}) for ${orig.name}`, 'error');
              const effCost = Number(orig.netUnitCost || orig.cost || 0) * discRatio;
              totalRej += rejQ;
              batchLines.push({ idx, productId: orig.productId, name: orig.name, warehouseId: whId, qty: rq, rejectedQty: rejQ, cost: effCost, netUnitCost: effCost });
            }
            if (!batchLines.length) return Utils.toast('Enter accept or reject quantity for at least one item', 'error');

            const grnNo = Utils.genDocNo('GRN');
            const stockLines = batchLines.filter(b => b.qty > 0);
            if (stockLines.length) {
              await adjustWarehouseStock(whId, stockLines, 1);
              for (const bl of stockLines) {
                await FIFO.addLayer({ productId: bl.productId, warehouseId: whId, qty: bl.qty, unitCost: bl.cost, date, refNo: po.poNo, source: `GRN:${grnNo}` });
                const pObj = products.find(x => x.id === bl.productId);
                await WMSEngine.logMovement({
                  type: 'IN', date, warehouseId: whId, warehouseName: wh?.name || whId,
                  product: pObj || { id: bl.productId, name: bl.name }, qty: bl.qty,
                  refType: 'PO', refDocNo: `${po.poNo} (${grnNo})`, note: grnNote || `Received from ${po.supplierName}`
                });
              }
            }
            for (const bl of batchLines) {
              items[bl.idx].receivedQty = Number(items[bl.idx].receivedQty || 0) + bl.qty;
              items[bl.idx].rejectedQty = Number(items[bl.idx].rejectedQty || 0) + bl.rejectedQty;
            }

            po.items = items;
            po.receivingStatus = calcReceivingStatus(items);
            po.receipts = [...(po.receipts || []), {
              grnNo, date, warehouseId: whId, warehouseName: wh?.name || whId,
              qcBy, qcStatus: totalRej > 0 ? 'Partial Reject' : 'QC Passed',
              note: grnNote,
              items: batchLines.map(b => ({ productId: b.productId, name: b.name, warehouseId: b.warehouseId, qty: b.qty, rejectedQty: b.rejectedQty, cost: b.cost }))
            }];
            po.purchaseStage = StockControl.resolvePurchaseStage(po);
            await DB.save('purchases', po);
            await Audit.log('PO_PARTIAL_GRN', 'purchases', `${po.poNo} -> ${grnNo} (${po.receivingStatus})`);
            Utils.closeModal(); Utils.toast(`Received ${grnNo} (${po.receivingStatus}) & synced to WMS!`);
            await window.ERP?.refreshWmsBadges?.();
            renderPurchases(container);
          } catch (err) { Utils.toast(`GRN failed: ${err.message}`, 'error'); }
        };
      };
    }
  };

  /* PO CREATION / EDIT MODAL — DEFAULT PENDING FOR WMS INBOUND */
  const openPoModal = (existing = null, preloadedItems = null, preloadedNote = '') => {
    const defWh = BranchGuard.getDefaultWarehouseId ? BranchGuard.getDefaultWarehouseId(allWarehouses) : (warehouses[0]?.id || '');
    const defaultMode = existing
      ? (existing.receivingStatus === 'Pending' ? 'PENDING' : existing.receivingStatus === 'Partial' ? 'PARTIAL' : 'FULL')
      : 'PENDING';

    const po = existing || {
      date: Utils.today(), supplierId: suppliers[0]?.id || '', warehouseId: defWh,
      taxTierId: taxTiers[0]?.id || '', paymentTermId: payTerms[0]?.id || '',
      paymentMethod: payMethods[0]?.name || 'Cash', paidAmount: 0,
      receivingStatus: 'Pending', voucherDiscVal: 0, voucherDiscType: 'amt', note: preloadedNote,
      items: preloadedItems || (products[0] ? [{ productId: products[0].id, qty: 10, recvNow: 0, cost: products[0].cost || 0, discVal: 0, discType: 'amt' }] : [])
    };
    const lines = JSON.parse(JSON.stringify(po.items || [])).map(l => ({
      ...l,
      recvNow: existing
        ? (l.receivedQty !== undefined ? Number(l.receivedQty) : Number(l.qty || 0))
        : (defaultMode === 'FULL' ? Number(l.qty || 0) : 0)
    }));
    let userEditedPaid = !!existing;

    Utils.openModal(existing ? `Edit Purchase Order: ${po.poNo}` : 'Create Purchase Order (Routes to WMS Inbound)', `
      <form id="f-po" class="space-y-3" novalidate>
        <div class="grid grid-cols-2 md:grid-cols-3 gap-3">
          <div><label class="text-[11px] font-semibold">Order Date</label><input id="po-date" type="date" class="input-field text-xs" value="${po.date}"></div>
          <div><label class="text-[11px] font-semibold">Supplier *</label><select id="po-sup" class="input-field text-xs">${suppliers.map(s => `<option value="${s.id}" ${s.id === po.supplierId ? 'selected' : ''}>${s.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold">Target Warehouse *</label><select id="po-wh" class="input-field text-xs">${warehouses.map(w => `<option value="${w.id}" ${w.id === po.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold">Tax Tier</label><select id="po-tax" class="input-field text-xs">${taxTiers.map(t => `<option value="${t.id}" data-rate="${t.rate}" ${t.id === po.taxTierId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold">Payment Term</label><select id="po-term" class="input-field text-xs">${payTerms.map(t => `<option value="${t.id}" data-days="${t.days}" ${t.id === po.paymentTermId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold">Receiving Mode (GRN)</label>
            <select id="po-rec-mode" class="input-field text-xs font-semibold text-indigo-700">
              <option value="PENDING" ${defaultMode === 'PENDING' ? 'selected' : ''}>Order First → WMS Inbound (Default)</option>
              <option value="PARTIAL" ${defaultMode === 'PARTIAL' ? 'selected' : ''}>Partial Receive Now (Per-Item Qty)</option>
              <option value="FULL" ${defaultMode === 'FULL' ? 'selected' : ''}>Receive All Now</option>
            </select>
          </div>
        </div>

        <div class="flex flex-wrap justify-between items-center gap-2 pt-2 border-t">
          <span class="text-xs font-bold text-slate-700"><i class="fa-solid fa-boxes-stacked mr-1 text-emerald-600"></i> Purchase Line Items</span>
          <div class="flex gap-2">
            <button type="button" id="po-scan-btn" class="btn-secondary text-xs py-1 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan Product</button>
            <button type="button" id="po-add-ln" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Item</button>
          </div>
        </div>

        <div class="border rounded-xl overflow-x-auto max-h-72">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr>
                <th class="p-2">Product</th>
                <th class="p-2 text-center">Order Qty</th>
                <th class="p-2 text-center text-indigo-700">Recv Now</th>
                <th class="p-2 text-right">Unit Cost</th>
                <th class="p-2">Line Discount</th>
                <th class="p-2 text-right">Net Total</th>
                <th class="p-2 w-8"></th>
              </tr>
            </thead>
            <tbody id="po-lines" class="divide-y"></tbody>
          </table>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3 pt-2 border-t items-start">
          <div class="space-y-2.5">
            <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
              <div>
                <label class="text-[11px] font-semibold block mb-1">Voucher Discount (% or Amt)</label>
                <div class="disc-combo">
                  <input id="po-vdv" type="number" min="0" step="any" class="input-field text-xs" value="${po.voucherDiscVal || 0}">
                  <select id="po-vdt" class="input-field text-xs"><option value="amt" ${po.voucherDiscType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${po.voucherDiscType === 'pct' ? 'selected' : ''}>%</option></select>
                </div>
              </div>
              <div>
                <label class="text-[11px] font-semibold block mb-1">Payment Method</label>
                <select id="po-pm" class="input-field text-xs">${payMethods.filter(m => m.active !== false).map(m => `<option value="${m.name}" ${m.name === po.paymentMethod ? 'selected' : ''}>${m.name}</option>`).join('')}</select>
              </div>
            </div>
            <div><label class="text-[11px] font-semibold">Paid Now (Partial, Full or 0 Credit A/P)</label><input id="po-paid" type="number" min="0" step="any" class="input-field text-xs" value="${po.paidAmount || 0}"></div>
            <div><label class="text-[11px] font-semibold">Purchase Remarks / Reference (Paragraph)</label><textarea id="po-note" rows="2" class="input-field text-xs">${po.note || ''}</textarea></div>
          </div>
          <div id="po-totals" class="p-3.5 bg-slate-50 rounded-xl border text-right text-xs space-y-1"></div>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" id="btn-po-submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Purchase Order</button>
        </div>
      </form>
    `, 'xl');

    const syncModeFromLines = () => {
      const st = calcReceivingStatus(lines.map(l => ({ qty: l.qty, receivedQty: l.recvNow })));
      const modeSel = document.getElementById('po-rec-mode');
      if (modeSel) modeSel.value = st === 'Received' ? 'FULL' : st === 'Pending' ? 'PENDING' : 'PARTIAL';
    };

    const updatePoTotalsOnly = () => {
      let subtotal = 0;
      lines.forEach((l, idx) => {
        const prod = products.find(p => p.id === l.productId);
        const qty = Number(l.qty) || 0;
        const recvNow = Math.min(qty, Math.max(0, Number(l.recvNow) || 0));
        l.recvNow = recvNow;
        const cost = Number(l.cost) || 0;
        const gross = qty * cost;
        l.discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
        const net = Math.max(0, gross - l.discAmt);
        l.netUnitCost = qty > 0 ? net / qty : cost;
        subtotal += net;

        const cell = document.getElementById(`po-lt-${idx}`);
        if (cell) cell.textContent = Utils.formatMoney(net);

        const remEl = document.getElementById(`po-rem-${idx}`);
        if (remEl) {
          const left = Math.max(0, qty - recvNow);
          remEl.textContent = recvNow === 0 ? `WMS In (${qty})` : left > 0 ? `Left: ${left}` : 'Full ✓';
          remEl.className = `text-[10px] font-bold text-center mt-0.5 ${left > 0 ? 'text-indigo-700' : 'text-emerald-600'}`;
        }

        const bomPartsBox = document.getElementById(`po-bom-parts-${idx}`);
        if (bomPartsBox && prod?.type === 'bom') {
          bomPartsBox.innerHTML = buildPoBomPartsHtml(prod, qty, products, warehouses);
        }
      });

      const vdv = Number(document.getElementById('po-vdv').value || 0);
      const vdt = document.getElementById('po-vdt').value;
      const voucherDiscAmt = Utils.calcDiscount(subtotal, vdv, vdt);
      const taxable = Math.max(0, subtotal - voucherDiscAmt);
      const taxRate = Number(document.getElementById('po-tax').selectedOptions[0]?.dataset.rate || 0);
      const taxAmount = Math.round(taxable * (taxRate / 100));
      const total = Math.round(taxable + taxAmount);

      if (!userEditedPaid) {
        const isCred = document.getElementById('po-pm').value.toLowerCase().includes('credit');
        document.getElementById('po-paid').value = isCred ? 0 : total;
      }

      document.getElementById('po-totals').innerHTML = `
        <div class="flex justify-between"><span>Line Items Subtotal:</span><strong>${Utils.formatMoney(subtotal)}</strong></div>
        <div class="flex justify-between text-emerald-700"><span>Voucher Discount (${vdt === 'pct' ? vdv + '%' : 'Amt'}):</span><span>-${Utils.formatMoney(voucherDiscAmt)}</span></div>
        <div class="flex justify-between"><span>Tax (${taxRate}%):</span><span>${Utils.formatMoney(taxAmount)}</span></div>
        <div class="flex justify-between text-sm font-extrabold text-blue-700 pt-1.5 border-t"><span>Grand Total:</span><span>${Utils.formatMoney(total)}</span></div>
      `;
      return { subtotal, voucherDiscVal: vdv, voucherDiscType: vdt, voucherDiscAmt, taxAmount, total };
    };

    const renderPoLines = () => {
      const tbody = document.getElementById('po-lines');
      tbody.innerHTML = !lines.length
        ? `<tr><td colspan="7" class="p-4 text-center text-slate-400">Click "+ Add Item" or "Scan Product" to add items.</td></tr>`
        : lines.map((l, idx) => {
            const prod = products.find(p => p.id === l.productId);
            const recvVal = Math.min(Number(l.qty || 0), Math.max(0, Number(l.recvNow ?? 0)));
            l.recvNow = recvVal;
            return `
              <tr class="align-top">
                <td class="p-1.5">
                  <select data-lp="${idx}" class="input-field line-prod-select text-xs py-1">
                    ${products.map(p => `<option value="${p.id}" ${p.id === l.productId ? 'selected' : ''}>${p.type === 'bom' ? '[BOM] ' : ''}${p.name} (${p.sku})</option>`).join('')}
                  </select>
                  ${l.fromBom ? `<span class="inline-block mt-1 text-[10px] text-purple-600 font-semibold"><i class="fa-solid fa-diagram-project mr-0.5"></i>Part of BOM: ${l.fromBom}</span>` : ''}
                  ${buildPoBomPreviewBox(prod, l.qty, idx, products, warehouses)}
                </td>
                <td class="p-1.5"><input type="number" min="1" step="any" data-lq="${idx}" class="input-field line-qty-input text-xs py-1" value="${l.qty}"></td>
                <td class="p-1.5">
                  <input type="number" min="0" max="${l.qty}" step="any" data-lrq="${idx}" class="input-field line-qty-input text-xs py-1 border-indigo-300 font-bold text-indigo-700" value="${recvVal}" title="Receive Now Qty">
                  <div id="po-rem-${idx}" class="text-[10px] text-center mt-0.5"></div>
                </td>
                <td class="p-1.5"><input type="number" min="0" step="any" data-lc="${idx}" class="input-field line-price-input text-xs py-1" value="${l.cost}"></td>
                <td class="p-1.5">
                  <div class="disc-combo">
                    <input type="number" min="0" step="any" data-ldv="${idx}" class="input-field text-xs py-1" value="${l.discVal || 0}">
                    <select data-ldt="${idx}" class="input-field text-xs py-1"><option value="amt" ${l.discType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${l.discType === 'pct' ? 'selected' : ''}>%</option></select>
                  </div>
                </td>
                <td class="p-1.5 text-right font-bold whitespace-nowrap pt-2.5" id="po-lt-${idx}">0</td>
                <td class="p-1.5 text-center pt-2"><button type="button" data-lr="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
              </tr>`;
          }).join('');

      tbody.querySelectorAll('[data-lp]').forEach(el => el.onchange = () => {
        const p = products.find(x => x.id === el.value);
        const curQty = lines[el.dataset.lp].qty;
        lines[el.dataset.lp] = { productId: p.id, qty: curQty, recvNow: Math.min(curQty, lines[el.dataset.lp].recvNow || 0), cost: p.cost || 0, discVal: 0, discType: 'amt', fromBom: '' };
        renderPoLines();
      });
      tbody.querySelectorAll('[data-po-explode]').forEach(btn => btn.onclick = () => {
        const idx = Number(btn.dataset.poExplode);
        const line = lines[idx];
        const bp = products.find(p => p.id === line?.productId);
        if (!bp) return;
        const mode = document.getElementById('po-rec-mode').value;
        const exploded = explodeBomComponents(bp, Math.max(1, Number(line.qty) || 1), products, warehouses).map(item => {
          const partProd = products.find(p => p.id === item.productId);
          return {
            productId: item.productId,
            qty: item.qty,
            recvNow: mode === 'PENDING' ? 0 : item.qty,
            cost: Number(partProd?.cost || 0),
            discVal: 0,
            discType: 'amt',
            fromBom: bp.sku
          };
        });
        lines.splice(idx, 1, ...exploded);
        renderPoLines();
        Utils.toast(`Exploded "${bp.name}" into ${exploded.length} component parts!`, 'info');
      });
      tbody.querySelectorAll('[data-lq]').forEach(el => el.oninput = () => {
        const idx = Number(el.dataset.lq);
        const newQty = Number(el.value) || 0;
        const mode = document.getElementById('po-rec-mode').value;
        lines[idx].qty = newQty;
        const rInp = tbody.querySelector(`[data-lrq="${idx}"]`);
        if (rInp) {
          rInp.max = newQty;
          if (mode === 'FULL' || Number(rInp.value) > newQty) {
            rInp.value = newQty;
            lines[idx].recvNow = newQty;
          }
        }
        updatePoTotalsOnly();
      });
      tbody.querySelectorAll('[data-lrq]').forEach(el => el.oninput = () => {
        const idx = Number(el.dataset.lrq);
        const maxQ = Number(lines[idx].qty || 0);
        lines[idx].recvNow = Math.min(maxQ, Math.max(0, Number(el.value) || 0));
        syncModeFromLines();
        updatePoTotalsOnly();
      });
      tbody.querySelectorAll('[data-lc]').forEach(el => el.oninput = () => { lines[el.dataset.lc].cost = Number(el.value) || 0; updatePoTotalsOnly(); });
      tbody.querySelectorAll('[data-ldv]').forEach(el => el.oninput = () => { lines[el.dataset.ldv].discVal = Number(el.value) || 0; updatePoTotalsOnly(); });
      tbody.querySelectorAll('[data-ldt]').forEach(el => el.onchange = () => { lines[el.dataset.ldt].discType = el.value; updatePoTotalsOnly(); });
      tbody.querySelectorAll('[data-lr]').forEach(el => el.onclick = () => { lines.splice(el.dataset.lr, 1); renderPoLines(); });
      updatePoTotalsOnly();
    };

    renderPoLines();
    document.getElementById('po-rec-mode').onchange = (e) => {
      if (e.target.value === 'FULL') lines.forEach(l => { l.recvNow = Number(l.qty || 0); });
      else if (e.target.value === 'PENDING') lines.forEach(l => { l.recvNow = 0; });
      renderPoLines();
    };
    document.getElementById('po-paid').oninput = () => { userEditedPaid = true; };
    ['po-tax', 'po-pm', 'po-vdt'].forEach(id => document.getElementById(id).onchange = () => {
      if (id === 'po-pm') userEditedPaid = false;
      updatePoTotalsOnly();
    });
    document.getElementById('po-vdv').oninput = updatePoTotalsOnly;

    document.getElementById('po-add-ln').onclick = () => {
      if (!products.length) return Utils.toast('Add products first', 'error');
      const mode = document.getElementById('po-rec-mode').value;
      lines.push({ productId: products[0].id, qty: 1, recvNow: mode === 'PENDING' ? 0 : 1, cost: products[0].cost || 0, discVal: 0, discType: 'amt' });
      renderPoLines();
    };

    document.getElementById('po-scan-btn').onclick = () => {
      launchScanInto((code) => {
        const q = String(code || '').trim().toLowerCase();
        if (!q) return;
        const hit = products.find(p =>
          String(p.barcode || '').trim().toLowerCase() === q ||
          String(p.sku || '').trim().toLowerCase() === q ||
          String(p.name || '').trim().toLowerCase() === q
        );
        if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');

        const mode = document.getElementById('po-rec-mode').value;
        const existingLine = lines.find(l => l.productId === hit.id);
        if (existingLine) {
          existingLine.qty = Number(existingLine.qty || 0) + 1;
          if (mode !== 'PENDING') existingLine.recvNow = Math.min(existingLine.qty, Number(existingLine.recvNow || 0) + 1);
          Utils.toast(`+1 Qty: ${hit.name} (Total: ${existingLine.qty})`);
        } else {
          lines.push({ productId: hit.id, qty: 1, recvNow: mode === 'PENDING' ? 0 : 1, cost: hit.cost || 0, discVal: 0, discType: 'amt' });
          Utils.toast(`Added: ${hit.name}`);
        }
        renderPoLines();
      });
    };

    document.getElementById('f-po').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('btn-po-submit');
      try {
        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Add at least one item with Qty > 0', 'error');

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Saving...`;

        const t = updatePoTotalsOnly();
        const date = document.getElementById('po-date').value || Utils.today();
        const dueDate = Utils.addDays(date, Number(document.getElementById('po-term').selectedOptions[0]?.dataset.days || 0));
        const sup = suppliers.find(s => s.id === document.getElementById('po-sup').value);
        const wh = warehouses.find(w => w.id === document.getElementById('po-wh').value);
        const method = document.getElementById('po-pm').value;
        const paidAmount = Math.min(t.total, Math.max(0, Number(document.getElementById('po-paid').value) || 0));
        const dueAmount = Math.max(0, t.total - paidAmount);
        const paymentStatus = dueAmount <= 0 ? 'Paid' : (paidAmount > 0 ? 'Partial' : 'Unpaid');
        const poNote = document.getElementById('po-note').value.trim();

        if (existing) {
          await reversePoStock(existing);
          await FIFO.removeByRef(existing.poNo);
          await WMSEngine.removeLogsByRef(existing.poNo);
          const oldPays = await DB.getAll('payments');
          for (const py of oldPays.filter(x => x.refNo === existing.poNo)) await DB.remove('payments', py.id);
        }

        const poNo = existing?.poNo || Utils.genDocNo('PO');
        const discRatio = t.subtotal > 0 ? Math.max(0, (t.subtotal - t.voucherDiscAmt) / t.subtotal) : 1;

        const enrichedItems = validLines.map(l => {
          const orderedQty = Number(l.qty);
          const receivedQty = Math.min(orderedQty, Math.max(0, Number(l.recvNow || 0)));
          return {
            ...l,
            qty: orderedQty,
            cost: Number(l.cost || 0),
            receivedQty,
            rejectedQty: Number(l.rejectedQty || 0),
            name: products.find(p => p.id === l.productId)?.name || ''
          };
        });

        const receivingStatus = calcReceivingStatus(enrichedItems);
        const receipts = [];
        const initialReceivedItems = enrichedItems.filter(l => l.receivedQty > 0);
        if (initialReceivedItems.length > 0) {
          const batchForStock = initialReceivedItems.map(l => ({
            productId: l.productId,
            name: l.name,
            warehouseId: wh.id,
            qty: l.receivedQty,
            rejectedQty: 0,
            cost: Number(l.netUnitCost || l.cost) * discRatio,
            netUnitCost: Number(l.netUnitCost || l.cost) * discRatio
          }));
          await adjustWarehouseStock(wh.id, batchForStock, 1);
          const grnNo = Utils.genDocNo('GRN');
          for (const bl of batchForStock) {
            await FIFO.addLayer({
              productId: bl.productId, warehouseId: wh.id, qty: bl.qty,
              unitCost: bl.cost, date, refNo: poNo, source: receivingStatus === 'Received' ? 'PURCHASE' : `GRN:${grnNo}`
            });
            const pObj = products.find(x => x.id === bl.productId);
            await WMSEngine.logMovement({
              type: 'IN', date, warehouseId: wh.id, warehouseName: wh?.name || wh.id,
              product: pObj || { id: bl.productId, name: bl.name }, qty: bl.qty,
              refType: 'PO', refDocNo: `${poNo} (${grnNo})`, note: poNote || `PO received from ${sup?.name || '-'}`
            });
          }
          receipts.push({
            grnNo, date, warehouseId: wh.id, warehouseName: wh?.name || wh.id,
            qcBy: window.ERP?.currentEmployee?.name || 'Admin', qcStatus: 'QC Passed',
            note: receivingStatus === 'Received' ? 'Full initial receipt' : 'Initial partial receipt',
            items: batchForStock.map(b => ({ productId: b.productId, name: b.name, warehouseId: b.warehouseId, qty: b.qty, rejectedQty: 0, cost: b.cost }))
          });
        }

        const draftPo = {
          ...(existing || {}),
          poNo, date, dueDate, supplierId: sup?.id || '', supplierName: sup?.name || '-',
          warehouseId: wh.id, warehouseName: wh?.name || wh.id,
          taxTierId: document.getElementById('po-tax').value,
          paymentTermId: document.getElementById('po-term').value,
          paymentMethod: method, paidAmount, dueAmount, paymentStatus,
          receivingStatus, receipts,
          note: poNote,
          items: enrichedItems, subtotal: t.subtotal, voucherDiscVal: t.voucherDiscVal,
          voucherDiscType: t.voucherDiscType, voucherDiscAmt: t.voucherDiscAmt, taxAmount: t.taxAmount, total: t.total
        };
        draftPo.purchaseStage = StockControl.resolvePurchaseStage(draftPo);
        await DB.save('purchases', draftPo);

        if (paidAmount > 0) {
          await DB.save('payments', { date, refNo: poNo, partyName: sup?.name || '-', direction: 'OUT', method, amount: paidAmount });
        }
        await Audit.log(existing ? 'PO_EDITED' : 'PO_CREATED', 'purchases', `${poNo} (${draftPo.purchaseStage} / ${receivingStatus}) Total: ${t.total}`);
        Utils.closeModal();
        Utils.toast(receivingStatus !== 'Received' ? `PO ${poNo} sent to WMS Inbound!` : `PO ${poNo} saved (${draftPo.purchaseStage})!`);
        await window.ERP?.refreshWmsBadges?.();
        renderPurchases(container);
      } catch (err) {
        btn.disabled = false;
        btn.innerHTML = `<i class="fa-solid fa-floppy-disk"></i> Save Purchase Order`;
        Utils.toast(`Save PO failed: ${err.message}`, 'error');
      }
    };
  };

  const renderPoRow = (po) => {
    const rSt = po.receivingStatus || 'Received';
    const stageId = StockControl.resolvePurchaseStage(po);
    const stBadge = StockControl.getStageBadge(stageId, true);
    const rBadge = rSt === 'Received' ? 'bg-emerald-100 text-emerald-700' : rSt === 'Partial' ? 'bg-blue-100 text-blue-700' : 'bg-amber-100 text-amber-800';
    return `
      <tr class="clickable-row" data-insp-po="${po.id}">
        <td class="p-3 font-mono font-bold">${po.poNo}</td>
        <td class="p-3"><div>${po.date}</div><div class="text-[10px] text-slate-400">Due: ${po.dueDate || po.date}</div></td>
        <td class="p-3"><div class="font-semibold">${po.supplierName}</div><div class="text-[10px] text-slate-400">${po.warehouseName}</div></td>
        <td class="p-3">
          <div class="flex flex-wrap gap-1">
            <span class="badge ${stBadge.cls}">${stageId}</span>
            <span class="badge ${rBadge}">GRN: ${rSt}</span>
          </div>
        </td>
        <td class="p-3">
          <span class="badge ${Number(po.dueAmount) > 0 ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'}">${po.paymentStatus || 'Paid'} ${Number(po.dueAmount) > 0 ? `(Due: ${Utils.formatMoney(po.dueAmount)})` : ''}</span>
          ${po.vendorBillNo ? `<div class="text-[10px] font-mono text-purple-700 mt-0.5">Bill: ${po.vendorBillNo}</div>` : ''}
        </td>
        <td class="p-3 text-right font-bold" data-sort="${po.total}">${Utils.formatMoney(po.total)}</td>
        <td class="p-3 text-right whitespace-nowrap space-x-1">
          <button data-pr-po="${po.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
          ${canMod() ? `<button data-ed-po="${po.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-po="${po.id}" class="text-rose-600 px-1">Delete</button>` : ''}
        </td>
      </tr>`;
  };

  const drawPOs = () => {
    const q = document.getElementById('po-search').value.trim().toLowerCase();
    const pf = document.getElementById('po-pay-flt').value;
    const rf = document.getElementById('po-rec-flt').value;
    const sf = document.getElementById('po-stage-flt').value;
    const list = purchases.filter(po => {
      const stageId = StockControl.resolvePurchaseStage(po);
      return (!sf || stageId === sf) &&
        (!pf || (po.paymentStatus || 'Paid') === pf) &&
        (!rf || (po.receivingStatus || 'Received') === rf) &&
        (!q || `${po.poNo} ${po.vendorBillNo || ''} ${po.supplierName} ${po.warehouseName}`.toLowerCase().includes(q));
    }).slice().reverse();

    const tbody = document.getElementById('po-tbody');
    const pager = document.getElementById('po-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderPoRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No purchase orders recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawPOs(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-po]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openPoInspector(tr.dataset.inspPo); });
    tbody.querySelectorAll('[data-pr-po]').forEach(b => b.onclick = () => printPO(purchases.find(x => x.id === b.dataset.prPo), settings));
    tbody.querySelectorAll('[data-ed-po]').forEach(b => b.onclick = () => openPoModal(purchases.find(x => x.id === b.dataset.edPo)));
    tbody.querySelectorAll('[data-dl-po]').forEach(b => b.onclick = async () => {
      const po = purchases.find(x => x.id === b.dataset.dlPo);
      if (!po || !confirm(`Delete PO ${po.poNo} and reverse FIFO layers, WMS logs & received stock?`)) return;
      await reversePoStock(po);
      await FIFO.removeByRef(po.poNo);
      await WMSEngine.removeLogsByRef(po.poNo);
      const pays = await DB.getAll('payments');
      for (const py of pays.filter(x => x.refNo === po.poNo)) await DB.remove('payments', py.id);
      await DB.remove('purchases', po.id);
      Utils.toast('PO deleted & reversed!');
      await window.ERP?.refreshWmsBadges?.();
      renderPurchases(container);
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('po-search').oninput = Utils.debounce(() => { curPage = 1; drawPOs(); }, 220);
  document.getElementById('po-stage-flt').onchange = () => { curPage = 1; drawPOs(); };
  document.getElementById('po-pay-flt').onchange = () => { curPage = 1; drawPOs(); };
  document.getElementById('po-rec-flt').onchange = () => { curPage = 1; drawPOs(); };
  document.getElementById('po-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawPOs(); };
  document.getElementById('btn-new-po').onclick = () => openPoModal();
  document.getElementById('btn-exp-po').onclick = () => ExcelTool.exportJSON(purchases.map(p => ({
    PO: p.poNo, Date: p.date, DueDate: p.dueDate, Supplier: p.supplierName, Warehouse: p.warehouseName,
    Stage: StockControl.resolvePurchaseStage(p), Receiving: p.receivingStatus || 'Received',
    VendorBillNo: p.vendorBillNo || '', PaymentStatus: p.paymentStatus, Paid: p.paidAmount, Due: p.dueAmount, Total: p.total
  })), `Purchase_Orders_${Utils.today()}.xlsx`, 'Purchases');
  document.getElementById('inp-imp-po').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const prod = products.find(p => p.sku === r.SKU || p.name === r.ProductName);
      const sup = suppliers.find(s => s.name === r.Supplier) || suppliers[0];
      const wh = warehouses.find(w => w.name === r.Warehouse || w.code === r.Warehouse) || warehouses[0];
      const qty = Number(r.Qty) || 0, cost = Number(r.Cost) || prod?.cost || 0;
      if (prod && wh && qty > 0) {
        const total = qty * cost, poNo = Utils.genDocNo('PO'), d = r.Date || Utils.today();
        await adjustWarehouseStock(wh.id, [{ productId: prod.id, qty, cost }], 1);
        await FIFO.addLayer({ productId: prod.id, warehouseId: wh.id, qty, unitCost: cost, date: d, refNo: poNo, source: 'PURCHASE' });
        await WMSEngine.logMovement({ type: 'IN', date: d, warehouseId: wh.id, warehouseName: wh.name, product: prod, qty, refType: 'PO', refDocNo: poNo, note: 'Excel Import' });
        await DB.save('purchases', { poNo, date: d, dueDate: d, supplierId: sup?.id || '', supplierName: sup?.name || '-', warehouseId: wh.id, warehouseName: wh.name, paymentMethod: 'Cash', paidAmount: total, dueAmount: 0, paymentStatus: 'Paid', receivingStatus: 'Received', purchaseStage: 'Completed', receipts: [], items: [{ productId: prod.id, name: prod.name, qty, receivedQty: qty, cost, discVal: 0, discType: 'amt', discAmt: 0 }], subtotal: total, voucherDiscAmt: 0, taxAmount: 0, total });
      }
    }
    renderPurchases(container);
  });

  drawPOs();

  if (window.ERP?.pendingOrderExplosion?.targetRoute === 'purchases') {
    const exp = window.ERP.pendingOrderExplosion;
    window.ERP.pendingOrderExplosion = null;
    openPoModal(null, exp.items, `Parts PO exploded from BOM: ${exp.bomName}`);
  }
}

function printPO(po, settings) {
  if (!po) return;
  Utils.printDocument({
    title: 'PURCHASE ORDER', docNo: po.poNo, date: po.date, dueDate: po.dueDate,
    statusBadge: `${StockControl.resolvePurchaseStage(po).toUpperCase()} • ${(po.paymentStatus || 'PAID').toUpperCase()}`,
    partyTitle: 'Supplier', partyName: po.supplierName,
    partyMeta: `Target Warehouse: ${po.warehouseName} | Payment: ${po.paymentMethod}${po.vendorBillNo ? ` | Vendor Bill: ${po.vendorBillNo}` : ''}${po.note ? '<br/>' + Utils.nl2br(po.note) : ''}`,
    bodyHTML: `<table><thead><tr><th>Item Description</th><th style="text-align:right;">Ordered</th><th style="text-align:right;">Received</th><th style="text-align:right;">Unit Cost</th><th style="text-align:right;">Disc</th><th style="text-align:right;">Net Total</th></tr></thead>
      <tbody>${(po.items || []).map(i => `<tr><td><strong>${i.name}</strong></td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${i.receivedQty ?? i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.cost)}</td><td style="text-align:right;">${Number(i.discAmt) > 0 ? '-' + Utils.formatMoney(i.discAmt) : '-'}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney((i.qty * i.cost) - (i.discAmt || 0))}</td></tr>`).join('')}</tbody></table>`,
    totalsHTML: `<div>Subtotal: ${Utils.formatMoney(po.subtotal || po.total)}</div>${po.voucherDiscAmt > 0 ? `<div>Voucher Discount: -${Utils.formatMoney(po.voucherDiscAmt)}</div>` : ''}<div>Tax: ${Utils.formatMoney(po.taxAmount || 0)}</div><div style="font-size:15px;font-weight:800;margin-top:4px;border-top:2px solid #0f172a;padding-top:4px;">TOTAL: ${Utils.formatMoney(po.total)}</div><div>Paid: ${Utils.formatMoney(po.paidAmount || 0)} | Due: ${Utils.formatMoney(po.dueAmount || 0)}</div>`,
    settings, forceA4: true
  });
}

/* =========================================================
3. PURCHASE RETURNS / DEBIT NOTES (2-WAY WMS SYNC)
   ========================================================= */
export async function renderPurchaseReturns(container) {
  const [allReturns, purchases, products, warehouses, settingsList] = await Promise.all([
    DB.getAll('returns'), DB.getAll('purchases'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const purReturns = allReturns.filter(r => r.type === 'PURCHASE_RETURN');
  let curPage = 1;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex gap-2">
        <button id="btn-new-pret" class="btn-primary"><i class="fa-solid fa-truck-arrow-right"></i> New Purchase Return (Debit Note)</button>
        <button id="btn-exp-pret" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
      </div>
      <input id="pr-search" class="input-field w-52 text-xs" placeholder="Search Debit Note, PO..." />
    </div>
    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Debit Note</th><th class="p-3">Date</th><th class="p-3">Ref PO</th><th class="p-3">Supplier</th><th class="p-3">Settlement</th><th class="p-3 text-right">Return Total</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody id="pr-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="pr-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const reversePurRet = async (ret) => {
    await adjustWarehouseStock(ret.warehouseId, ret.items, 1);
    await FIFO.reverseConsumption(ret.fifoBreakdown || []);
    await WMSEngine.removeLogsByRef(ret.returnNo);
    if (ret.refundMethod === 'Deduct Supplier Payable') {
      const allPOs = await DB.getAll('purchases');
      const po = allPOs.find(x => x.id === ret.refDocId);
      if (po) {
        po.dueAmount = Number(po.dueAmount || 0) + Number(ret.totalAmount || 0);
        po.paymentStatus = po.dueAmount > 0 ? 'Partial' : 'Paid';
        po.purchaseStage = StockControl.resolvePurchaseStage(po);
        await DB.save('purchases', po);
      }
    } else {
      const pays = await DB.getAll('payments');
      for (const py of pays.filter(x => x.refNo === ret.returnNo)) await DB.remove('payments', py.id);
    }
  };

  const openPretModal = (existing = null) => {
    if (!purchases.length) return Utils.toast('No POs available to return', 'error');
    const selectedId = existing?.refDocId || purchases[purchases.length - 1].id;
    Utils.openModal(existing ? `Edit Purchase Return: ${existing.returnNo}` : 'Create Purchase Return (Debit Note)', `
      <form id="f-pret" class="space-y-3" novalidate>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div><label class="text-xs font-semibold">Return Date</label><input id="pr-date" type="date" class="input-field text-xs" value="${existing?.date || Utils.today()}"></div>
          <div><label class="text-xs font-semibold">Reference PO</label><select id="pr-doc" class="input-field text-xs" ${existing ? 'disabled' : ''}>${purchases.slice().reverse().map(d => `<option value="${d.id}" ${d.id === selectedId ? 'selected' : ''}>${d.poNo} — ${d.supplierName}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">Deduct From Warehouse</label><select id="pr-wh" class="input-field text-xs">${warehouses.map(w => `<option value="${w.id}" ${w.id === existing?.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>
        <div class="border rounded-xl overflow-x-auto max-h-56">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Item</th><th class="p-2 text-right">Received Qty</th><th class="p-2 text-right">Unit Cost</th><th class="p-2 text-center">Return Qty</th><th class="p-2 text-right">Debit</th></tr></thead>
            <tbody id="pr-items" class="divide-y"></tbody>
          </table>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Settlement</label>
            <select id="pr-meth" class="input-field text-xs">
              <option value="Deduct Supplier Payable" ${existing?.refundMethod === 'Deduct Supplier Payable' ? 'selected' : ''}>Deduct from Supplier Payable (A/P)</option>
              <option value="Cash Refund" ${existing?.refundMethod === 'Cash Refund' ? 'selected' : ''}>Cash Refund from Supplier</option>
              <option value="Bank Refund" ${existing?.refundMethod === 'Bank Refund' ? 'selected' : ''}>Bank / Wallet Refund</option>
            </select>
          </div>
          <div><label class="text-xs font-semibold">Return Reason / Notes (Paragraph) *</label><textarea id="pr-reason" rows="2" class="input-field text-xs">${existing?.reason || ''}</textarea></div>
        </div>
        <div class="flex justify-between items-center pt-2 border-t">
          <div class="font-bold text-sm">Debit Note Total: <span id="pr-tot" class="text-rose-600">0</span></div>
          <div class="flex gap-2"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary">Save Debit Note</button></div>
        </div>
      </form>`, 'xl');

    const draw = () => {
      const po = purchases.find(d => d.id === document.getElementById('pr-doc').value);
      if (!existing && po?.warehouseId) document.getElementById('pr-wh').value = po.warehouseId;
      const tbody = document.getElementById('pr-items');
      tbody.innerHTML = (po?.items || []).map((it, idx) => {
        const maxQty = it.receivedQty !== undefined ? Number(it.receivedQty) : Number(it.qty || 0);
        const rate = Number(it.netUnitCost || it.cost || 0);
        const prev = existing?.items?.find(x => x.productId === it.productId)?.qty || 0;
        return `<tr><td class="p-2 font-semibold">${it.name}</td><td class="p-2 text-right">${maxQty}</td><td class="p-2 text-right">${Utils.formatMoney(rate)}</td><td class="p-2"><input type="number" min="0" max="${maxQty}" value="${prev}" data-pri="${idx}" data-prr="${rate}" class="input-field line-qty-input text-xs py-1 mx-auto"></td><td class="p-2 text-right font-bold" id="pr-lt-${idx}">${Utils.formatMoney(prev * rate)}</td></tr>`;
      }).join('');
      const calc = () => {
        let sum = 0;
        tbody.querySelectorAll('[data-pri]').forEach(el => {
          const v = (Number(el.value) || 0) * Number(el.dataset.prr);
          sum += v;
          const c = document.getElementById(`pr-lt-${el.dataset.pri}`);
          if (c) c.textContent = Utils.formatMoney(v);
        });
        document.getElementById('pr-tot').textContent = Utils.formatMoney(sum);
      };
      tbody.querySelectorAll('[data-pri]').forEach(el => el.oninput = calc);
      calc();
    };
    document.getElementById('pr-doc').onchange = draw;
    draw();

    document.getElementById('f-pret').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const po = purchases.find(d => d.id === document.getElementById('pr-doc').value);
        const whId = document.getElementById('pr-wh').value;
        const wh = warehouses.find(w => w.id === whId);
        const date = document.getElementById('pr-date').value || Utils.today();
        const method = document.getElementById('pr-meth').value;
        const reason = document.getElementById('pr-reason').value.trim();
        if (!reason) return Utils.toast('Please enter a return reason', 'error');

        const retItems = [];
        let totalAmount = 0;
        document.querySelectorAll('[data-pri]').forEach(el => {
          const qty = Number(el.value || 0);
          if (qty > 0) {
            const orig = po.items[el.dataset.pri];
            const rate = Number(el.dataset.prr);
            retItems.push({ productId: orig.productId, name: orig.name, qty, unitRate: rate, cost: rate });
            totalAmount += qty * rate;
          }
        });
        if (!retItems.length) return Utils.toast('Enter return qty for at least one item', 'error');

        if (existing) await reversePurRet(existing);
        const fifoBreakdown = [];
        const returnNo = existing?.returnNo || Utils.genDocNo('DN');
        for (const ri of retItems) {
          const fRes = await FIFO.consume({ productId: ri.productId, warehouseId: whId, qty: ri.qty, fallbackCost: ri.cost });
          fifoBreakdown.push(...fRes.breakdown);
          const pObj = products.find(p => p.id === ri.productId);
          await WMSEngine.logMovement({
            type: 'OUT', date, warehouseId: whId, warehouseName: wh?.name || whId,
            product: pObj || { id: ri.productId, name: ri.name }, qty: ri.qty,
            refType: 'RETURN', refDocNo: `${returnNo} (${po.poNo})`, note: reason
          });
        }
        await adjustWarehouseStock(whId, retItems, -1);

        if (method === 'Deduct Supplier Payable') {
          po.dueAmount = Math.max(0, Number(po.dueAmount || 0) - totalAmount);
          po.paymentStatus = po.dueAmount <= 0 ? 'Paid' : 'Partial';
          po.purchaseStage = StockControl.resolvePurchaseStage(po);
          await DB.save('purchases', po);
        } else {
          await DB.save('payments', { date, refNo: returnNo, partyName: `${po.supplierName} (Return)`, direction: 'IN', method, amount: totalAmount });
        }
        await DB.save('returns', { ...(existing || {}), returnNo, date, type: 'PURCHASE_RETURN', refDocId: po.id, refDocNo: po.poNo, partyName: po.supplierName, warehouseId: whId, refundMethod: method, reason, items: retItems, fifoBreakdown, totalAmount });
        Utils.closeModal(); Utils.toast(`Debit Note ${returnNo} saved & synced to WMS!`);
        await window.ERP?.refreshWmsBadges?.();
        renderPurchaseReturns(container);
      } catch (err) { Utils.toast(`Save failed: ${err.message}`, 'error'); }
    };
  };

  const renderPrRow = (r) => `
    <tr class="clickable-row" data-insp-pr="${r.id}">
      <td class="p-3 font-mono font-bold">${r.returnNo}</td>
      <td class="p-3">${r.date}</td>
      <td class="p-3 font-mono">${r.refDocNo}</td>
      <td class="p-3 font-semibold">${r.partyName}</td>
      <td class="p-3"><span class="badge bg-amber-50 text-amber-800">${r.refundMethod}</span></td>
      <td class="p-3 text-right font-bold text-rose-600" data-sort="${r.totalAmount}">${Utils.formatMoney(r.totalAmount)}</td>
      <td class="p-3 text-right whitespace-nowrap space-x-1">
        <button data-pr-pret="${r.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
        ${canMod() ? `<button data-ed-pret="${r.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-pret="${r.id}" class="text-rose-600 px-1">Delete</button>` : ''}
      </td>
    </tr>`;

  const drawList = () => {
    const q = document.getElementById('pr-search').value.trim().toLowerCase();
    const list = purReturns.filter(r => !q || `${r.returnNo} ${r.refDocNo} ${r.partyName}`.toLowerCase().includes(q)).slice().reverse();
    const tbody = document.getElementById('pr-tbody');
    const pager = document.getElementById('pr-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize: 50,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderPrRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No purchase returns recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawList(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-pr]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      const r = purReturns.find(x => x.id === tr.dataset.inspPr);
      Utils.openModal(`Debit Note Status — ${r.returnNo}`, `
        <div class="space-y-3 text-xs">
          <div class="p-3 bg-amber-50 border border-amber-200 rounded-xl flex justify-between">
            <div><strong>Stock Deducted &amp; FIFO Updated</strong><div class="text-slate-600">Ref PO: ${r.refDocNo} • Supplier: ${r.partyName}</div></div>
            <div class="text-right font-extrabold text-rose-600 text-base">${Utils.formatMoney(r.totalAmount)}</div>
          </div>
          <table class="w-full text-xs border rounded-xl overflow-hidden"><thead class="bg-slate-50 border-b"><tr><th class="p-2">Item</th><th class="p-2 text-right">Qty</th><th class="p-2 text-right">Rate</th><th class="p-2 text-right">Total</th></tr></thead><tbody class="divide-y">${(r.items || []).map(i => `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right">${i.qty}</td><td class="p-2 text-right">${Utils.formatMoney(i.unitRate)}</td><td class="p-2 text-right font-bold">${Utils.formatMoney(i.qty * i.unitRate)}</td></tr>`).join('')}</tbody></table>
          <div class="p-3 bg-slate-50 rounded-xl border"><strong>Reason:</strong><br/>${Utils.nl2br(r.reason)}</div>
        </div>`, 'lg');
    });
    tbody.querySelectorAll('[data-ed-pret]').forEach(b => b.onclick = () => openPretModal(purReturns.find(x => x.id === b.dataset.edPret)));
    tbody.querySelectorAll('[data-dl-pret]').forEach(b => b.onclick = async () => {
      const r = purReturns.find(x => x.id === b.dataset.dlPret);
      if (!r || !confirm(`Delete Debit Note ${r.returnNo} and restore stock?`)) return;
      await reversePurRet(r); await DB.remove('returns', r.id);
      await window.ERP?.refreshWmsBadges?.();
      renderPurchaseReturns(container);
    });
    tbody.querySelectorAll('[data-pr-pret]').forEach(b => b.onclick = () => {
      const r = purReturns.find(x => x.id === b.dataset.prPret);
      Utils.printDocument({
        title: 'DEBIT NOTE (PURCHASE RETURN)', docNo: r.returnNo, date: r.date, statusBadge: 'PROCESSED',
        partyTitle: 'Supplier', partyName: r.partyName, partyMeta: `Ref PO: ${r.refDocNo}<br/>Reason: ${Utils.nl2br(r.reason)}`,
        bodyHTML: `<table><thead><tr><th>Item</th><th style="text-align:right;">Qty</th><th style="text-align:right;">Unit Cost</th><th style="text-align:right;">Total</th></tr></thead><tbody>${(r.items || []).map(i => `<tr><td>${i.name}</td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.unitRate)}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney(i.qty * i.unitRate)}</td></tr>`).join('')}</tbody></table>`,
        totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL DEBIT: ${Utils.formatMoney(r.totalAmount)}</div><div>Settlement: ${r.refundMethod}</div>`,
        settings, forceA4: true
      });
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('pr-search').oninput = Utils.debounce(() => { curPage = 1; drawList(); }, 220);
  document.getElementById('btn-new-pret').onclick = () => openPretModal();
  document.getElementById('btn-exp-pret').onclick = () => ExcelTool.exportJSON(purReturns, `Purchase_Returns_${Utils.today()}.xlsx`, 'PurchaseReturns');
  drawList();
}
// === END OF purchases.js ===
