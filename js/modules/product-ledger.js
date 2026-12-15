import { DB } from '../core/db.js';
import { BranchGuard } from '../core/branch-guard.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { i18n } from '../core/i18n.js';

const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;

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

function getTransferItems(t) {
  if (Array.isArray(t.items) && t.items.length) return t.items;
  if (t.productId) return [{ productId: t.productId, productName: t.productName || '', qty: Number(t.qty || 0) }];
  return [];
}

function getAdjustmentItems(a) {
  if (Array.isArray(a.items) && a.items.length) return a.items;
  if (a.productId) return [{ productId: a.productId, productName: a.productName || '', warehouseId: a.warehouseId, warehouseName: a.warehouseName || '', delta: Number(a.delta || 0) }];
  return [];
}

function buildProductMovements({ productId, allowedWhIds, whNameMap, purchases, sales, returns, transfers, adjustments, wmsLogs, productions, fifoLayers }) {
  const rows = [];
  const allowWh = (whId) => !allowedWhIds || allowedWhIds.has(String(whId || ''));
  const whLabel = (whId, fallback = '') => whNameMap[String(whId || '')] || fallback || whId || '-';

  (fifoLayers || []).forEach(l => {
    if (l.productId !== productId) return;
    if (l.source !== 'OPENING' && l.source !== 'IMPORT') return;
    if (!allowWh(l.warehouseId)) return;
    const qty = Number(l.origQty ?? l.remQty ?? 0);
    if (qty <= 0) return;
    rows.push({
      date: l.date || '2000-01-01',
      sortRank: 1,
      source: l.source === 'OPENING' ? 'Opening Stock' : 'Stock Import',
      badgeCls: 'bg-slate-100 text-slate-700',
      refNo: l.refNo || l.source,
      warehouseId: String(l.warehouseId || ''),
      warehouseName: whLabel(l.warehouseId),
      party: 'System Opening',
      note: 'Initial balance',
      inQty: qty,
      outQty: 0,
      unitCost: Number(l.unitCost || 0)
    });
  });

  (purchases || []).forEach(po => {
    if (Array.isArray(po.receipts) && po.receipts.length > 0) {
      po.receipts.forEach(r => {
        const rWh = r.warehouseId || po.warehouseId;
        if (!allowWh(rWh)) return;
        (r.items || []).forEach(it => {
          if (it.productId !== productId) return;
          const qty = Number(it.qty || 0);
          if (qty <= 0) return;
          rows.push({
            date: r.date || po.date || Utils.today(),
            sortRank: 2,
            source: 'Purchase (GRN)',
            badgeCls: 'bg-emerald-100 text-emerald-700',
            refNo: `${po.poNo} (${r.grnNo || 'GRN'})`,
            warehouseId: String(rWh || ''),
            warehouseName: whLabel(rWh, r.warehouseName || po.warehouseName),
            party: po.supplierName || '-',
            note: r.note || po.note || '',
            inQty: qty,
            outQty: 0,
            unitCost: Number(it.cost || it.netUnitCost || 0)
          });
        });
      });
    } else {
      if (!allowWh(po.warehouseId)) return;
      (po.items || []).forEach(it => {
        if (it.productId !== productId) return;
        const qty = it.receivedQty !== undefined ? Number(it.receivedQty) : Number(it.qty || 0);
        if (qty <= 0) return;
        rows.push({
          date: po.date || Utils.today(),
          sortRank: 2,
          source: 'Purchase PO',
          badgeCls: 'bg-emerald-100 text-emerald-700',
          refNo: po.poNo || po.id,
          warehouseId: String(po.warehouseId || ''),
          warehouseName: whLabel(po.warehouseId, po.warehouseName),
          party: po.supplierName || '-',
          note: po.note || '',
          inQty: qty,
          outQty: 0,
          unitCost: Number(it.netUnitCost || it.cost || 0)
        });
      });
    }
  });

  (sales || []).forEach(s => {
    (s.items || []).forEach(it => {
      if (it.productId !== productId) return;
      const whId = it.warehouseId || s.warehouseId;
      if (!allowWh(whId)) return;
      const qty = it.deliveredQty !== undefined ? Number(it.deliveredQty) : Number(it.qty || 0);
      if (qty <= 0) return;
      rows.push({
        date: s.date || Utils.today(),
        sortRank: 4,
        source: 'Sales Order',
        badgeCls: 'bg-blue-100 text-blue-700',
        refNo: s.invoiceNo || s.id,
        warehouseId: String(whId || ''),
        warehouseName: whLabel(whId, it.warehouseName),
        party: s.customerName || 'Walk-in',
        note: s.note || '',
        inQty: 0,
        outQty: qty,
        unitCost: Number(it.cost || 0)
      });
    });
  });

  (returns || []).forEach(ret => {
    if (!allowWh(ret.warehouseId)) return;
    const isSaleRet = ret.type === 'SALE_RETURN';
    (ret.items || []).forEach(it => {
      if (it.productId !== productId) return;
      const qty = Number(it.qty || 0);
      if (qty <= 0) return;
      rows.push({
        date: ret.date || Utils.today(),
        sortRank: isSaleRet ? 3 : 5,
        source: isSaleRet ? 'Sales Return' : 'Purchase Return',
        badgeCls: isSaleRet ? 'bg-teal-100 text-teal-700' : 'bg-amber-100 text-amber-800',
        refNo: `${ret.returnNo || ret.id} (${ret.refDocNo || ''})`,
        warehouseId: String(ret.warehouseId || ''),
        warehouseName: whLabel(ret.warehouseId),
        party: ret.partyName || '-',
        note: ret.reason || '',
        inQty: isSaleRet ? qty : 0,
        outQty: isSaleRet ? 0 : qty,
        unitCost: Number(it.cost || it.unitRate || 0)
      });
    });
  });

  (transfers || []).forEach(tr => {
    getTransferItems(tr).forEach(it => {
      if (it.productId !== productId) return;
      const qty = Number(it.qty || 0);
      if (qty <= 0) return;
      if (allowWh(tr.fromId)) {
        rows.push({
          date: tr.date || Utils.today(),
          sortRank: 4,
          source: 'Transfer Out',
          badgeCls: 'bg-indigo-100 text-indigo-700',
          refNo: tr.transferNo || tr.id,
          warehouseId: String(tr.fromId || ''),
          warehouseName: whLabel(tr.fromId, tr.fromName),
          party: `To: ${whLabel(tr.toId, tr.toName)}`,
          note: tr.note || '',
          inQty: 0,
          outQty: qty,
          unitCost: qty > 0 && it.fifoCost ? Math.round(Number(it.fifoCost) / qty) : 0
        });
      }
      if (allowWh(tr.toId)) {
        rows.push({
          date: tr.date || Utils.today(),
          sortRank: 3,
          source: 'Transfer In',
          badgeCls: 'bg-indigo-100 text-indigo-700',
          refNo: tr.transferNo || tr.id,
          warehouseId: String(tr.toId || ''),
          warehouseName: whLabel(tr.toId, tr.toName),
          party: `From: ${whLabel(tr.fromId, tr.fromName)}`,
          note: tr.note || '',
          inQty: qty,
          outQty: 0,
          unitCost: qty > 0 && it.fifoCost ? Math.round(Number(it.fifoCost) / qty) : 0
        });
      }
    });
  });

  (adjustments || []).forEach(adj => {
    getAdjustmentItems(adj).forEach(it => {
      if (it.productId !== productId) return;
      const whId = it.warehouseId || adj.warehouseId;
      if (!allowWh(whId)) return;
      const delta = Number(it.delta || 0);
      if (delta === 0) return;
      rows.push({
        date: adj.date || Utils.today(),
        sortRank: delta > 0 ? 3 : 5,
        source: delta > 0 ? 'Adjustment (+)' : 'Adjustment (-)',
        badgeCls: delta > 0 ? 'bg-emerald-50 text-emerald-700' : 'bg-rose-100 text-rose-700',
        refNo: adj.adjNo || adj.id,
        warehouseId: String(whId || ''),
        warehouseName: whLabel(whId, it.warehouseName || adj.warehouseName),
        party: 'Stock Adjustment',
        note: adj.reason || '',
        inQty: delta > 0 ? delta : 0,
        outQty: delta < 0 ? Math.abs(delta) : 0,
        unitCost: 0
      });
    });
  });

  (wmsLogs || []).forEach(l => {
    if (l.productId !== productId) return;
    if (l.refType !== 'DIRECT' || (l.type !== 'IN' && l.type !== 'OUT')) return;
    if (!allowWh(l.warehouseId)) return;
    const qty = Number(l.qty || 0);
    if (qty <= 0) return;
    const isIn = l.type === 'IN';
    rows.push({
      date: l.date || Utils.today(),
      sortRank: isIn ? 3 : 5,
      source: isIn ? 'WMS Direct In' : 'WMS Direct Out',
      badgeCls: isIn ? 'bg-purple-100 text-purple-700' : 'bg-rose-100 text-rose-700',
      refNo: l.refDocNo || l.logNo,
      warehouseId: String(l.warehouseId || ''),
      warehouseName: whLabel(l.warehouseId, l.warehouseName),
      party: l.operatorName || 'WMS',
      note: `${l.fromBinCode || l.toBinCode ? `[Bin: ${l.fromBinCode || l.toBinCode}] ` : ''}${l.note || ''}`,
      inQty: isIn ? qty : 0,
      outQty: isIn ? 0 : qty,
      unitCost: 0
    });
  });

  (productions || []).forEach(pr => {
    if (pr.productId === productId && allowWh(pr.warehouseId) && Number(pr.qty || 0) > 0) {
      rows.push({
        date: pr.date || Utils.today(),
        sortRank: 3,
        source: 'BOM Produced',
        badgeCls: 'bg-purple-100 text-purple-700',
        refNo: pr.prodNo || pr.id,
        warehouseId: String(pr.warehouseId || ''),
        warehouseName: whLabel(pr.warehouseId, pr.warehouseName),
        party: 'Manufacturing',
        note: pr.note || '',
        inQty: Number(pr.qty),
        outQty: 0,
        unitCost: Number(pr.unitCost || 0)
      });
    }
    (pr.components || pr.rawItems || []).forEach(c => {
      if (c.productId !== productId) return;
      const whId = c.warehouseId || pr.warehouseId;
      if (!allowWh(whId)) return;
      const qty = Number(c.qty || 0);
      if (qty <= 0) return;
      rows.push({
        date: pr.date || Utils.today(),
        sortRank: 4,
        source: 'BOM Consumed',
        badgeCls: 'bg-amber-100 text-amber-800',
        refNo: pr.prodNo || pr.id,
        warehouseId: String(whId || ''),
        warehouseName: whLabel(whId),
        party: `For: ${pr.productName || 'BOM'}`,
        note: pr.note || '',
        inQty: 0,
        outQty: qty,
        unitCost: Number(c.cost || 0)
      });
    });
  });

  rows.sort((a, b) =>
    String(a.date).localeCompare(String(b.date)) ||
    (a.sortRank - b.sortRank) ||
    String(a.refNo).localeCompare(String(b.refNo))
  );

  return rows;
}

export async function renderProductLedger(container) {
  const [products, allWarehouses, purchases, sales, returns, transfers, adjustments, wmsLogs, productions, fifoLayers, settingsList] = await Promise.all([
    DB.getAll('products'),
    DB.getAll('warehouses'),
    DB.getAll('purchases').catch(() => []),
    DB.getAll('sales').catch(() => []),
    DB.getAll('returns').catch(() => []),
    DB.getAll('transfers').catch(() => []),
    DB.getAll('adjustments').catch(() => []),
    DB.getAll('wmsLogs').catch(() => []),
    DB.getAll('productions').catch(() => []),
    DB.getAll('fifoLayers').catch(() => []),
    DB.getAll('settings').catch(() => [])
  ]);

  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const settings = settingsList[0] || {};
  const allowedWhIds = new Set(warehouses.map(w => String(w.id)));
  const whNameMap = {};
  allWarehouses.forEach(w => { whNameMap[String(w.id)] = w.name; });

  if (!products.length) {
    container.innerHTML = `<div class="card p-8 text-center text-slate-500 text-sm">No products found yet. Please add products first.</div>`;
    return;
  }

  let selectedProdId = ''; // Starts BLANK until user searches/selects or scans
  let selectedWhId = '';
  let fromDate = '';
  let toDate = Utils.today();
  let dirFilter = '';
  let searchQ = '';
  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <!-- Clean 2-Row Filter & Action Card -->
    <div class="card p-3.5 mb-4 space-y-2.5">
      <!-- Row 1: Blank Keyword Product Search + Scan + Location + Dates -->
      <div class="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-end">
        <div class="md:col-span-5">
          <label class="text-[11px] font-bold text-slate-600 block mb-1">
            <i class="fa-solid fa-box text-blue-600 mr-1"></i>Product (Type SKU, Name, Barcode...)
          </label>
          <div class="flex gap-1.5">
            <div id="pl-prod-picker" class="flex-1"></div>
            <button type="button" id="pl-scan" class="btn-secondary px-2.5 text-xs text-blue-700 border-blue-200 bg-blue-50/70 shrink-0" title="Scan Product Barcode">
              <i class="fa-solid fa-qrcode"></i>
            </button>
          </div>
        </div>
        <div class="md:col-span-3">
          <label class="text-[11px] font-semibold text-slate-600 block mb-1">Warehouse / Location</label>
          <select id="pl-wh" class="input-field text-xs">
            <option value="">All My Locations</option>
            ${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}
          </select>
        </div>
        <div class="md:col-span-2">
          <label class="text-[11px] font-semibold text-slate-600 block mb-1">From Date</label>
          <input id="pl-from" type="date" class="input-field text-xs" value="${fromDate}" />
        </div>
        <div class="md:col-span-2">
          <label class="text-[11px] font-semibold text-slate-600 block mb-1">To Date</label>
          <input id="pl-to" type="date" class="input-field text-xs" value="${toDate}" />
        </div>
      </div>

      <!-- Row 2: Keyword Filter + Direction + Page Size + Print / Export -->
      <div class="flex flex-wrap items-center justify-between gap-2 pt-2.5 border-t border-slate-100">
        <div class="flex flex-wrap items-center gap-2 flex-1 min-w-[240px]">
          <div class="relative flex-1 max-w-xs">
            <i class="fa-solid fa-magnifying-glass absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400 text-[11px]"></i>
            <input id="pl-q" class="input-field pl-7 text-xs w-full" placeholder="Filter by Ref, Source, Party, Note..." />
          </div>
          <select id="pl-dir" class="input-field w-28 text-xs">
            <option value="">All In/Out</option>
            <option value="IN">IN (+)</option>
            <option value="OUT">OUT (-)</option>
          </select>
          <select id="pl-pgsize" class="input-field w-24 text-xs" title="Rows per page">
            <option value="25">25 / pg</option>
            <option value="50" selected>50 / pg</option>
            <option value="100">100 / pg</option>
            <option value="99999">All</option>
          </select>
        </div>

        <div class="flex items-center gap-1.5 shrink-0">
          <button type="button" id="pl-print" class="btn-primary text-xs bg-slate-800 hover:bg-slate-900">
            <i class="fa-solid fa-print"></i> Print Stock Card
          </button>
          <button type="button" id="pl-exp" class="btn-secondary text-xs">
            <i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel') || 'Export'}
          </button>
        </div>
      </div>
    </div>

    <!-- KPI Summary Strip -->
    <div id="pl-kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <!-- Ledger Table (Sortable Headers) -->
    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table id="pl-table" class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600 select-none">
            <tr>
              <th class="p-3">Date <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              <th class="p-3">Source / Type <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              <th class="p-3">Ref Doc No <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              <th class="p-3">Location <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              <th class="p-3">Party / Remarks <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              <th class="p-3 text-right text-emerald-700">IN (+) <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              <th class="p-3 text-right text-rose-600">OUT (-) <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              <th class="p-3 text-right text-blue-700">Balance <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>
              ${canCost() ? `<th class="p-3 text-right">Unit Cost <i class="fa-solid fa-sort text-[10px] text-slate-300 ml-0.5"></i></th>` : ''}
            </tr>
          </thead>
          <tbody id="pl-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="pl-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  let lastComputed = { prod: null, openingBal: 0, totalIn: 0, totalOut: 0, closingBal: 0, displayRows: [] };

  const draw = () => {
    const colSpan = canCost() ? 9 : 8;
    const prod = selectedProdId ? products.find(p => p.id === selectedProdId) : null;

    if (!prod) {
      lastComputed = { prod: null, openingBal: 0, totalIn: 0, totalOut: 0, closingBal: 0, displayRows: [] };
      document.getElementById('pl-kpis').innerHTML = '';
      document.getElementById('pl-tbody').innerHTML = `
        <tr>
          <td colspan="${colSpan}" class="p-10 text-center text-slate-400">
            <i class="fa-solid fa-magnifying-glass text-2xl text-slate-300 mb-2"></i>
            <div class="text-sm font-semibold text-slate-600">Search or Scan a Product to view its Stock Card</div>
            <div class="text-xs mt-0.5">အပေါ်ရှိ Product အကွက်တွင် SKU၊ အမည် သို့မဟုတ် Barcode ရိုက်ရှာပြီး ရွေးချယ်ပါ။</div>
          </td>
        </tr>`;
      document.getElementById('pl-pager').innerHTML = '';
      return;
    }

    const allMovs = buildProductMovements({
      productId: prod.id,
      allowedWhIds,
      whNameMap,
      purchases, sales, returns, transfers, adjustments, wmsLogs, productions, fifoLayers
    });

    const whScoped = selectedWhId
      ? allMovs.filter(r => r.warehouseId === String(selectedWhId))
      : allMovs;

    let running = 0;
    let openingBal = 0;
    let totalIn = 0;
    let totalOut = 0;
    const inPeriodRows = [];

    for (const r of whScoped) {
      const delta = Number(r.inQty || 0) - Number(r.outQty || 0);
      if (fromDate && r.date < fromDate) {
        running += delta;
        openingBal = running;
        continue;
      }
      if (toDate && r.date > toDate) {
        continue;
      }
      running += delta;
      totalIn += Number(r.inQty || 0);
      totalOut += Number(r.outQty || 0);
      inPeriodRows.push({ ...r, balance: running });
    }

    const closingBal = openingBal + totalIn - totalOut;
    const systemOnHand = selectedWhId
      ? Number(prod.stock?.[selectedWhId] || 0)
      : warehouses.reduce((s, w) => s + Number(prod.stock?.[w.id] || 0), 0);
    const allTimeEndBal = whScoped.reduce((a, r) => a + Number(r.inQty || 0) - Number(r.outQty || 0), 0);
    const variance = systemOnHand - allTimeEndBal;

    const q = searchQ.trim().toLowerCase();
    const displayRows = inPeriodRows.filter(r => {
      if (dirFilter === 'IN' && r.inQty <= 0) return false;
      if (dirFilter === 'OUT' && r.outQty <= 0) return false;
      if (q && !`${r.date} ${r.source} ${r.refNo} ${r.warehouseName} ${r.party} ${r.note}`.toLowerCase().includes(q)) return false;
      return true;
    });

    lastComputed = { prod, openingBal, totalIn, totalOut, closingBal, systemOnHand, displayRows };

    document.getElementById('pl-kpis').innerHTML = `
      <div class="kpi-card border-l-4 border-l-slate-500">
        <p class="text-[11px] font-bold text-slate-500">Opening Balance</p>
        <p class="text-lg font-extrabold text-slate-800 mt-0.5">${openingBal.toLocaleString()} <span class="text-xs font-normal text-slate-400">${prod.unit || 'pcs'}</span></p>
        <p class="text-[10px] text-slate-400">${fromDate ? `Before ${fromDate}` : 'From beginning'}</p>
      </div>
      <div class="kpi-card border-l-4 border-l-emerald-600">
        <p class="text-[11px] font-bold text-slate-500">Total Stock IN (+)</p>
        <p class="text-lg font-extrabold text-emerald-600 mt-0.5">+${totalIn.toLocaleString()} <span class="text-xs font-normal text-slate-400">${prod.unit || 'pcs'}</span></p>
        <p class="text-[10px] text-slate-400">${inPeriodRows.filter(r => r.inQty > 0).length} incoming record(s)</p>
      </div>
      <div class="kpi-card border-l-4 border-l-rose-600">
        <p class="text-[11px] font-bold text-slate-500">Total Stock OUT (-)</p>
        <p class="text-lg font-extrabold text-rose-600 mt-0.5">-${totalOut.toLocaleString()} <span class="text-xs font-normal text-slate-400">${prod.unit || 'pcs'}</span></p>
        <p class="text-[10px] text-slate-400">${inPeriodRows.filter(r => r.outQty > 0).length} outgoing record(s)</p>
      </div>
      <div class="kpi-card border-l-4 border-l-blue-600">
        <p class="text-[11px] font-bold text-slate-500">Closing Balance</p>
        <p class="text-lg font-extrabold text-blue-700 mt-0.5">${closingBal.toLocaleString()} <span class="text-xs font-normal text-slate-400">${prod.unit || 'pcs'}</span></p>
        <p class="text-[10px] ${variance === 0 ? 'text-emerald-600 font-semibold' : 'text-amber-700 font-semibold'}">
          System On-Hand: ${systemOnHand.toLocaleString()} ${variance === 0 ? '• Matched ✓' : `(Diff: ${variance > 0 ? '+' : ''}${variance})`}
        </p>
      </div>
    `;

    const tbody = document.getElementById('pl-tbody');
    const pager = document.getElementById('pl-pager');

    const res = Utils.paginateTable({
      rows: displayRows,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: (r) => `
        <tr class="hover:bg-slate-50">
          <td class="p-3 font-mono whitespace-nowrap" data-sort="${r.date}">${r.date}</td>
          <td class="p-3" data-sort="${r.source}"><span class="badge ${r.badgeCls}">${r.source}</span></td>
          <td class="p-3 font-mono font-bold text-slate-800" data-sort="${r.refNo}">${r.refNo}</td>
          <td class="p-3" data-sort="${r.warehouseName}">${r.warehouseName}</td>
          <td class="p-3" data-sort="${r.party || ''}">
            <div class="font-semibold text-slate-700">${r.party || '-'}</div>
            ${r.note ? `<div class="text-[10px] text-slate-400 max-w-[220px] truncate">${r.note}</div>` : ''}
          </td>
          <td class="p-3 text-right font-bold ${r.inQty > 0 ? 'text-emerald-600' : 'text-slate-300'}" data-sort="${r.inQty}">${r.inQty > 0 ? '+' + r.inQty.toLocaleString() : '-'}</td>
          <td class="p-3 text-right font-bold ${r.outQty > 0 ? 'text-rose-600' : 'text-slate-300'}" data-sort="${r.outQty}">${r.outQty > 0 ? '-' + r.outQty.toLocaleString() : '-'}</td>
          <td class="p-3 text-right font-extrabold text-blue-700" data-sort="${r.balance}">${r.balance.toLocaleString()}</td>
          ${canCost() ? `<td class="p-3 text-right text-slate-600" data-sort="${r.unitCost}">${r.unitCost > 0 ? Utils.formatMoney(r.unitCost) : '-'}</td>` : ''}
        </tr>`,
      emptyHtml: `<tr><td colspan="${colSpan}" class="p-8 text-center text-slate-400">No stock movements found for "${prod.name}" in this period.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; draw(); }
    });
    curPage = res.page;
    Utils.enableTableSort?.(container);
  };

  const picker = Utils.mountProductPicker(document.getElementById('pl-prod-picker'), {
    products,
    selectedId: '',
    compact: false,
    placeholder: 'Type SKU, Name, Barcode or Category...',
    metaFn: (p) => {
      const tot = warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
      return `${p.sku || '-'} • OH: ${tot} ${p.unit || ''}`;
    },
    onSelect: (p) => {
      selectedProdId = p?.id || '';
      curPage = 1;
      draw();
    }
  });

  document.getElementById('pl-wh').onchange = (e) => { selectedWhId = e.target.value; curPage = 1; draw(); };
  document.getElementById('pl-from').onchange = (e) => { fromDate = e.target.value; curPage = 1; draw(); };
  document.getElementById('pl-to').onchange = (e) => { toDate = e.target.value; curPage = 1; draw(); };
  document.getElementById('pl-dir').onchange = (e) => { dirFilter = e.target.value; curPage = 1; draw(); };
  document.getElementById('pl-q').oninput = Utils.debounce((e) => { searchQ = e.target.value; curPage = 1; draw(); }, 220);
  document.getElementById('pl-pgsize').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; draw(); };

  document.getElementById('pl-scan').onclick = () => runScan((code) => {
    const q = String(code || '').trim().toLowerCase();
    const hit = products.find(p =>
      String(p.barcode || '').toLowerCase() === q ||
      String(p.sku || '').toLowerCase() === q
    );
    if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');
    selectedProdId = hit.id;
    picker?.setProduct(hit);
    curPage = 1;
    draw();
    Utils.toast(`Loaded Stock Card: ${hit.name}`);
  });

  document.getElementById('pl-exp').onclick = () => {
    const { prod, displayRows } = lastComputed;
    if (!prod) return Utils.toast('Select a product first', 'warning');
    const rows = displayRows.map(r => ({
      Date: r.date,
      SKU: prod.sku,
      Product: prod.name,
      Source: r.source,
      RefNo: r.refNo,
      Location: r.warehouseName,
      Party: r.party,
      Note: r.note,
      IN: r.inQty,
      OUT: r.outQty,
      Balance: r.balance,
      ...(canCost() ? { UnitCost: r.unitCost } : {})
    }));
    ExcelTool.exportJSON(rows, `Product_Ledger_${prod.sku}_${Utils.today()}.xlsx`, 'ProductLedger');
  };

  document.getElementById('pl-print').onclick = () => {
    const { prod, openingBal, totalIn, totalOut, closingBal, displayRows } = lastComputed;
    if (!prod) return Utils.toast('Select a product first', 'warning');
    const whTitle = selectedWhId ? whNameMap[selectedWhId] : 'All Locations';
    const bodyHTML = `
      <table>
        <thead>
          <tr>
            <th>Date</th><th>Source</th><th>Ref No</th><th>Location</th><th>Party / Note</th>
            <th style="text-align:right;">IN (+)</th><th style="text-align:right;">OUT (-)</th><th style="text-align:right;">Balance</th>
          </tr>
        </thead>
        <tbody>
          <tr style="background:#f8fafc;font-weight:700;">
            <td colspan="5">Opening Balance ${fromDate ? `(Before ${fromDate})` : ''}</td>
            <td style="text-align:right;">-</td><td style="text-align:right;">-</td>
            <td style="text-align:right;">${openingBal.toLocaleString()}</td>
          </tr>
          ${!displayRows.length
            ? '<tr><td colspan="8" style="text-align:center;">No movements in selected period.</td></tr>'
            : displayRows.map(r => `
                <tr>
                  <td>${r.date}</td>
                  <td>${r.source}</td>
                  <td style="font-family:monospace;">${r.refNo}</td>
                  <td>${r.warehouseName}</td>
                  <td>${r.party || ''}${r.note ? ` — ${r.note}` : ''}</td>
                  <td style="text-align:right;color:#047857;font-weight:700;">${r.inQty > 0 ? '+' + r.inQty : '-'}</td>
                  <td style="text-align:right;color:#dc2626;font-weight:700;">${r.outQty > 0 ? '-' + r.outQty : '-'}</td>
                  <td style="text-align:right;font-weight:800;">${r.balance.toLocaleString()}</td>
                </tr>`).join('')}
        </tbody>
      </table>`;

    Utils.printDocument({
      title: 'PRODUCT LEDGER (STOCK CARD)',
      docNo: `LED-${prod.sku}`,
      date: Utils.today(),
      statusBadge: whTitle.toUpperCase(),
      partyTitle: 'Product Information',
      partyName: `${prod.name} (${prod.sku})`,
      partyMeta: `Category: ${prod.category || '-'} | Unit: ${prod.unit || 'pcs'} | Period: ${fromDate || 'Beginning'} to ${toDate || 'Today'}`,
      bodyHTML,
      totalsHTML: `<div>Opening Balance: <strong>${openingBal.toLocaleString()}</strong></div><div>Total IN: <strong>+${totalIn.toLocaleString()}</strong> | Total OUT: <strong>-${totalOut.toLocaleString()}</strong></div><div style="font-size:14px;font-weight:800;border-top:2px solid #0f172a;padding-top:4px;margin-top:4px;">CLOSING BALANCE: ${closingBal.toLocaleString()} ${prod.unit || ''}</div>`,
      settings,
      forceA4: true
    });
  };

  draw();
}
// === END OF product-ledger.js ===
