import { DB } from '../core/db.js';
import { BranchGuard } from '../core/branch-guard.js';
import { StockControl } from '../core/stock-control.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;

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

export async function renderPicklists(container) {
  const [allPicks, allSales, products, allWarehouses, allBins, settingsList] = await Promise.all([
    DB.getAll('picklists').catch(() => []),
    DB.getAll('sales').catch(() => []),
    DB.getAll('products').catch(() => []),
    DB.getAll('warehouses').catch(() => []),
    DB.getAll('warehouseBins').catch(() => []),
    DB.getAll('settings').catch(() => [])
  ]);
  const warehouses = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(allWarehouses) : allWarehouses;
  const sales = BranchGuard.filterRecords ? BranchGuard.filterRecords(allSales) : allSales;
  const settings = settingsList[0] || {};

  const openSOs = sales.filter(s => {
    if (s.orderStage === 'Cancelled') return false;
    return (s.items || []).some(i => {
      const ord = Number(i.qty || 0);
      const del = i.deliveredQty !== undefined ? Number(i.deliveredQty) : ord;
      return Math.max(0, ord - del) > 0;
    });
  });

  const pendingCount = allPicks.filter(p => p.status === 'Pending').length;
  const pickedCount = allPicks.filter(p => p.status === 'Picked' || p.status === 'Packed').length;

  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Picklists</p><p class="text-xl font-bold text-slate-800">${allPicks.length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Pending Picking</p><p class="text-xl font-bold text-amber-600">${pendingCount}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Picked / Ready</p><p class="text-xl font-bold text-emerald-600">${pickedCount}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">SOs Ready to Pick</p><p class="text-xl font-bold text-blue-600">${openSOs.length}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-pk" class="btn-primary"><i class="fa-solid fa-clipboard-list"></i> Create Picklist from SO</button>
        <button id="btn-exp-pk" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel') || 'Export'}</button>
      </div>
      <div class="flex gap-2 items-center">
        <select id="pk-page-size" class="input-field w-24 text-xs"><option value="25">25 / pg</option><option value="50" selected>50 / pg</option><option value="100">100 / pg</option><option value="99999">All</option></select>
        <select id="pk-st-flt" class="input-field w-32 text-xs"><option value="">All Status</option><option value="Pending">Pending</option><option value="Picked">Picked</option><option value="Packed">Packed</option></select>
        <input id="pk-search" class="input-field w-48 text-xs" placeholder="Search Picklist, Invoice, Customer..." />
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Picklist No / Date</th><th class="p-3">Invoice No.</th><th class="p-3">Customer</th><th class="p-3">Delivery</th><th class="p-3">Status</th><th class="p-3 text-right">Pick Qty</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody id="pk-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="pk-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const openCreateModal = () => {
    if (!openSOs.length) return Utils.toast('No pending Sales Orders to create a picklist', 'info');
    Utils.openModal('Generate Picklist from Sales Order', `
      <form id="f-pk-new" class="space-y-3 text-xs">
        <div>
          <label class="font-semibold block mb-1">Select Sales Order (Invoice No.)</label>
          <select id="pk-so-sel" class="input-field text-xs">
            ${openSOs.slice().reverse().map(s => `<option value="${s.id}">${s.invoiceNo} — ${s.customerName} (${s.date})</option>`).join('')}
          </select>
        </div>
        <div id="pk-so-preview" class="p-3 bg-slate-50 rounded-xl border space-y-1.5"></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary"><i class="fa-solid fa-plus"></i> Generate Picklist</button>
        </div>
      </form>
    `, 'md');

    const drawPreview = () => {
      const s = openSOs.find(x => x.id === document.getElementById('pk-so-sel').value);
      if (!s) return;
      const lines = (s.items || []).map(i => {
        const rem = Math.max(0, Number(i.qty || 0) - Number(i.deliveredQty ?? i.qty ?? 0));
        if (rem <= 0) return '';
        const prod = products.find(p => p.id === i.productId);
        if (prod && prod.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
          const compRows = prod.bom.map(c => {
            const raw = products.find(x => x.id === c.productId);
            const cQty = rem * Math.max(1, Number(c.qty || 1));
            return `<div class="flex justify-between pl-3 text-[11px] text-purple-800"><span>↳ ${raw?.name || c.productId}</span><strong>${cQty} pcs</strong></div>`;
          }).join('');
          return `<div class="p-2 rounded-lg bg-purple-50 border border-purple-200 space-y-0.5">
            <div class="flex justify-between font-bold text-purple-900"><span><i class="fa-solid fa-layer-group mr-1"></i>${i.name} (${rem} set)</span><span class="text-[10px] uppercase">Auto-Explodes to Parts</span></div>
            ${compRows}
          </div>`;
        }
        return `<div class="flex justify-between"><span>• ${i.name}</span><strong>${rem} pcs</strong></div>`;
      }).filter(Boolean).join('');
      document.getElementById('pk-so-preview').innerHTML = `<div class="font-bold text-slate-700 mb-1">Invoice: <span class="font-mono text-blue-700">${s.invoiceNo}</span> • ${s.customerName}</div>${lines}`;
    };
    document.getElementById('pk-so-sel').onchange = drawPreview;
    drawPreview();

    document.getElementById('f-pk-new').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const s = openSOs.find(x => x.id === document.getElementById('pk-so-sel').value);
        const pk = await StockControl.createPicklistFromSale(s, warehouses, allBins, products);
        Utils.closeModal();
        Utils.toast(`Created ${pk.pickNo} for ${s.invoiceNo}!`);
        await window.ERP?.refreshWmsBadges?.();
        renderPicklists(container);
      } catch (err) { Utils.toast(err.message, 'error'); }
    };
  };

  const openPickSheetModal = (pk) => {
    const items = JSON.parse(JSON.stringify(pk.items || []));
    const invNo = pk.refInvoiceNo || pk.invoiceNo || '-';

    Utils.openModal(`Picklist Sheet — ${pk.pickNo} (Invoice: ${invNo})`, `
      <form id="f-pk-sheet" class="space-y-3 text-xs">
        <div class="p-3 bg-purple-50 border border-purple-200 rounded-xl flex flex-wrap justify-between items-center gap-2">
          <div>
            <div><strong>Picklist No:</strong> <span class="font-mono font-extrabold text-purple-800">${pk.pickNo}</span> • <strong>Invoice No:</strong> <span class="font-mono font-extrabold text-blue-800">${invNo}</span></div>
            <div class="text-slate-600 mt-0.5">Customer: <strong>${pk.customerName || '-'}</strong> • Delivery: ${pk.deliveryMethod || '-'}</div>
          </div>
          <button type="button" id="pks-scan" class="btn-secondary text-xs text-blue-700 border-blue-200 bg-white"><i class="fa-solid fa-barcode"></i> Scan Pick</button>
        </div>

        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2 w-10 text-center">Done</th><th class="p-2">Product / Component Part</th><th class="p-2">Warehouse</th><th class="p-2">Bin</th><th class="p-2 text-right">Pick Qty</th></tr></thead>
            <tbody class="divide-y">
              ${items.map((it, idx) => `
                <tr>
                  <td class="p-2 text-center"><input type="checkbox" data-pkc="${idx}" ${it.picked ? 'checked' : ''} /></td>
                  <td class="p-2">
                    <div class="font-semibold">${it.name}</div>
                    ${it.fromBomName ? `<div class="text-[10px] text-purple-700 font-semibold">From BOM: ${it.fromBomName} (×${it.bomRatio || 1}/set)</div>` : ''}
                  </td>
                  <td class="p-2">${it.warehouseName || '-'}</td>
                  <td class="p-2 font-mono font-bold text-indigo-700">${it.binCode || '-'}</td>
                  <td class="p-2 text-right font-extrabold">${it.pickQty}</td>
                </tr>`).join('')}
            </tbody>
          </table>
        </div>

        <div><label class="font-semibold block mb-0.5">Packing / Picker Remarks</label><input id="pks-note" class="input-field" value="${pk.notes || ''}" /></div>
        <div class="flex justify-between items-center pt-2 border-t">
          <button type="button" id="pks-print" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Print Picklist</button>
          <div class="flex gap-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary"><i class="fa-solid fa-check"></i> Save Pick Status</button>
          </div>
        </div>
      </form>
    `, 'lg');

    document.getElementById('pks-print').onclick = () => StockControl.printPicklist(pk, settings);
    document.getElementById('pks-scan').onclick = () => runScan((code) => {
      const q = String(code || '').trim().toLowerCase();
      const idx = items.findIndex(x => String(x.sku || '').toLowerCase() === q || String(x.name || '').toLowerCase().includes(q));
      if (idx < 0) return Utils.toast(`Item not in picklist: ${code}`, 'error');
      const chk = document.querySelector(`[data-pkc="${idx}"]`);
      if (chk) { chk.checked = true; items[idx].picked = true; Utils.toast(`Picked: ${items[idx].name}`); }
    });

    document.getElementById('f-pk-sheet').onsubmit = async (e) => {
      e.preventDefault();
      items.forEach((it, idx) => {
        it.picked = !!document.querySelector(`[data-pkc="${idx}"]`)?.checked;
      });
      const allPicked = items.length > 0 && items.every(i => i.picked);
      pk.items = items;
      pk.status = allPicked ? 'Picked' : 'Pending';
      pk.notes = document.getElementById('pks-note').value.trim();
      await DB.save('picklists', pk);
      if (allPicked && (pk.refSaleId || invNo !== '-')) {
        const s = sales.find(x => x.id === pk.refSaleId || x.invoiceNo === invNo);
        if (s && (!s.orderStage || s.orderStage === 'Confirmed' || s.orderStage === 'Invoiced')) {
          s.orderStage = 'Picked';
          await DB.save('sales', s);
        }
      }
      await Audit.log('PICKLIST_UPDATED', 'deliveries', `${pk.pickNo} (${invNo}) -> ${pk.status}`);
      Utils.closeModal();
      Utils.toast(`Updated ${pk.pickNo} (${pk.status})!`);
      await window.ERP?.refreshWmsBadges?.();
      renderPicklists(container);
    };
  };

  const renderPkRow = (pk) => {
    const invNo = pk.refInvoiceNo || pk.invoiceNo || '-';
    const totQty = (pk.items || []).reduce((a, x) => a + Number(x.pickQty || 0), 0);
    const stCls = pk.status === 'Picked' || pk.status === 'Packed' ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-800';
    return `
      <tr class="clickable-row" data-insp-pk="${pk.id}">
        <td class="p-3"><div class="font-mono font-bold text-purple-800">${pk.pickNo}</div><div class="text-[10px] text-slate-400">${pk.date || ''}</div></td>
        <td class="p-3 font-mono font-bold text-blue-700">${invNo}</td>
        <td class="p-3 font-semibold">${pk.customerName || '-'}</td>
        <td class="p-3 text-slate-600">${pk.deliveryMethod || '-'}</td>
        <td class="p-3"><span class="badge ${stCls}">${pk.status || 'Pending'}</span></td>
        <td class="p-3 text-right font-extrabold">${totQty} pcs</td>
        <td class="p-3 text-right whitespace-nowrap space-x-1">
          <button type="button" data-pr-pk="${pk.id}" class="btn-secondary text-[11px] py-1 px-2" title="Print Picklist"><i class="fa-solid fa-print"></i></button>
          ${canMod() ? `<button type="button" data-dl-pk="${pk.id}" class="text-rose-600 px-1">Delete</button>` : ''}
        </td>
      </tr>`;
  };

  const drawList = () => {
    const q = document.getElementById('pk-search').value.trim().toLowerCase();
    const sf = document.getElementById('pk-st-flt').value;
    const list = allPicks.filter(pk => {
      const invNo = pk.refInvoiceNo || pk.invoiceNo || '';
      return (!sf || (pk.status || 'Pending') === sf) &&
        (!q || `${pk.pickNo} ${invNo} ${pk.customerName || ''}`.toLowerCase().includes(q));
    }).slice().reverse();

    const tbody = document.getElementById('pk-tbody');
    const pager = document.getElementById('pk-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderPkRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No picklists created yet.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawList(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-pk]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      openPickSheetModal(allPicks.find(x => x.id === tr.dataset.inspPk));
    });
    tbody.querySelectorAll('[data-pr-pk]').forEach(b => b.onclick = () => StockControl.printPicklist(allPicks.find(x => x.id === b.dataset.prPk), settings));
    tbody.querySelectorAll('[data-dl-pk]').forEach(b => b.onclick = async () => {
      if (!confirm('Delete this picklist?')) return;
      await DB.remove('picklists', b.dataset.dlPk);
      Utils.toast('Picklist deleted');
      await window.ERP?.refreshWmsBadges?.();
      renderPicklists(container);
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('pk-search').oninput = Utils.debounce(() => { curPage = 1; drawList(); }, 220);
  document.getElementById('pk-st-flt').onchange = () => { curPage = 1; drawList(); };
  document.getElementById('pk-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawList(); };
  document.getElementById('btn-new-pk').onclick = openCreateModal;
  document.getElementById('btn-exp-pk').onclick = () => ExcelTool.exportJSON(allPicks.map(p => ({
    PicklistNo: p.pickNo, InvoiceNo: p.refInvoiceNo || p.invoiceNo || '', Date: p.date, Customer: p.customerName, Status: p.status,
    TotalQty: (p.items || []).reduce((a, x) => a + Number(x.pickQty || 0), 0)
  })), `Picklists_${Utils.today()}.xlsx`, 'Picklists');

  drawList();
}
// === END OF picklists.js ===
