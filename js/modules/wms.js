import { DB } from '../core/db.js';
import { BranchGuard } from '../core/branch-guard.js';
import { WMSEngine } from '../core/wms-engine.js';
import { StockControl } from '../core/stock-control.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { i18n } from '../core/i18n.js';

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

function findProdByCode(products, code) {
  const q = String(code || '').trim().toLowerCase();
  if (!q) return null;
  return products.find(p =>
    String(p.barcode || '').trim().toLowerCase() === q ||
    String(p.sku || '').trim().toLowerCase() === q ||
    String(p.name || '').trim().toLowerCase() === q
  ) || null;
}

export async function renderWMS(container) {
  const [allWarehouses, settingsList] = await Promise.all([
    DB.getAll('warehouses'),
    DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const settings = settingsList[0] || {};

  if (!warehouses.length) {
    container.innerHTML = `<div class="card p-8 text-center text-slate-500 text-sm">No warehouses configured yet. Please add a Warehouse in Settings first.</div>`;
    return;
  }

  let activeWhId = BranchGuard.getDefaultWarehouseId(allWarehouses) || warehouses[0].id;
  let activeTab = window.ERP_WMS_STATE?.getSubTab?.() || 'inbound';
  let selectedDate = Utils.today();
  let searchQ = '';
  let logTypeFilter = '';
  let stkTypeFilter = '';
  let curPage = 1;
  let stkPageSize = 50;

  const setSubTab = (nextTab) => {
    activeTab = nextTab;
    window.ERP_WMS_STATE?.setSubTab?.(nextTab);
    curPage = 1;
  };

  container.innerHTML = `
    <div class="card p-3.5 mb-4 flex flex-wrap items-end justify-between gap-3 bg-gradient-to-r from-slate-900 to-blue-950 text-white border-slate-800">
      <div class="flex flex-wrap items-end gap-2.5">
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5"><i class="fa-solid fa-warehouse mr-1 text-blue-400"></i>My Location / Warehouse</label>
          <select id="wms-wh-sel" class="rounded-lg bg-white text-slate-900 text-xs font-bold px-3 py-1.5 border border-slate-300" ${warehouses.length === 1 ? 'disabled' : ''}>
            ${warehouses.map(w => `<option value="${w.id}" ${w.id === activeWhId ? 'selected' : ''}>${w.name} (${w.code || w.id})</option>`).join('')}
          </select>
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">Operation Date</label>
          <input id="wms-date" type="date" class="rounded-lg bg-white text-slate-900 text-xs font-semibold px-2.5 py-1.5" value="${selectedDate}" />
        </div>
      </div>

      <div class="flex flex-wrap gap-1.5">
        <button type="button" id="wms-btn-mark-seen" class="px-2.5 py-1.5 rounded-lg bg-white/10 hover:bg-white/20 text-slate-200 text-xs font-semibold border border-white/15 transition" title="Mark new updates as seen">
          <i class="fa-solid fa-check-double mr-1 text-emerald-400"></i>Mark Seen
        </button>
        <button type="button" id="wms-btn-direct-in" class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold transition">
          <i class="fa-solid fa-arrow-down-to-bracket mr-1"></i>Direct Receive (IN)
        </button>
        <button type="button" id="wms-btn-direct-out" class="px-3 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-500 text-white text-xs font-bold transition">
          <i class="fa-solid fa-arrow-up-from-bracket mr-1"></i>Direct Dispatch (OUT)
        </button>
        <button type="button" id="wms-btn-move" class="px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 text-white text-xs font-semibold border border-white/20 transition">
          <i class="fa-solid fa-arrows-left-right mr-1"></i>Bin Move
        </button>
        <button type="button" id="wms-btn-print-day" class="px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 text-white text-xs font-semibold border border-white/20 transition">
          <i class="fa-solid fa-print mr-1"></i>Daily Sheet
        </button>
      </div>
    </div>

    <div id="wms-kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <div class="card p-2 mb-4 flex flex-wrap justify-between items-center gap-2">
      <div id="wms-tabs" class="flex gap-1.5 overflow-x-auto"></div>
      <div class="flex gap-1.5 items-center">
        <input id="wms-search" class="input-field w-44 sm:w-52 text-xs" placeholder="Search PO, SO, Picklist, SKU, Bin..." />
        <button type="button" id="wms-scan-search" class="btn-secondary px-2.5 text-xs text-blue-700 border-blue-200 bg-blue-50/70" title="Scan Barcode"><i class="fa-solid fa-barcode"></i></button>
      </div>
    </div>

    <div id="wms-panel"></div>
  `;

  const refresh = async () => {
    const [products, purchases, sales, picklists, allBins, allLogs] = await Promise.all([
      DB.getAll('products'),
      DB.getAll('purchases'),
      DB.getAll('sales'),
      DB.getAll('picklists').catch(() => []),
      DB.getAll('warehouseBins').catch(() => []),
      DB.getAll('wmsLogs').catch(() => [])
    ]);

    const wh = warehouses.find(w => w.id === activeWhId) || warehouses[0];
    const whBins = WMSEngine.getBinsForWarehouse(allBins, wh.id);
    const unread = WMSEngine.getUnreadCounts({ whId: wh.id, purchases, sales, picklists, wmsLogs: allLogs });

    // Physical non-BOM warehouse items (Standalone Products + Component Parts)
    const physicalItems = products.filter(p => p.type !== 'bom');
    const matrix = StockControl.buildInventoryMatrix(products, sales, purchases, warehouses);

    const pendingPOs = purchases.filter(po => {
      if (String(po.warehouseId) !== String(wh.id)) return false;
      return (po.items || []).some(i => Number(i.qty || 0) > Number(i.receivedQty ?? i.qty ?? 0));
    });
    const pendingInQty = pendingPOs.reduce((s, po) => s + (po.items || []).reduce((a, i) => a + Math.max(0, Number(i.qty || 0) - Number(i.receivedQty ?? i.qty ?? 0)), 0), 0);

    const pendingSOs = sales.filter(s => {
      if (s.orderStage === 'Cancelled') return false;
      return (s.items || []).some(i => {
        const iWh = i.warehouseId || s.warehouseId;
        return String(iWh) === String(wh.id) && Number(i.qty || 0) > Number(i.deliveredQty ?? i.qty ?? 0);
      });
    });
    const pendingOutQty = pendingSOs.reduce((s, o) => s + (o.items || []).reduce((a, i) => {
      const iWh = i.warehouseId || o.warehouseId;
      if (String(iWh) !== String(wh.id)) return a;
      return a + Math.max(0, Number(i.qty || 0) - Number(i.deliveredQty ?? i.qty ?? 0));
    }, 0), 0);

    const whLogs = allLogs.filter(l => String(l.warehouseId) === String(wh.id));
    const dayLogs = selectedDate ? whLogs.filter(l => l.date === selectedDate) : whLogs;
    const dayIn = dayLogs.filter(l => l.type === 'IN').reduce((a, x) => a + Number(x.qty || 0), 0);
    const dayOut = dayLogs.filter(l => l.type === 'OUT').reduce((a, x) => a + Number(x.qty || 0), 0);
    const totalWhStock = physicalItems.reduce((a, p) => a + Number(p.stock?.[wh.id] || 0), 0);

    document.getElementById('wms-kpis').innerHTML = `
      <div class="kpi-card border-l-4 border-l-emerald-600">
        <p class="text-[11px] text-slate-500 font-bold">Pending Inbound (PO)</p>
        <p class="text-lg font-extrabold text-emerald-700 mt-0.5">${pendingPOs.length} PO <span class="text-xs font-semibold text-slate-500">(+${pendingInQty} pcs)</span></p>
        <p class="text-[10px] text-slate-400">BOM auto-explodes to Parts on GRN</p>
      </div>
      <div class="kpi-card border-l-4 border-l-blue-600">
        <p class="text-[11px] text-slate-500 font-bold">Pending Outbound (SO)</p>
        <p class="text-lg font-extrabold text-blue-700 mt-0.5">${pendingSOs.length} SO <span class="text-xs font-semibold text-slate-500">(-${pendingOutQty} pcs)</span></p>
        <p class="text-[10px] text-slate-400">${unread.openPicklists} open picklist(s)</p>
      </div>
      <div class="kpi-card border-l-4 border-l-indigo-600">
        <p class="text-[11px] text-slate-500 font-bold">Daily Activity (${selectedDate || 'All'})</p>
        <p class="text-lg font-extrabold mt-0.5"><span class="text-emerald-600">+${dayIn}</span> <span class="text-slate-300">/</span> <span class="text-rose-600">-${dayOut}</span></p>
        <p class="text-[10px] text-slate-400">${unread.dailyNew} new update(s) • ${dayLogs.length} log(s)</p>
      </div>
      <div class="kpi-card border-l-4 border-l-purple-600">
        <p class="text-[11px] text-slate-500 font-bold">Physical Stock (Products + Parts)</p>
        <p class="text-lg font-extrabold text-purple-700 mt-0.5">${totalWhStock.toLocaleString()} pcs <span class="text-xs font-semibold text-slate-500">(${whBins.length} Bins)</span></p>
        <p class="text-[10px] text-slate-400">${wh.name}</p>
      </div>
    `;

    const SUB_TABS = [
      { id: 'inbound', label: 'Inbound Receive (PO)', icon: 'fa-dolly', badge: unread.inbound },
      { id: 'outbound', label: 'Outbound Dispatch (SO)', icon: 'fa-truck-ramp-box', badge: unread.outbound },
      { id: 'stock_status', label: 'Stock Status (Products & Parts)', icon: 'fa-boxes-stacked', badge: 0 },
      { id: 'bins', label: 'Sub-Locations / Bins', icon: 'fa-table-cells', badge: 0 },
      { id: 'locator', label: 'Bin Stock Locator', icon: 'fa-magnifying-glass-location', badge: 0 },
      { id: 'daily', label: 'Daily In/Out Log', icon: 'fa-calendar-day', badge: unread.dailyNew }
    ];

    const tabsEl = document.getElementById('wms-tabs');
    tabsEl.innerHTML = SUB_TABS.map(t => `
      <button type="button" data-wtab="${t.id}" class="tab-btn inline-flex items-center gap-1.5 ${activeTab === t.id ? 'active' : ''}">
        <i class="fa-solid ${t.icon}"></i>
        <span>${t.label}</span>
        ${t.badge > 0 ? `<span class="px-1.5 py-0.2 text-[10px] font-extrabold rounded-full ${activeTab === t.id ? 'bg-white text-blue-700' : 'bg-rose-600 text-white'}">${t.badge}</span>` : ''}
      </button>
    `).join('');

    tabsEl.querySelectorAll('[data-wtab]').forEach(btn => {
      btn.onclick = () => { setSubTab(btn.dataset.wtab); refresh(); };
    });

    const panel = document.getElementById('wms-panel');
    const q = searchQ.trim().toLowerCase();

    document.getElementById('wms-btn-mark-seen').onclick = async () => {
      await WMSEngine.markSeen(wh.id);
      await window.ERP?.refreshWmsBadges?.();
      Utils.toast(`Marked current items in ${wh.name} as seen!`);
      refresh();
    };
    document.getElementById('wms-btn-direct-in').onclick = () => openDirectModal('IN', wh, physicalItems, whBins);
    document.getElementById('wms-btn-direct-out').onclick = () => openDirectModal('OUT', wh, physicalItems, whBins);
    document.getElementById('wms-btn-move').onclick = () => openMoveModal(wh, physicalItems, whBins);
    document.getElementById('wms-btn-print-day').onclick = () => WMSEngine.printDailySheet({ date: selectedDate, warehouseName: wh.name, logs: dayLogs, settings });

    if (activeTab === 'inbound') {
      const list = pendingPOs.filter(po => !q || `${po.poNo} ${po.supplierName}`.toLowerCase().includes(q)).slice().reverse();
      panel.innerHTML = `
        <div class="card overflow-hidden">
          <div class="px-4 py-2.5 bg-slate-50 border-b flex justify-between items-center text-xs">
            <span class="font-bold text-slate-700"><i class="fa-solid fa-dolly text-emerald-600 mr-1.5"></i>Incoming Purchase Orders for ${wh.name} (${list.length})</span>
            <span class="text-slate-400">BOM orders automatically explode into Component Parts on GRN</span>
          </div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr><th class="p-3">PO No / Date</th><th class="p-3">Supplier</th><th class="p-3">Items Progress</th><th class="p-3 text-right">Remaining Qty</th><th class="p-3 text-right">Action</th></tr>
              </thead>
              <tbody class="divide-y">
                ${!list.length
                  ? `<tr><td colspan="5" class="p-8 text-center text-slate-400">All Purchase Orders for ${wh.name} are fully received!</td></tr>`
                  : list.map(po => {
                      const ord = (po.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
                      const rec = (po.items || []).reduce((a, i) => a + Number(i.receivedQty ?? i.qty ?? 0), 0);
                      const rem = Math.max(0, ord - rec);
                      return `
                        <tr class="hover:bg-slate-50">
                          <td class="p-3"><div class="font-mono font-bold text-slate-800">${po.poNo}</div><div class="text-[10px] text-slate-400">${po.date}</div></td>
                          <td class="p-3 font-semibold">${po.supplierName}</td>
                          <td class="p-3"><span class="badge bg-amber-100 text-amber-800">${po.receivingStatus || 'Pending'}</span> <span class="text-slate-500 ml-1">${rec} / ${ord} received</span></td>
                          <td class="p-3 text-right font-extrabold text-emerald-700">+${rem} pcs</td>
                          <td class="p-3 text-right">
                            <button type="button" data-wms-rec="${po.id}" class="btn-primary text-xs py-1"><i class="fa-solid fa-box-open"></i> Receive &amp; Put-away</button>
                          </td>
                        </tr>`;
                    }).join('')}
              </tbody>
            </table>
          </div>
        </div>`;

      panel.querySelectorAll('[data-wms-rec]').forEach(btn => {
        btn.onclick = () => openReceivePOModal(purchases.find(x => x.id === btn.dataset.wmsRec), wh, products, whBins);
      });
    } else if (activeTab === 'outbound') {
      const findPickForSale = (s) => picklists.find(pk => pk.refSaleId === s.id || pk.refInvoiceNo === s.invoiceNo);
      const list = pendingSOs.filter(s => {
        const pk = findPickForSale(s);
        return !q || `${s.invoiceNo} ${s.customerName} ${pk?.pickNo || s.picklistNo || ''}`.toLowerCase().includes(q);
      }).slice().reverse();

      panel.innerHTML = `
        <div class="card overflow-hidden">
          <div class="px-4 py-2.5 bg-slate-50 border-b flex justify-between items-center text-xs">
            <span class="font-bold text-slate-700"><i class="fa-solid fa-truck-ramp-box text-blue-600 mr-1.5"></i>Pending Outbound Sales Orders for ${wh.name} (${list.length})</span>
            <span class="text-slate-400">Picklist No. + Component Part Dispatch</span>
          </div>
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr><th class="p-3">Invoice / Date</th><th class="p-3">Picklist No.</th><th class="p-3">Customer</th><th class="p-3">Stage / Delivery</th><th class="p-3 text-right">To Dispatch</th><th class="p-3 text-right">Action</th></tr>
              </thead>
              <tbody class="divide-y">
                ${!list.length
                  ? `<tr><td colspan="6" class="p-8 text-center text-slate-400">No pending Sales Orders to dispatch from ${wh.name}!</td></tr>`
                  : list.map(s => {
                      const whItems = (s.items || []).filter(i => String(i.warehouseId || s.warehouseId) === String(wh.id));
                      const rem = whItems.reduce((a, i) => a + Math.max(0, Number(i.qty || 0) - Number(i.deliveredQty ?? i.qty ?? 0)), 0);
                      const pk = findPickForSale(s);
                      const pickLabel = pk?.pickNo || s.picklistNo || '-';
                      return `
                        <tr class="hover:bg-slate-50">
                          <td class="p-3"><div class="font-mono font-bold text-slate-800">${s.invoiceNo}</div><div class="text-[10px] text-slate-400">${s.date}</div></td>
                          <td class="p-3">
                            ${pickLabel !== '-'
                              ? `<span class="badge bg-purple-100 text-purple-800 font-mono font-bold">${pickLabel}</span>`
                              : `<span class="text-slate-400 text-[11px]">No Picklist</span>`}
                          </td>
                          <td class="p-3 font-semibold">${s.customerName}</td>
                          <td class="p-3"><span class="badge bg-blue-100 text-blue-700">${s.orderStage || 'Confirmed'}</span> <span class="text-slate-500 ml-1">${s.deliveryMethod || 'Self-Pickup'}</span></td>
                          <td class="p-3 text-right font-extrabold text-blue-700">${rem} pcs</td>
                          <td class="p-3 text-right whitespace-nowrap space-x-1">
                            ${pk ? `<button type="button" data-wms-prpk="${pk.id}" class="btn-secondary text-[11px] py-1 px-2" title="Print Picklist"><i class="fa-solid fa-clipboard-list text-purple-700"></i></button>` : ''}
                            <button type="button" data-wms-disp="${s.id}" class="btn-primary text-xs py-1"><i class="fa-solid fa-truck-fast"></i> Pick &amp; Dispatch</button>
                          </td>
                        </tr>`;
                    }).join('')}
              </tbody>
            </table>
          </div>
        </div>`;

      panel.querySelectorAll('[data-wms-prpk]').forEach(btn => {
        btn.onclick = () => StockControl.printPicklist(picklists.find(x => x.id === btn.dataset.wmsPrpk), settings);
      });
      panel.querySelectorAll('[data-wms-disp]').forEach(btn => {
        const sObj = sales.find(x => x.id === btn.dataset.wmsDisp);
        btn.onclick = () => openDispatchSOModal(sObj, findPickForSale(sObj), wh, products, whBins);
      });
    } else if (activeTab === 'stock_status') {
      // WMS Stock Status Table: Shows Non-BOM Standalone Products + Component Parts with Sorting & Pagination
      const filteredItems = physicalItems.filter(p => {
        if (p.active === false) return false;
        const itemType = p.type === 'part' ? 'part' : 'product';
        if (stkTypeFilter && itemType !== stkTypeFilter) return false;
        return !q || `${p.sku} ${p.barcode || ''} ${p.name} ${p.category || ''}`.toLowerCase().includes(q);
      });

      panel.innerHTML = `
        <div class="flex flex-wrap justify-between items-center gap-2 mb-3">
          <div class="flex flex-wrap gap-2 items-center">
            <select id="wms-stk-type" class="input-field w-44 text-xs font-semibold">
              <option value="">All Physical Items (${physicalItems.filter(p => p.active !== false).length})</option>
              <option value="product" ${stkTypeFilter === 'product' ? 'selected' : ''}>Standalone Products Only</option>
              <option value="part" ${stkTypeFilter === 'part' ? 'selected' : ''}>Part / Raw Materials Only</option>
            </select>
            <select id="wms-stk-pgsize" class="input-field w-24 text-xs">
              <option value="25" ${stkPageSize === 25 ? 'selected' : ''}>25 / pg</option>
              <option value="50" ${stkPageSize === 50 ? 'selected' : ''}>50 / pg</option>
              <option value="100" ${stkPageSize === 100 ? 'selected' : ''}>100 / pg</option>
              <option value="99999" ${stkPageSize === 99999 ? 'selected' : ''}>All</option>
            </select>
            <span class="text-[11px] text-slate-500">Click any column header to sort</span>
          </div>
          <button type="button" id="wms-exp-stkstatus" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Stock Status</button>
        </div>

        <div class="card overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr>
                  <th class="p-3">SKU / Code</th>
                  <th class="p-3">Item Name</th>
                  <th class="p-3">Type</th>
                  <th class="p-3 text-right">On-Hand (${wh.code || wh.name})</th>
                  <th class="p-3 text-right text-amber-700">Reserved</th>
                  <th class="p-3 text-right text-emerald-700">Available (ATP)</th>
                  <th class="p-3 text-right text-indigo-700">Incoming</th>
                  <th class="p-3 text-right">All-WH Total</th>
                  <th class="p-3">Bin Locations</th>
                </tr>
              </thead>
              <tbody id="wms-stk-tbody" class="divide-y"></tbody>
            </table>
          </div>
          <div id="wms-stk-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
        </div>`;

      const tbody = document.getElementById('wms-stk-tbody');
      const pager = document.getElementById('wms-stk-pager');

      const res = Utils.paginateTable({
        rows: filteredItems,
        page: curPage,
        pageSize: stkPageSize,
        tbodyEl: tbody,
        pagerEl: pager,
        renderRow: (p) => {
          const ctrl = matrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0, byWarehouse: {} };
          const ws = ctrl.byWarehouse[wh.id] || { onHand: Number(p.stock?.[wh.id] || 0), reserved: 0, available: Number(p.stock?.[wh.id] || 0), incoming: 0 };
          const bd = WMSEngine.getProductBinBreakdown(p, wh.id, whBins);
          const isPart = p.type === 'part';
          const isLow = ws.available <= Number(p.minStock || 5);
          return `
            <tr class="hover:bg-slate-50">
              <td class="p-3 font-mono font-bold text-slate-700">${p.sku || '-'}</td>
              <td class="p-3">
                <div class="font-bold text-slate-800">${p.name}</div>
                <div class="text-[10px] text-slate-400">${p.category || '-'} • Unit: ${p.unit || 'pcs'}</div>
              </td>
              <td class="p-3">
                <span class="badge ${isPart ? 'bg-amber-100 text-amber-800' : 'bg-blue-100 text-blue-700'}">${isPart ? 'Part / Raw' : 'Product'}</span>
              </td>
              <td class="p-3 text-right font-bold text-slate-900" data-sort="${ws.onHand}">${ws.onHand.toLocaleString()}</td>
              <td class="p-3 text-right font-bold ${ws.reserved > 0 ? 'text-amber-600' : 'text-slate-300'}" data-sort="${ws.reserved}">${ws.reserved.toLocaleString()}</td>
              <td class="p-3 text-right font-extrabold ${isLow ? 'text-rose-600' : 'text-emerald-700'}" data-sort="${ws.available}">${ws.available.toLocaleString()}</td>
              <td class="p-3 text-right font-bold ${ws.incoming > 0 ? 'text-indigo-600' : 'text-slate-300'}" data-sort="${ws.incoming}">${ws.incoming > 0 ? '+' + ws.incoming.toLocaleString() : '0'}</td>
              <td class="p-3 text-right font-semibold text-slate-600" data-sort="${ctrl.onHand}">${ctrl.onHand.toLocaleString()}</td>
              <td class="p-3">
                ${bd.entries.length
                  ? `<div class="flex flex-wrap gap-1">${bd.entries.map(e => `<span class="badge bg-indigo-50 text-indigo-800 border border-indigo-200 font-mono text-[10px]">${e.binCode}: ${e.qty}</span>`).join('')}</div>`
                  : `<span class="text-slate-400 text-[11px]">-</span>`}
              </td>
            </tr>`;
        },
        emptyHtml: `<tr><td colspan="9" class="p-8 text-center text-slate-400">No physical products or parts match current filter.</td></tr>`,
        onPageChange: (nextPg) => { curPage = nextPg; refresh(); }
      });
      curPage = res.page;

      document.getElementById('wms-stk-type').onchange = (e) => { stkTypeFilter = e.target.value; curPage = 1; refresh(); };
      document.getElementById('wms-stk-pgsize').onchange = (e) => { stkPageSize = Number(e.target.value) || 50; curPage = 1; refresh(); };
      document.getElementById('wms-exp-stkstatus').onclick = () => {
        const exportRows = filteredItems.map(p => {
          const ctrl = matrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0, byWarehouse: {} };
          const ws = ctrl.byWarehouse[wh.id] || { onHand: Number(p.stock?.[wh.id] || 0), reserved: 0, available: Number(p.stock?.[wh.id] || 0), incoming: 0 };
          return {
            SKU: p.sku,
            Name: p.name,
            Type: p.type === 'part' ? 'Part / Raw' : 'Product',
            Warehouse: wh.name,
            OnHand: ws.onHand,
            Reserved: ws.reserved,
            Available_ATP: ws.available,
            Incoming: ws.incoming,
            AllWarehouses_Total: ctrl.onHand
          };
        });
        ExcelTool.exportJSON(exportRows, `WMS_Stock_Status_${wh.code || wh.id}_${Utils.today()}.xlsx`, 'WMS_StockStatus');
      };
    } else if (activeTab === 'bins') {
      const list = whBins.filter(b => !q || `${b.code} ${b.zone} ${b.rack} ${b.shelf} ${b.bin} ${b.note}`.toLowerCase().includes(q));
      const qtyByBin = {};
      const skuCountByBin = {};
      physicalItems.forEach(p => {
        const bMap = p.binStock?.[wh.id] || {};
        for (const [bId, qty] of Object.entries(bMap)) {
          if (Number(qty) > 0) {
            qtyByBin[bId] = (qtyByBin[bId] || 0) + Number(qty);
            skuCountByBin[bId] = (skuCountByBin[bId] || 0) + 1;
          }
        }
      });

      panel.innerHTML = `
        <div class="flex flex-wrap justify-between items-center gap-2 mb-3">
          <div class="flex gap-2">
            <button type="button" id="wms-add-bin" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add Shelf / Bin</button>
            <button type="button" id="wms-exp-bins" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Bins</button>
          </div>
          <span class="text-xs text-slate-500">${wh.name} • ${list.length} Sub-Location(s)</span>
        </div>
        <div class="card overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr><th class="p-3">Bin Code (Click for Contents)</th><th class="p-3">Zone / Rack / Shelf / Bin</th><th class="p-3 text-right">SKUs</th><th class="p-3 text-right">Stored Qty</th><th class="p-3 text-right">Capacity</th><th class="p-3 text-right">Actions</th></tr>
            </thead>
            <tbody class="divide-y">
              ${!list.length
                ? `<tr><td colspan="6" class="p-8 text-center text-slate-400">No Shelves/Bins created for ${wh.name} yet. Click "+ Add Shelf / Bin" to start.</td></tr>`
                : list.map(b => {
                    const stored = Number(qtyByBin[b.id] || 0);
                    const cap = Number(b.capacity || 0);
                    const pct = cap > 0 ? Math.min(100, Math.round((stored / cap) * 100)) : 0;
                    const locParts = [b.zone && `Z:${b.zone}`, b.rack && `R:${b.rack}`, b.shelf && `S:${b.shelf}`, b.bin && `B:${b.bin}`].filter(Boolean);
                    return `
                      <tr class="clickable-row" data-insp-bin="${b.id}">
                        <td class="p-3"><div class="font-mono font-extrabold text-indigo-700">${b.code}</div><div class="text-[10px] text-slate-400">${b.note || ''}</div></td>
                        <td class="p-3">${locParts.length ? locParts.join(' • ') : '<span class="text-slate-400">-</span>'}</td>
                        <td class="p-3 text-right font-semibold">${skuCountByBin[b.id] || 0}</td>
                        <td class="p-3 text-right font-bold text-emerald-700">${stored.toLocaleString()}</td>
                        <td class="p-3 text-right">${cap > 0 ? `${cap} (${pct}%)` : 'Unlimited'}</td>
                        <td class="p-3 text-right whitespace-nowrap space-x-1">
                          <button type="button" data-pr-bin="${b.id}" class="px-2 py-1 bg-slate-800 text-white rounded text-[11px]" title="Print Bin Barcode"><i class="fa-solid fa-barcode"></i></button>
                          ${canMod() ? `<button type="button" data-ed-bin="${b.id}" class="text-blue-600 font-semibold px-1">Edit</button><button type="button" data-dl-bin="${b.id}" class="text-rose-600 px-1">Delete</button>` : ''}
                        </td>
                      </tr>`;
                  }).join('')}
            </tbody>
          </table>
        </div>`;

      document.getElementById('wms-add-bin').onclick = () => openBinModal(null, wh);
      document.getElementById('wms-exp-bins').onclick = () => ExcelTool.exportJSON(list.map(b => ({ Code: b.code, Warehouse: wh.name, Zone: b.zone, Rack: b.rack, Shelf: b.shelf, Bin: b.bin, StoredQty: qtyByBin[b.id] || 0, Capacity: b.capacity || 0, Note: b.note || '' })), `WMS_Bins_${wh.code || wh.id}_${Utils.today()}.xlsx`, 'Bins');
      panel.querySelectorAll('[data-pr-bin]').forEach(btn => btn.onclick = () => WMSEngine.printBinLabel(whBins.find(x => x.id === btn.dataset.prBin), settings.companyName || 'SmartBiz ERP'));
      panel.querySelectorAll('[data-ed-bin]').forEach(btn => btn.onclick = () => openBinModal(whBins.find(x => x.id === btn.dataset.edBin), wh));
      panel.querySelectorAll('[data-dl-bin]').forEach(btn => btn.onclick = async () => {
        const b = whBins.find(x => x.id === btn.dataset.dlBin);
        if (!b || !confirm(`Delete Bin ${b.code}?`)) return;
        await DB.remove('warehouseBins', b.id);
        Utils.toast(`Deleted bin ${b.code}`);
        refresh();
      });
      panel.querySelectorAll('[data-insp-bin]').forEach(tr => tr.onclick = (e) => {
        if (e.target.closest('button')) return;
        const b = whBins.find(x => x.id === tr.dataset.inspBin);
        if (!b) return;
        const inside = physicalItems
          .map(p => ({ p, qty: WMSEngine.getProductBinQty(p, wh.id, b.id) }))
          .filter(x => x.qty > 0);
        const locSummary = [b.zone && `Zone: ${b.zone}`, b.rack && `Rack: ${b.rack}`, b.shelf && `Shelf: ${b.shelf}`, b.bin && `Bin: ${b.bin}`].filter(Boolean).join(' • ');
        Utils.openModal(`Bin Contents — ${b.code} (${wh.name})`, `
          <div class="space-y-3 text-xs">
            <div class="p-3 bg-indigo-50 rounded-xl border border-indigo-200 flex justify-between">
              <div><strong class="font-mono text-sm text-indigo-900">${b.code}</strong>${locSummary ? `<div class="text-slate-600">${locSummary}</div>` : ''}</div>
              <div class="text-right font-extrabold text-indigo-700 text-base">${inside.reduce((a, x) => a + x.qty, 0)} pcs</div>
            </div>
            <div class="border rounded-xl overflow-x-auto">
              <table class="w-full text-xs text-left">
                <thead class="bg-slate-50 border-b"><tr><th class="p-2">SKU</th><th class="p-2">Product / Part</th><th class="p-2 text-right">Qty in Bin</th></tr></thead>
                <tbody class="divide-y">
                  ${!inside.length ? '<tr><td colspan="3" class="p-6 text-center text-slate-400">This bin is currently empty.</td></tr>' :
                    inside.map(x => `<tr><td class="p-2 font-mono">${x.p.sku}</td><td class="p-2 font-semibold">${x.p.name}</td><td class="p-2 text-right font-bold text-emerald-700">${x.qty} ${x.p.unit || ''}</td></tr>`).join('')}
                </tbody>
              </table>
            </div>
          </div>`, 'md');
      });
    } else if (activeTab === 'locator') {
      const list = physicalItems.filter(p => {
        const oh = Number(p.stock?.[wh.id] || 0);
        if (oh <= 0 && !q) return false;
        const bd = WMSEngine.getProductBinBreakdown(p, wh.id, whBins);
        const binText = bd.entries.map(e => e.binCode).join(' ');
        return !q || `${p.sku} ${p.barcode || ''} ${p.name} ${binText}`.toLowerCase().includes(q);
      });

      panel.innerHTML = `
        <div class="card overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr><th class="p-3">Product / Part / SKU</th><th class="p-3 text-right">On-Hand (${wh.code || wh.name})</th><th class="p-3">Shelf / Bin Locations</th><th class="p-3 text-right">Unassigned</th><th class="p-3 text-right">Action</th></tr>
              </thead>
              <tbody id="wms-loc-tbody" class="divide-y"></tbody>
            </table>
          </div>
          <div id="wms-loc-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
        </div>`;

      const tbody = document.getElementById('wms-loc-tbody');
      const pager = document.getElementById('wms-loc-pager');
      const res = Utils.paginateTable({
        rows: list,
        page: curPage,
        pageSize: 50,
        tbodyEl: tbody,
        pagerEl: pager,
        renderRow: (p) => {
          const bd = WMSEngine.getProductBinBreakdown(p, wh.id, whBins);
          return `
            <tr class="hover:bg-slate-50">
              <td class="p-3"><div class="font-bold text-slate-800">${p.name}</div><div class="font-mono text-[10px] text-slate-400">${p.sku}</div></td>
              <td class="p-3 text-right font-extrabold text-slate-900">${bd.onHand} ${p.unit || ''}</td>
              <td class="p-3">
                ${bd.entries.length
                  ? `<div class="flex flex-wrap gap-1">${bd.entries.map(e => `<span class="badge bg-indigo-50 text-indigo-800 border border-indigo-200 font-mono">${e.binCode}: <strong class="ml-1">${e.qty}</strong></span>`).join('')}</div>`
                  : `<span class="text-slate-400 italic">Not assigned to bin</span>`}
              </td>
              <td class="p-3 text-right font-bold ${bd.unassignedQty > 0 ? 'text-amber-600' : 'text-slate-300'}">${bd.unassignedQty}</td>
              <td class="p-3 text-right">
                <button type="button" data-loc-mv="${p.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-arrows-left-right text-blue-600"></i> Assign / Move</button>
              </td>
            </tr>`;
        },
        emptyHtml: `<tr><td colspan="5" class="p-8 text-center text-slate-400">No stocked items match your search in ${wh.name}.</td></tr>`,
        onPageChange: (nextPg) => { curPage = nextPg; refresh(); }
      });
      curPage = res.page;

      tbody.querySelectorAll('[data-loc-mv]').forEach(btn => {
        btn.onclick = () => openMoveModal(wh, physicalItems, whBins, btn.dataset.locMv);
      });
    } else if (activeTab === 'daily') {
      const filtered = whLogs.filter(l => {
        if (selectedDate && l.date !== selectedDate) return false;
        if (logTypeFilter && l.type !== logTypeFilter) return false;
        return !q || `${l.logNo} ${l.productName} ${l.sku} ${l.refDocNo} ${l.fromBinCode} ${l.toBinCode} ${l.operatorName}`.toLowerCase().includes(q);
      }).slice().reverse();

      panel.innerHTML = `
        <div class="flex flex-wrap justify-between items-center gap-2 mb-3">
          <div class="flex flex-wrap gap-2 items-center">
            <select id="wms-log-type" class="input-field w-32 text-xs">
              <option value="">All Types</option>
              <option value="IN" ${logTypeFilter === 'IN' ? 'selected' : ''}>IN (Receive)</option>
              <option value="OUT" ${logTypeFilter === 'OUT' ? 'selected' : ''}>OUT (Dispatch)</option>
              <option value="MOVE" ${logTypeFilter === 'MOVE' ? 'selected' : ''}>MOVE (Bin)</option>
            </select>
            <button type="button" id="wms-log-all-dates" class="btn-secondary text-xs">${selectedDate ? `Showing ${selectedDate} (Show All)` : 'Showing All Dates'}</button>
          </div>
          <button type="button" id="wms-exp-logs" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Log</button>
        </div>

        <div class="card overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr><th class="p-3">Log No / Date</th><th class="p-3">Type</th><th class="p-3">Product / SKU</th><th class="p-3">Bin Route</th><th class="p-3 text-right">Qty</th><th class="p-3">Ref / Operator</th></tr>
              </thead>
              <tbody id="wms-log-tbody" class="divide-y"></tbody>
            </table>
          </div>
          <div id="wms-log-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
        </div>`;

      const tbody = document.getElementById('wms-log-tbody');
      const pager = document.getElementById('wms-log-pager');
      const res = Utils.paginateTable({
        rows: filtered,
        page: curPage,
        pageSize: 50,
        tbodyEl: tbody,
        pagerEl: pager,
        renderRow: (l) => {
          const tCls = l.type === 'IN' ? 'bg-emerald-100 text-emerald-700' : l.type === 'OUT' ? 'bg-rose-100 text-rose-700' : 'bg-indigo-100 text-indigo-700';
          return `
            <tr class="hover:bg-slate-50">
              <td class="p-3"><div class="font-mono font-bold text-slate-800">${l.logNo}</div><div class="text-[10px] text-slate-400">${l.date} ${(l.timestamp || '').slice(11, 16)}</div></td>
              <td class="p-3"><span class="badge ${tCls}">${l.type}</span></td>
              <td class="p-3"><div class="font-semibold">${l.productName}</div><div class="font-mono text-[10px] text-slate-400">${l.sku || ''}</div></td>
              <td class="p-3 font-mono text-[11px]">${l.fromBinCode || '-'} → ${l.toBinCode || '-'}</td>
              <td class="p-3 text-right font-extrabold ${l.type === 'IN' ? 'text-emerald-600' : l.type === 'OUT' ? 'text-rose-600' : 'text-indigo-700'}">${l.type === 'IN' ? '+' : l.type === 'OUT' ? '-' : ''}${l.qty}</td>
              <td class="p-3"><div class="font-mono text-[11px] font-semibold">${l.refDocNo || l.refType}</div><div class="text-[10px] text-slate-400">${l.operatorName || '-'} ${l.note ? '• ' + l.note : ''}</div></td>
            </tr>`;
        },
        emptyHtml: `<tr><td colspan="6" class="p-8 text-center text-slate-400">No warehouse movements found for this filter.</td></tr>`,
        onPageChange: (nextPg) => { curPage = nextPg; refresh(); }
      });
      curPage = res.page;

      document.getElementById('wms-log-type').onchange = (e) => { logTypeFilter = e.target.value; curPage = 1; refresh(); };
      document.getElementById('wms-log-all-dates').onclick = () => {
        selectedDate = selectedDate ? '' : Utils.today();
        document.getElementById('wms-date').value = selectedDate;
        curPage = 1;
        refresh();
      };
      document.getElementById('wms-exp-logs').onclick = () => ExcelTool.exportJSON(filtered, `WMS_Logs_${wh.code || wh.id}_${selectedDate || 'ALL'}.xlsx`, 'WMS_Logs');
    }

    Utils.enableTableSort?.(panel);
  };

  const openBinModal = (existing, wh) => {
    const b = existing || { zone: '', rack: '', shelf: '', bin: '', code: '', capacity: '', note: '' };
    Utils.openModal(existing ? `Edit Bin — ${b.code}` : `Add Shelf / Bin in ${wh.name}`, `
      <form id="f-wms-bin" class="space-y-3 text-xs">
        <div class="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
          <div><label class="font-semibold block mb-0.5">Zone</label><input id="wb-z" class="input-field uppercase" value="${b.zone || ''}" placeholder="Zone" /></div>
          <div><label class="font-semibold block mb-0.5">Rack</label><input id="wb-r" class="input-field uppercase" value="${b.rack || ''}" placeholder="Rack" /></div>
          <div><label class="font-semibold block mb-0.5">Shelf</label><input id="wb-s" class="input-field uppercase" value="${b.shelf || ''}" placeholder="Shelf" /></div>
          <div><label class="font-semibold block mb-0.5">Bin</label><input id="wb-b" class="input-field uppercase" value="${b.bin || ''}" placeholder="Bin" /></div>
        </div>
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-semibold block mb-0.5">Custom Bin Code (Auto if blank)</label><input id="wb-code" class="input-field font-mono uppercase" value="${b.code || ''}" placeholder="Auto from filled fields" /></div>
          <div><label class="font-semibold block mb-0.5">Max Capacity (Blank = Unlimited)</label><input id="wb-cap" type="number" min="0" class="input-field" value="${Number(b.capacity) > 0 ? b.capacity : ''}" placeholder="Unlimited" /></div>
        </div>
        <div><label class="font-semibold block mb-0.5">Note / Storage Type</label><input id="wb-note" class="input-field" value="${b.note || ''}" placeholder="Storage note..." /></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Save Shelf / Bin</button>
        </div>
      </form>`, 'md');

    document.getElementById('f-wms-bin').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const zVal = document.getElementById('wb-z').value.trim().toUpperCase();
        const rVal = document.getElementById('wb-r').value.trim().toUpperCase();
        const sVal = document.getElementById('wb-s').value.trim().toUpperCase();
        const bVal = document.getElementById('wb-b').value.trim().toUpperCase();
        const customCode = document.getElementById('wb-code').value.trim().toUpperCase();
        const finalCode = customCode || [zVal, rVal, sVal, bVal].filter(Boolean).join('-');
        if (!finalCode) return Utils.toast('Enter at least one location field or Bin Code', 'error');

        await WMSEngine.saveBin({
          ...(existing || {}),
          warehouseId: wh.id,
          warehouseName: wh.name,
          zone: zVal,
          rack: rVal,
          shelf: sVal,
          bin: bVal,
          code: finalCode,
          capacity: Number(document.getElementById('wb-cap').value || 0),
          note: document.getElementById('wb-note').value.trim()
        });
        Utils.closeModal();
        Utils.toast('Shelf / Bin saved!');
        refresh();
      } catch (err) { Utils.toast(err.message, 'error'); }
    };
  };

  // Mandatory BOM -> Component Parts explosion on GRN Receive & Put-away
  const openReceivePOModal = (po, wh, products, whBins) => {
    if (!po) return;
    const binOpts = `<option value="">-- General / No Bin --</option>` + whBins.map(b => `<option value="${b.id}">${b.code}</option>`).join('');

    const expandedRecRows = [];
    (po.items || []).forEach((it, idx) => {
      const rem = Math.max(0, Number(it.qty || 0) - Number(it.receivedQty ?? it.qty ?? 0));
      const prod = products.find(p => p.id === it.productId);
      if (prod?.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
        prod.bom.forEach(comp => {
          const raw = products.find(x => x.id === comp.productId);
          const partRem = +(Number(comp.qty || 1) * rem).toFixed(4);
          expandedRecRows.push({
            lineIndex: idx,
            componentProductId: comp.productId,
            compQtyPerSet: Number(comp.qty || 1),
            sku: raw?.sku || '',
            name: raw?.name || comp.productId,
            fromBomName: `${it.name} (${rem} set)`,
            rem: partRem
          });
        });
      } else {
        expandedRecRows.push({
          lineIndex: idx,
          componentProductId: '',
          compQtyPerSet: 1,
          sku: it.sku || prod?.sku || '',
          name: it.name || prod?.name || '',
          fromBomName: '',
          rem
        });
      }
    });

    Utils.openModal(`WMS Receive & Put-away — ${po.poNo}`, `
      <form id="f-wms-rec" class="space-y-3 text-xs" novalidate>
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-2.5 items-end">
          <div><label class="font-semibold block mb-0.5">Receive Date</label><input id="wr-date" type="date" class="input-field" value="${selectedDate || Utils.today()}" /></div>
          <div><label class="font-semibold block mb-0.5">Supplier</label><input class="input-field bg-slate-50" value="${po.supplierName}" readonly /></div>
          <div><button type="button" id="wr-scan" class="btn-secondary text-xs w-full justify-center text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan Item (+1)</button></div>
        </div>
        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product / Component Part</th><th class="p-2 text-right">Left</th><th class="p-2 w-24 text-center">Recv Qty</th><th class="p-2">Put-away Shelf / Bin</th></tr></thead>
            <tbody class="divide-y">
              ${expandedRecRows.map((row, rIdx) => `
                <tr class="${row.rem === 0 ? 'opacity-45' : ''}">
                  <td class="p-2">
                    <div class="font-semibold">${row.name}${row.sku ? ` <span class="font-mono text-[10px] text-slate-400">(${row.sku})</span>` : ''}</div>
                    ${row.fromBomName ? `<div class="text-[10px] text-purple-700 font-semibold"><i class="fa-solid fa-layer-group mr-1"></i>Exploded from BOM: ${row.fromBomName}</div>` : ''}
                  </td>
                  <td class="p-2 text-right font-bold text-amber-700">${row.rem}</td>
                  <td class="p-2"><input type="number" min="0" max="${row.rem}" step="any" value="${row.rem}" data-wr-ridx="${rIdx}" class="input-field line-qty-input text-xs py-1 mx-auto" ${row.rem === 0 ? 'disabled' : ''}></td>
                  <td class="p-2"><select data-wrb="${rIdx}" class="input-field text-xs py-1" ${row.rem === 0 ? 'disabled' : ''}>${binOpts}</select></td>
                </tr>`).join('')}
            </tbody>
          </table>
        </div>
        <div><label class="font-semibold block mb-0.5">Put-away / Inspection Note</label><input id="wr-note" class="input-field" placeholder="Received in good condition..." /></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Confirm Receive &amp; Put-away</button>
        </div>
      </form>`, 'xl');

    document.getElementById('wr-scan').onclick = () => runScan((code) => {
      const q = String(code || '').trim().toLowerCase();
      const hitProd = products.find(p => String(p.barcode || '').toLowerCase() === q || String(p.sku || '').toLowerCase() === q);
      const rIdx = expandedRecRows.findIndex(row =>
        (hitProd && (row.componentProductId === hitProd.id || po.items[row.lineIndex]?.productId === hitProd.id)) ||
        String(row.name || '').toLowerCase() === q
      );
      if (rIdx < 0) return Utils.toast(`Item not in ${po.poNo}: ${code}`, 'error');
      const inp = document.querySelector(`[data-wr-ridx="${rIdx}"]`);
      if (!inp || inp.disabled) return Utils.toast('Already fully received', 'info');
      inp.value = Math.min(Number(inp.max || 0), Number(inp.value || 0) + 1);
      Utils.toast(`${expandedRecRows[rIdx].name}: Qty = ${inp.value}`);
    });

    document.getElementById('f-wms-rec').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const lines = [];
        document.querySelectorAll('[data-wr-ridx]').forEach(el => {
          const rIdx = Number(el.dataset.wrRidx);
          const row = expandedRecRows[rIdx];
          const qty = Number(el.value || 0);
          const binId = document.querySelector(`[data-wrb="${rIdx}"]`)?.value || '';
          if (row && qty > 0) {
            lines.push({
              lineIndex: row.lineIndex,
              componentProductId: row.componentProductId || '',
              compQtyPerSet: row.compQtyPerSet || 1,
              qty,
              binId
            });
          }
        });
        const res = await WMSEngine.receiveFromPO({
          poId: po.id,
          warehouseId: wh.id,
          date: document.getElementById('wr-date').value || Utils.today(),
          note: document.getElementById('wr-note').value,
          lines
        });
        Utils.closeModal();
        Utils.toast(`Received ${res.grnNo} into ${wh.name} & updated PO!`);
        await window.ERP?.refreshWmsBadges?.();
        refresh();
      } catch (err) { Utils.toast(err.message, 'error'); }
    };
  };

  // Mandatory BOM -> Component Parts explosion on SO Outbound Pick & Dispatch
  const openDispatchSOModal = (sale, pickObj, wh, products, whBins) => {
    if (!sale) return;
    const pickNoLabel = pickObj?.pickNo || sale.picklistNo || 'None';

    const expandedDispRows = [];
    (sale.items || []).forEach((it, idx) => {
      if (String(it.warehouseId || sale.warehouseId) !== String(wh.id)) return;
      const rem = Math.max(0, Number(it.qty || 0) - Number(it.deliveredQty ?? it.qty ?? 0));
      const prod = products.find(p => p.id === it.productId);
      if (prod?.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
        prod.bom.forEach(comp => {
          const raw = products.find(x => x.id === comp.productId);
          const partRem = +(Number(comp.qty || 1) * rem).toFixed(4);
          expandedDispRows.push({
            lineIndex: idx,
            componentProductId: comp.productId,
            compQtyPerSet: Number(comp.qty || 1),
            prodObj: raw,
            sku: raw?.sku || '',
            name: raw?.name || comp.productId,
            fromBomName: `${it.name} (${rem} set)`,
            rem: partRem
          });
        });
      } else {
        expandedDispRows.push({
          lineIndex: idx,
          componentProductId: '',
          compQtyPerSet: 1,
          prodObj: prod,
          sku: it.sku || prod?.sku || '',
          name: it.name || prod?.name || '',
          fromBomName: '',
          rem
        });
      }
    });

    Utils.openModal(`WMS Pick & Dispatch — ${sale.invoiceNo} (Picklist: ${pickNoLabel})`, `
      <form id="f-wms-disp" class="space-y-3 text-xs" novalidate>
        <div class="p-2.5 rounded-xl bg-purple-50 border border-purple-200 flex flex-wrap justify-between items-center gap-2">
          <div><strong>Invoice No:</strong> <span class="font-mono">${sale.invoiceNo}</span> • <strong>Customer:</strong> ${sale.customerName}</div>
          <div><strong>Picklist No:</strong> <span class="badge bg-purple-600 text-white font-mono">${pickNoLabel}</span></div>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-4 gap-2.5 items-end">
          <div><label class="font-semibold block mb-0.5">Dispatch Date</label><input id="wd-date" type="date" class="input-field" value="${selectedDate || Utils.today()}" /></div>
          <div><label class="font-semibold block mb-0.5">Driver / Courier</label><input id="wd-drv" class="input-field" placeholder="Driver name..." /></div>
          <div><label class="font-semibold block mb-0.5">Method</label><input id="wd-meth" class="input-field" value="${sale.deliveryMethod || 'Company Delivery Van'}" /></div>
          <div><button type="button" id="wd-scan" class="btn-secondary text-xs w-full justify-center text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan Pick (+1)</button></div>
        </div>
        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product / Component Part</th><th class="p-2 text-right">Left</th><th class="p-2 w-24 text-center">Dispatch Qty</th><th class="p-2">Pick From Shelf / Bin</th></tr></thead>
            <tbody class="divide-y">
              ${expandedDispRows.map((row, rIdx) => {
                const bd = WMSEngine.getProductBinBreakdown(row.prodObj, wh.id, whBins);
                const targetPid = row.componentProductId || sale.items[row.lineIndex]?.productId;
                const pkItem = pickObj?.items?.find(x => x.productId === targetPid);
                const opts = [
                  ...bd.entries.map(e => `<option value="${e.binId}" ${pkItem?.binCode === e.binCode ? 'selected' : ''}>${e.binCode} (Have: ${e.qty})</option>`),
                  `<option value="">General / Unassigned (OH: ${bd.onHand})</option>`
                ].join('');
                return `<tr class="${row.rem === 0 ? 'opacity-45' : ''}">
                  <td class="p-2">
                    <div class="font-semibold">${row.name}${row.sku ? ` <span class="font-mono text-[10px] text-slate-400">(${row.sku})</span>` : ''}</div>
                    ${row.fromBomName ? `<div class="text-[10px] text-purple-700 font-semibold"><i class="fa-solid fa-layer-group mr-1"></i>BOM Component: ${row.fromBomName}</div>` : ''}
                  </td>
                  <td class="p-2 text-right font-bold text-rose-600">${row.rem}</td>
                  <td class="p-2"><input type="number" min="0" max="${row.rem}" step="any" value="${row.rem}" data-wd-ridx="${rIdx}" class="input-field line-qty-input text-xs py-1 mx-auto" ${row.rem === 0 ? 'disabled' : ''}></td>
                  <td class="p-2"><select data-wdb="${rIdx}" class="input-field text-xs py-1" ${row.rem === 0 ? 'disabled' : ''}>${opts}</select></td>
                </tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>
        <div><label class="font-semibold block mb-0.5">Dispatch Note</label><input id="wd-note" class="input-field" placeholder="Dispatched via WMS..." /></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Confirm Dispatch &amp; Delivery Doc</button>
        </div>
      </form>`, 'xl');

    document.getElementById('wd-scan').onclick = () => runScan((code) => {
      const q = String(code || '').trim().toLowerCase();
      const hitProd = products.find(p => String(p.barcode || '').toLowerCase() === q || String(p.sku || '').toLowerCase() === q);
      const rIdx = expandedDispRows.findIndex(row =>
        (hitProd && (row.componentProductId === hitProd.id || sale.items[row.lineIndex]?.productId === hitProd.id)) ||
        String(row.name || '').toLowerCase() === q
      );
      if (rIdx < 0) return Utils.toast(`Item not in ${sale.invoiceNo}: ${code}`, 'error');
      const inp = document.querySelector(`[data-wd-ridx="${rIdx}"]`);
      if (!inp || inp.disabled) return Utils.toast('Already dispatched', 'info');
      inp.value = Math.min(Number(inp.max || 0), Number(inp.value || 0) + 1);
      Utils.toast(`${expandedDispRows[rIdx].name}: Qty = ${inp.value}`);
    });

    document.getElementById('f-wms-disp').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const lines = [];
        document.querySelectorAll('[data-wd-ridx]').forEach(el => {
          const rIdx = Number(el.dataset.wdRidx);
          const row = expandedDispRows[rIdx];
          const qty = Number(el.value || 0);
          const binId = document.querySelector(`[data-wdb="${rIdx}"]`)?.value || '';
          if (row && qty > 0) {
            lines.push({
              lineIndex: row.lineIndex,
              componentProductId: row.componentProductId || '',
              compQtyPerSet: row.compQtyPerSet || 1,
              qty,
              binId
            });
          }
        });
        const res = await WMSEngine.dispatchForSO({
          saleId: sale.id,
          warehouseId: wh.id,
          date: document.getElementById('wd-date').value || Utils.today(),
          driverName: document.getElementById('wd-drv').value,
          method: document.getElementById('wd-meth').value,
          note: document.getElementById('wd-note').value,
          lines
        });
        Utils.closeModal();
        Utils.toast(`Dispatched ${res.delivery.deliveryNo} & updated ${sale.invoiceNo}!`);
        await window.ERP?.refreshWmsBadges?.();
        refresh();
      } catch (err) { Utils.toast(err.message, 'error'); }
    };
  };

  /* =========================================================
     MULTI-ITEM DIRECT RECEIVE (IN) & DIRECT DISPATCH (OUT)
     Physical Products + Parts Only (Excludes BOM) + Blank Keyword Picker
     ========================================================= */
  const openDirectModal = (type, wh, physProducts, whBins) => {
    const isIn = type === 'IN';
    const activeProds = physProducts.filter(p => p.active !== false && !p.inactive);
    const pickerProducts = activeProds.length ? activeProds : physProducts;
    const defaultBinOpts = `<option value="">-- General / No Bin --</option>` + whBins.map(b => `<option value="${b.id}">${b.code}</option>`).join('');
    const lines = [{ productId: '', qty: '', binId: '' }];
    let wdiPickers = [];

    const cleanupPickers = () => {
      wdiPickers.forEach(pk => pk?.destroy?.());
      wdiPickers = [];
    };

    Utils.openModal(
      isIn ? `Multi-Item Direct Receive (IN) — ${wh.name}` : `Multi-Item Direct Dispatch (OUT) — ${wh.name}`,
      `
      <form id="f-wms-dir" class="space-y-3 text-xs" novalidate>
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
          <div>
            <label class="font-semibold block mb-0.5">Date</label>
            <input id="wdi-date" type="date" class="input-field" value="${selectedDate || Utils.today()}" required />
          </div>
          <div>
            <label class="font-semibold block mb-0.5">Reference Doc (Optional)</label>
            <input id="wdi-ref" class="input-field font-mono" placeholder="Auto-generated if blank" />
          </div>
          <div>
            <label class="font-semibold block mb-0.5">Remark / Reason</label>
            <input id="wdi-note" class="input-field" placeholder="Notes..." />
          </div>
        </div>

        <div id="wdi-alert" class="hidden p-2.5 rounded-lg bg-rose-50 border border-rose-300 text-rose-700 text-xs font-semibold"></div>

        <div class="border border-slate-200 rounded-xl overflow-hidden bg-white">
          <div class="overflow-x-auto max-h-64">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600 text-[11px]">
                <tr>
                  <th class="p-2 min-w-[230px]">Product / Part (Type keyword to shortlist)</th>
                  <th class="p-2 text-center w-20">OH (${wh.code || wh.name})</th>
                  <th class="p-2 text-center w-24">Qty *</th>
                  <th class="p-2 min-w-[165px]">${isIn ? 'Put-away Bin' : 'Pick From Bin'}</th>
                  <th class="p-2 w-9"></th>
                </tr>
              </thead>
              <tbody id="wdi-lines-body" class="divide-y divide-slate-100"></tbody>
            </table>
          </div>
          <div class="px-2.5 py-1.5 bg-slate-50 border-t flex flex-wrap justify-between items-center gap-2">
            <div class="flex gap-2">
              <button type="button" id="wdi-add-ln" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Item</button>
              <button type="button" id="wdi-scan-ln" class="btn-secondary text-xs py-1 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan Product</button>
            </div>
            <span class="text-[10px] text-slate-400">Type SKU or Product Name in Product box to filter shortlist</span>
          </div>
        </div>

        <div class="flex justify-between items-center pt-2 border-t">
          <div id="wdi-sum" class="text-xs font-bold ${isIn ? 'text-emerald-700' : 'text-amber-700'}"></div>
          <div class="flex gap-2">
            <button type="button" id="wdi-cancel-btn" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" id="wdi-submit-btn" class="btn-primary ${isIn ? 'bg-emerald-600 hover:bg-emerald-700' : 'bg-amber-600 hover:bg-amber-700'}">
              <i class="fa-solid fa-check"></i> Confirm ${type}
            </button>
          </div>
        </div>
      </form>`,
      'lg'
    );

    const buildBinSelectHtml = (prod, selectedBinId) => {
      if (isIn || !prod) return defaultBinOpts;
      const bd = WMSEngine.getProductBinBreakdown(prod, wh.id, whBins);
      const binChoices = bd.entries.map(e =>
        `<option value="${e.binId}" ${e.binId === selectedBinId ? 'selected' : ''}>${e.binCode} (Have: ${e.qty})</option>`
      );
      const otherBins = whBins
        .filter(b => !bd.entries.some(e => e.binId === b.id))
        .map(b => `<option value="${b.id}" ${b.id === selectedBinId ? 'selected' : ''}>${b.code} (0)</option>`);
      return [
        ...binChoices,
        `<option value="" ${!selectedBinId ? 'selected' : ''}>-- General / Unassigned (${bd.unassignedQty}) --</option>`,
        ...otherBins
      ].join('');
    };

    const updateSummaryAndValidation = () => {
      const usage = {};
      const errs = [];
      let activeLines = 0;
      let totalQty = 0;

      lines.forEach((l, idx) => {
        const ohCell = document.getElementById(`wdi-oh-${idx}`);
        if (!l.productId) {
          if (ohCell) {
            ohCell.textContent = '-';
            ohCell.className = 'p-2 text-center font-bold text-slate-400';
          }
          return;
        }
        const prod = physProducts.find(p => p.id === l.productId);
        const oh = Number(prod?.stock?.[wh.id] || 0);
        const qVal = Math.max(0, Number(l.qty) || 0);
        activeLines++;
        totalQty += qVal;
        usage[l.productId] = (usage[l.productId] || 0) + qVal;

        const isShort = !isIn && usage[l.productId] > oh;
        if (ohCell) {
          ohCell.textContent = oh;
          ohCell.className = `p-2 text-center font-bold ${isShort ? 'text-rose-600' : 'text-slate-700'}`;
        }
        if (isShort) {
          errs.push(`"${prod?.name}" exceeds On-Hand in ${wh.name} (Need ${usage[l.productId]}, Have ${oh})`);
        }
      });

      const alertEl = document.getElementById('wdi-alert');
      if (alertEl) {
        if (errs.length) {
          alertEl.classList.remove('hidden');
          alertEl.innerHTML = errs.map(e => `• ${e}`).join('<br/>');
        } else {
          alertEl.classList.add('hidden');
        }
      }

      const sumEl = document.getElementById('wdi-sum');
      if (sumEl) {
        sumEl.textContent = `${activeLines} item(s) • Total ${isIn ? 'Receive' : 'Dispatch'} Qty: ${totalQty}`;
      }
      return errs;
    };

    const renderLines = () => {
      cleanupPickers();
      const tbody = document.getElementById('wdi-lines-body');
      tbody.innerHTML = !lines.length
        ? `<tr><td colspan="5" class="p-4 text-center text-slate-400">Click "+ Add Item" or "Scan Product" below.</td></tr>`
        : lines.map((l, idx) => {
            const prod = l.productId ? physProducts.find(p => p.id === l.productId) : null;
            return `
              <tr>
                <td class="p-1.5"><div id="wdi-pp-${idx}"></div></td>
                <td id="wdi-oh-${idx}" class="p-2 text-center font-bold text-slate-400">-</td>
                <td class="p-1.5"><input type="number" min="1" step="any" data-wdiq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto text-center" value="${l.qty}" placeholder="Qty" /></td>
                <td class="p-1.5"><select data-wdib="${idx}" class="input-field text-xs py-1">${buildBinSelectHtml(prod, l.binId)}</select></td>
                <td class="p-1.5 text-center"><button type="button" data-wdirm="${idx}" class="text-rose-500 hover:text-rose-700 p-1"><i class="fa-solid fa-trash"></i></button></td>
              </tr>`;
          }).join('');

      lines.forEach((l, idx) => {
        const pk = Utils.mountProductPicker(document.getElementById(`wdi-pp-${idx}`), {
          products: pickerProducts,
          selectedId: l.productId || '',
          placeholder: 'Type SKU, Name, Barcode...',
          metaFn: (p) => `${p.sku || '-'} • OH (${wh.code || wh.name}): ${Number(p.stock?.[wh.id] || 0)}`,
          onSelect: (p) => {
            lines[idx].productId = p?.id || '';
            if (!isIn && p) {
              const bd = WMSEngine.getProductBinBreakdown(p, wh.id, whBins);
              lines[idx].binId = bd.entries[0]?.binId || '';
            } else if (!p) {
              lines[idx].binId = '';
            }
            renderLines();
          }
        });
        wdiPickers.push(pk);
      });

      tbody.querySelectorAll('[data-wdiq]').forEach(el => {
        el.oninput = () => {
          lines[Number(el.dataset.wdiq)].qty = el.value === '' ? '' : Math.max(0, Number(el.value) || 0);
          updateSummaryAndValidation();
        };
      });
      tbody.querySelectorAll('[data-wdib]').forEach(el => {
        el.onchange = () => {
          lines[Number(el.dataset.wdib)].binId = el.value;
        };
      });
      tbody.querySelectorAll('[data-wdirm]').forEach(el => {
        el.onclick = () => {
          lines.splice(Number(el.dataset.wdirm), 1);
          renderLines();
        };
      });

      updateSummaryAndValidation();
    };

    renderLines();

    document.getElementById('wdi-add-ln').onclick = () => {
      lines.push({ productId: '', qty: '', binId: '' });
      renderLines();
      wdiPickers[wdiPickers.length - 1]?.focus?.();
    };

    document.getElementById('wdi-scan-ln').onclick = () => runScan((code) => {
      const hit = findProdByCode(pickerProducts, code);
      if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');
      const existingLine = lines.find(l => l.productId === hit.id);
      if (existingLine) {
        existingLine.qty = Number(existingLine.qty || 0) + 1;
        Utils.toast(`+1 Qty: ${hit.name} (Total: ${existingLine.qty})`);
      } else {
        const bd = !isIn ? WMSEngine.getProductBinBreakdown(hit, wh.id, whBins) : null;
        const defaultBin = bd?.entries?.[0]?.binId || '';
        const blankIdx = lines.findIndex(l => !l.productId);
        const newLine = { productId: hit.id, qty: 1, binId: defaultBin };
        if (blankIdx >= 0) lines[blankIdx] = newLine;
        else lines.push(newLine);
        Utils.toast(`Added: ${hit.name}`);
      }
      renderLines();
    });

    document.getElementById('wdi-cancel-btn').onclick = () => {
      cleanupPickers();
      window.ERP.closeModal();
    };

    document.getElementById('f-wms-dir').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('wdi-submit-btn');
      try {
        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Select at least one product with qty greater than 0', 'error');
        const errs = updateSummaryAndValidation();
        if (errs.length) return Utils.toast(errs[0], 'error');

        const dateVal = document.getElementById('wdi-date').value || Utils.today();
        const refVal = document.getElementById('wdi-ref').value.trim() || Utils.genDocNo(isIn ? 'DIR-IN' : 'DIR-OUT');
        const noteVal = document.getElementById('wdi-note').value.trim();

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Processing...`;

        let lastLog = null;
        for (const l of validLines) {
          lastLog = await WMSEngine.directInOut({
            type,
            warehouseId: wh.id,
            date: dateVal,
            productId: l.productId,
            qty: Number(l.qty || 0),
            binId: l.binId || '',
            refDocNo: refVal,
            note: noteVal
          });
        }

        cleanupPickers();
        Utils.closeModal();
        Utils.toast(
          validLines.length === 1
            ? `Recorded ${lastLog?.logNo || refVal} (${type})!`
            : `Recorded ${validLines.length} items under ${refVal} (${type})!`
        );
        await window.ERP?.refreshWmsBadges?.();
        refresh();
      } catch (err) {
        btn.disabled = false;
        btn.innerHTML = `<i class="fa-solid fa-check"></i> Confirm ${type}`;
        Utils.toast(err.message, 'error');
      }
    };
  };

  const openMoveModal = (wh, physProducts, whBins, preProdId = '') => {
    if (!whBins.length) return Utils.toast('Create at least one Shelf/Bin first in the Sub-Locations tab.', 'error');
    const stockedProds = physProducts.filter(p => Number(p.stock?.[wh.id] || 0) > 0);
    if (!stockedProds.length) return Utils.toast(`No stocked products in ${wh.name}`, 'error');
    let selectedMoveProdId = preProdId || '';
    let movePicker = null;

    Utils.openModal(`Bin-to-Bin Relocation — ${wh.name}`, `
      <form id="f-wms-mv" class="space-y-3 text-xs">
        <div>
          <label class="font-semibold block mb-0.5">Product / Part (Type keyword to shortlist) *</label>
          <div id="wmv-prod-picker"></div>
        </div>
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-semibold block mb-0.5">From Source</label><select id="wmv-from" class="input-field"></select></div>
          <div><label class="font-semibold block mb-0.5">To Target Bin *</label><select id="wmv-to" class="input-field">${whBins.map(b => `<option value="${b.id}">${b.code}</option>`).join('')}</select></div>
        </div>
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-semibold block mb-0.5">Move Qty *</label><input id="wmv-qty" type="number" min="1" value="" placeholder="Qty" class="input-field" required /></div>
          <div><label class="font-semibold block mb-0.5">Date</label><input id="wmv-date" type="date" value="${selectedDate || Utils.today()}" class="input-field" /></div>
        </div>
        <div><label class="font-semibold block mb-0.5">Remark</label><input id="wmv-note" class="input-field" placeholder="Relocation note..." /></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" id="wmv-cancel-btn" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Confirm Move</button>
        </div>
      </form>`, 'md');

    const syncFromSources = () => {
      const p = stockedProds.find(x => x.id === selectedMoveProdId);
      if (!p) {
        document.getElementById('wmv-from').innerHTML = '<option value="UNASSIGNED">-- Select product first --</option>';
        return;
      }
      const bd = WMSEngine.getProductBinBreakdown(p, wh.id, whBins);
      const opts = [];
      if (bd.unassignedQty > 0) opts.push(`<option value="UNASSIGNED">Unassigned Stock (${bd.unassignedQty})</option>`);
      bd.entries.forEach(e => opts.push(`<option value="${e.binId}">${e.binCode} (${e.qty})</option>`));
      document.getElementById('wmv-from').innerHTML = opts.join('') || '<option value="UNASSIGNED">Unassigned (0)</option>';
    };

    movePicker = Utils.mountProductPicker(document.getElementById('wmv-prod-picker'), {
      products: stockedProds,
      selectedId: selectedMoveProdId,
      placeholder: 'Type SKU, Name, Barcode...',
      metaFn: (p) => `${p.sku || '-'} • OH: ${Number(p.stock?.[wh.id] || 0)}`,
      onSelect: (p) => {
        selectedMoveProdId = p?.id || '';
        syncFromSources();
      }
    });
    syncFromSources();

    document.getElementById('wmv-cancel-btn').onclick = () => {
      movePicker?.destroy?.();
      window.ERP.closeModal();
    };

    document.getElementById('f-wms-mv').onsubmit = async (e) => {
      e.preventDefault();
      if (!selectedMoveProdId) return Utils.toast('Select a product first', 'error');
      try {
        await WMSEngine.moveBinToBin({
          warehouseId: wh.id,
          date: document.getElementById('wmv-date').value || Utils.today(),
          productId: selectedMoveProdId,
          fromBinId: document.getElementById('wmv-from').value,
          toBinId: document.getElementById('wmv-to').value,
          qty: Number(document.getElementById('wmv-qty').value || 0),
          note: document.getElementById('wmv-note').value
        });
        movePicker?.destroy?.();
        Utils.closeModal();
        Utils.toast('Bin relocation completed!');
        refresh();
      } catch (err) { Utils.toast(err.message, 'error'); }
    };
  };

  document.getElementById('wms-wh-sel').onchange = (e) => { activeWhId = e.target.value; curPage = 1; refresh(); };
  document.getElementById('wms-date').onchange = (e) => { selectedDate = e.target.value; curPage = 1; refresh(); };
  document.getElementById('wms-search').oninput = Utils.debounce((e) => { searchQ = e.target.value; curPage = 1; refresh(); }, 220);
  document.getElementById('wms-scan-search').onclick = () => runScan((code) => {
    const inp = document.getElementById('wms-search');
    inp.value = String(code || '').trim();
    searchQ = inp.value;
    curPage = 1;
    refresh();
  });

  await refresh();
}

export const renderWms = renderWMS;
// === END OF wms.js ===
