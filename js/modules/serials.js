import { DB } from '../core/db.js';
import { BranchGuard } from '../core/branch-guard.js';
import { SerialEngine } from '../core/serial-engine.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';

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

export async function renderSerials(container) {
  let filterStatus = '';
  let filterWh = '';
  let searchQ = '';
  let latestList = [];

  container.innerHTML = `
    <div id="sn-kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <div class="card p-3.5 mb-4 flex flex-wrap gap-3 justify-between items-end">
      <div class="flex flex-wrap gap-2.5 items-end">
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-400 block">Search Serial / Batch / SKU</label>
          <div class="flex gap-1">
            <input id="sn-search" class="input-field text-xs py-1.5 w-48" placeholder="SN, Batch, Product..." />
            <button type="button" id="sn-search-scan" class="btn-secondary text-xs px-2.5" title="Scan Serial"><i class="fa-solid fa-barcode text-blue-600"></i></button>
          </div>
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-400 block">Status</label>
          <select id="sn-status" class="input-field text-xs py-1.5 w-36">
            <option value="">All Status</option>
            <option value="In Stock">In Stock</option>
            <option value="Sold">Sold</option>
            <option value="Claimed">Claimed</option>
          </select>
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-400 block">Warehouse / Branch</label>
          <select id="sn-wh" class="input-field text-xs py-1.5 w-40">
            <option value="">All Locations</option>
          </select>
        </div>
      </div>

      <div class="flex flex-wrap gap-2">
        <button type="button" id="sn-exp-btn" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        <button type="button" id="sn-register-btn" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Register Multi-Item Serials</button>
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-500">
            <tr>
              <th class="p-2.5">Serial No.</th>
              <th class="p-2.5">Product / Batch</th>
              <th class="p-2.5">Location</th>
              <th class="p-2.5">Expiry Date</th>
              <th class="p-2.5">Warranty</th>
              <th class="p-2.5">Sale / Customer</th>
              <th class="p-2.5">Status</th>
              <th class="p-2.5 text-center">Actions</th>
            </tr>
          </thead>
          <tbody id="sn-tbody" class="divide-y"></tbody>
        </table>
      </div>
    </div>
  `;

  const [products, allWarehouses] = await Promise.all([DB.getAll('products'), DB.getAll('warehouses')]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);

  const whSel = document.getElementById('sn-wh');
  whSel.innerHTML = '<option value="">All Locations</option>' +
    warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('');

  const refresh = async () => {
    const [rawSerials, alerts] = await Promise.all([DB.getAll('serials'), SerialEngine.getAlerts(30)]);
    const list = BranchGuard.filterRecords(rawSerials);
    latestList = list;

    const inStockCount = list.filter(x => x.status === 'In Stock').length;
    const soldCount = list.filter(x => x.status === 'Sold').length;
    const alertCount = (alerts.expiredStock?.length || 0) + (alerts.expiringStock?.length || 0);

    document.getElementById('sn-kpis').innerHTML = `
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Total Tracked Serials</p><p class="text-lg font-extrabold text-slate-800 mt-0.5">${list.length}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">In Stock Units</p><p class="text-lg font-extrabold text-blue-600 mt-0.5">${inStockCount}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Sold / Under Warranty</p><p class="text-lg font-extrabold text-emerald-600 mt-0.5">${soldCount}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Expiry Alerts (≤30d)</p><p class="text-lg font-extrabold ${alertCount > 0 ? 'text-amber-600' : 'text-slate-700'} mt-0.5">${alertCount}</p></div>
    `;

    const q = searchQ.trim().toLowerCase();
    const filtered = list.filter(r => {
      if (filterStatus && r.status !== filterStatus) return false;
      if (filterWh && r.warehouseId !== filterWh) return false;
      if (q) {
        const hay = [r.serialNo, r.batchNo, r.productName, r.sku, r.saleInvoiceNo, r.customerName].join(' ').toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    document.getElementById('sn-tbody').innerHTML = !filtered.length
      ? '<tr><td colspan="8" class="p-8 text-center text-slate-400">No serial records match current filter.</td></tr>'
      : filtered.slice().reverse().map(r => {
          const exp = SerialEngine.getExpiryState(r);
          const war = SerialEngine.getWarrantyState(r);
          const stCls = r.status === 'Sold' ? 'bg-emerald-100 text-emerald-700' : r.status === 'Claimed' ? 'bg-rose-100 text-rose-700' : 'bg-blue-100 text-blue-700';
          return `
            <tr class="hover:bg-slate-50">
              <td class="p-2.5 font-mono font-bold text-slate-800">${r.serialNo}</td>
              <td class="p-2.5"><div class="font-semibold text-slate-800">${r.productName || '-'}</div><div class="text-[10px] text-slate-400">${r.sku || ''} ${r.batchNo ? '• Batch: ' + r.batchNo : ''}</div></td>
              <td class="p-2.5 text-slate-600">${r.warehouseName || '-'}</td>
              <td class="p-2.5"><span class="badge ${exp.cls}">${exp.label}</span></td>
              <td class="p-2.5"><span class="badge ${war.cls}">${war.label}</span>${r.warrantyEnd ? `<div class="text-[10px] text-slate-400 mt-0.5">Until ${r.warrantyEnd}</div>` : ''}</td>
              <td class="p-2.5"><div class="font-semibold text-slate-700">${r.customerName || '-'}</div><div class="text-[10px] text-slate-400">${r.saleInvoiceNo || ''}</div></td>
              <td class="p-2.5"><span class="badge ${stCls}">${r.status}</span></td>
              <td class="p-2.5 text-center space-x-2 whitespace-nowrap">
                ${r.status === 'In Stock' ? `<button type="button" data-sn-sell="${r.id}" class="text-blue-600 hover:underline font-semibold">Assign Sale</button>` : ''}
                <button type="button" data-sn-claim="${r.id}" class="text-amber-700 hover:underline font-semibold">Claim</button>
              </td>
            </tr>`;
        }).join('');

    document.querySelectorAll('[data-sn-sell]').forEach(btn => {
      btn.onclick = () => {
        Utils.openModal('Assign Serial to Sale & Start Warranty', `
          <form id="sn-sell-form" class="space-y-3 text-xs">
            <div><label class="font-bold block mb-1">Invoice No.</label><input name="invoiceNo" class="input-field" placeholder="INV-..." required /></div>
            <div><label class="font-bold block mb-1">Customer Name</label><input name="customerName" class="input-field" required /></div>
            <div class="grid grid-cols-2 gap-2.5">
              <div><label class="font-bold block mb-1">Sold Date</label><input name="soldDate" type="date" value="${Utils.today()}" class="input-field" required /></div>
              <div><label class="font-bold block mb-1">Warranty (Months)</label><input name="warrantyMonths" type="number" min="0" value="12" class="input-field" /></div>
            </div>
            <div class="flex justify-end gap-2 pt-2">
              <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
              <button type="submit" class="btn-primary">Save Assignment</button>
            </div>
          </form>
        `, 'md');

        document.getElementById('sn-sell-form').onsubmit = async (e) => {
          e.preventDefault();
          const fd = new FormData(e.target);
          await SerialEngine.assignToSale({ serialId: btn.dataset.snSell, ...Object.fromEntries(fd.entries()) });
          Utils.closeModal();
          Utils.toast('Serial assigned & warranty started!');
          refresh();
        };
      };
    });

    document.querySelectorAll('[data-sn-claim]').forEach(btn => {
      btn.onclick = () => {
        Utils.openModal('Log Warranty / Defect Claim', `
          <form id="sn-claim-form" class="space-y-3 text-xs">
            <div><label class="font-bold block mb-1">Issue Description</label><input name="issue" class="input-field" placeholder="Reported defect or issue..." required /></div>
            <div><label class="font-bold block mb-1">Resolution / Action</label><input name="resolution" class="input-field" value="Under Inspection" /></div>
            <div><label class="font-bold block mb-1">Update Serial Status</label>
              <select name="status" class="input-field">
                <option value="Claimed">Claimed</option>
                <option value="In Stock">Returned to Stock</option>
                <option value="Sold">Active Warranty (Sold)</option>
              </select>
            </div>
            <div class="flex justify-end gap-2 pt-2">
              <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
              <button type="submit" class="btn-primary">Save Claim</button>
            </div>
          </form>
        `, 'md');

        document.getElementById('sn-claim-form').onsubmit = async (e) => {
          e.preventDefault();
          const fd = new FormData(e.target);
          await SerialEngine.logWarrantyClaim({ serialId: btn.dataset.snClaim, ...Object.fromEntries(fd.entries()) });
          Utils.closeModal();
          Utils.toast('Warranty claim logged!');
          refresh();
        };
      };
    });
  };

  document.getElementById('sn-register-btn').onclick = () => {
    const defWh = BranchGuard.getDefaultWarehouseId(allWarehouses);
    let snPickers = [];

    const cleanupSnPickers = () => {
      snPickers.forEach(pk => pk?.destroy?.());
      snPickers = [];
    };

    Utils.openModal('Register Multi-Item Serial Numbers / Batch', `
      <form id="sn-reg-form" class="space-y-3 text-xs" novalidate>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5 p-3 bg-slate-50 rounded-xl border">
          <div>
            <label class="font-bold block mb-1">Warehouse / Branch</label>
            <select id="sn-multi-wh" class="input-field">
              ${warehouses.map(w => `<option value="${w.id}" ${w.id === defWh ? 'selected' : ''}>${w.name}</option>`).join('')}
            </select>
          </div>
          <div>
            <label class="font-bold block mb-1">Shared Batch / Reference Note</label>
            <input id="sn-multi-note" class="input-field" placeholder="e.g. PO-2026-001 Receiving" />
          </div>
        </div>

        <div id="sn-rows-wrap" class="space-y-2.5 max-h-[340px] overflow-y-auto pr-1"></div>

        <button type="button" id="sn-add-row" class="btn-secondary text-xs w-full justify-center border-dashed border-blue-300 text-blue-700">
          <i class="fa-solid fa-plus mr-1"></i> Add Another Product Item
        </button>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" id="sn-cancel-reg" class="btn-secondary">Cancel</button>
          <button type="submit" class="btn-primary">Register All Items</button>
        </div>
      </form>
    `, 'lg');

    const rowsWrap = document.getElementById('sn-rows-wrap');
    let rowSeq = 0;

    const addItemRow = () => {
      rowSeq++;
      const idx = rowSeq;
      const div = document.createElement('div');
      div.className = 'sn-item-row p-3 rounded-xl border bg-white space-y-2';
      div.dataset.selectedProdId = '';
      div.innerHTML = `
        <div class="flex justify-between items-center">
          <span class="font-bold text-slate-700">Item #${idx}</span>
          <div class="flex gap-2">
            <button type="button" class="sn-row-scan btn-secondary text-[11px] py-1 px-2 text-blue-700"><i class="fa-solid fa-barcode mr-1"></i>Scan SN</button>
            <button type="button" class="sn-row-rm text-rose-600 text-[11px] font-semibold hover:underline">Remove</button>
          </div>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-4 gap-2">
          <div class="sm:col-span-2">
            <label class="text-[11px] font-semibold block mb-0.5">Product (Type keyword to shortlist) *</label>
            <div class="sn-r-prod-host"></div>
          </div>
          <div>
            <label class="text-[11px] font-semibold block mb-0.5">Batch No.</label>
            <input class="sn-r-batch input-field text-xs" placeholder="BATCH-01" />
          </div>
          <div>
            <label class="text-[11px] font-semibold block mb-0.5">Warranty (Mo)</label>
            <input class="sn-r-war input-field text-xs" type="number" min="0" value="12" />
          </div>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
          <div>
            <label class="text-[11px] font-semibold block mb-0.5">Expiry Date</label>
            <input class="sn-r-exp input-field text-xs" type="date" />
          </div>
          <div class="sm:col-span-2">
            <label class="text-[11px] font-semibold block mb-0.5">Serial Numbers (one per line or comma separated)</label>
            <textarea class="sn-r-sns input-field font-mono text-xs" rows="2" placeholder="SN-0001&#10;SN-0002" required></textarea>
          </div>
        </div>
      `;

      const pk = Utils.mountProductPicker(div.querySelector('.sn-r-prod-host'), {
        products,
        selectedId: '',
        placeholder: 'Type SKU, Name, Barcode...',
        onSelect: (p) => {
          div.dataset.selectedProdId = p?.id || '';
        }
      });
      if (pk) snPickers.push(pk);

      div.querySelector('.sn-row-rm').onclick = () => {
        if (rowsWrap.querySelectorAll('.sn-item-row').length <= 1) {
          return Utils.toast('At least 1 item row is required', 'info');
        }
        pk?.destroy?.();
        div.remove();
      };

      div.querySelector('.sn-row-scan').onclick = () => {
        const ta = div.querySelector('.sn-r-sns');
        launchScanInto((code) => {
          const clean = String(code || '').trim();
          if (!clean) return;
          ta.value = ta.value.trim() ? `${ta.value.trim()}\n${clean}` : clean;
          Utils.toast(`Scanned: ${clean}`);
        });
      };

      rowsWrap.appendChild(div);
      pk?.focus?.();
    };

    document.getElementById('sn-add-row').onclick = addItemRow;
    document.getElementById('sn-cancel-reg').onclick = () => {
      cleanupSnPickers();
      window.ERP.closeModal();
    };
    addItemRow();

    document.getElementById('sn-reg-form').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const warehouseId = document.getElementById('sn-multi-wh').value;
        const note = document.getElementById('sn-multi-note').value.trim();
        const rowEls = [...rowsWrap.querySelectorAll('.sn-item-row')];
        let totalAdded = 0;

        for (const r of rowEls) {
          const productId = r.dataset.selectedProdId || '';
          const batchNo = r.querySelector('.sn-r-batch').value.trim();
          const warrantyMonths = r.querySelector('.sn-r-war').value;
          const expiryDate = r.querySelector('.sn-r-exp').value;
          const raw = r.querySelector('.sn-r-sns').value || '';
          const serialNumbers = raw.split(/[\n,;]+/).map(s => s.trim()).filter(Boolean);
          if (!productId || !serialNumbers.length) continue;

          await SerialEngine.registerBatch({
            productId,
            warehouseId,
            batchNo,
            expiryDate,
            warrantyMonths,
            note,
            serialNumbers
          });
          totalAdded += serialNumbers.length;
        }

        if (!totalAdded) return Utils.toast('Select a product and enter at least 1 serial number', 'error');
        cleanupSnPickers();
        Utils.closeModal();
        Utils.toast(`Registered ${totalAdded} serial(s) across ${rowEls.length} item(s)!`);
        refresh();
      } catch (err) {
        Utils.toast(err.message, 'error');
      }
    };
  };

  document.getElementById('sn-search').oninput = (e) => { searchQ = e.target.value; refresh(); };
  document.getElementById('sn-search-scan').onclick = () => launchScanInto((code) => {
    const inp = document.getElementById('sn-search');
    inp.value = String(code || '').trim();
    searchQ = inp.value;
    refresh();
  });
  document.getElementById('sn-status').onchange = (e) => { filterStatus = e.target.value; refresh(); };
  document.getElementById('sn-wh').onchange = (e) => { filterWh = e.target.value; refresh(); };
  document.getElementById('sn-exp-btn').onclick = () => ExcelTool.exportJSON(latestList, `Serials_${Utils.today()}.xlsx`, 'Serials');

  await refresh();
}

export const renderSerial = renderSerials;
// === END OF serials.js ===
