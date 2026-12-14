import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { StockControl } from '../core/stock-control.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';
import { syncSaleFromDelivery } from './deliveries.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;

const PICK_STATUS_CLS = {
  Open: 'bg-slate-100 text-slate-700',
  Picking: 'bg-amber-100 text-amber-800',
  Picked: 'bg-purple-100 text-purple-700',
  Dispatched: 'bg-emerald-100 text-emerald-700'
};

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
  const [rawPicklists, rawSales, products, allWarehouses, customers, settingsList] = await Promise.all([
    DB.getAll('picklists').catch(() => []),
    DB.getAll('sales'),
    DB.getAll('products'),
    DB.getAll('warehouses'),
    DB.getAll('customers'),
    DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(allWarehouses) : allWarehouses;
  const picklists = BranchGuard.filterRecords ? BranchGuard.filterRecords(rawPicklists) : rawPicklists;
  const sales = BranchGuard.filterRecords ? BranchGuard.filterRecords(rawSales) : rawSales;
  const settings = settingsList[0] || {};

  const openCnt = picklists.filter(p => p.status === 'Open' || p.status === 'Picking').length;
  const pickedCnt = picklists.filter(p => p.status === 'Picked').length;
  const dispCnt = picklists.filter(p => p.status === 'Dispatched').length;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Picklists</p><p class="text-xl font-bold text-slate-800">${picklists.length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Open / Picking</p><p class="text-xl font-bold text-amber-600">${openCnt}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Picked (Ready to Ship)</p><p class="text-xl font-bold text-purple-600">${pickedCnt}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Dispatched to Delivery</p><p class="text-xl font-bold text-emerald-600">${dispCnt}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-pkl" class="btn-primary text-xs"><i class="fa-solid fa-clipboard-list"></i> New Picklist from SO</button>
        <button id="btn-exp-pkl" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
      </div>
      <div class="flex gap-2">
        <select id="pkl-flt" class="input-field w-36 text-xs">
          <option value="">All Statuses</option>
          <option value="Open">Open</option>
          <option value="Picking">Picking</option>
          <option value="Picked">Picked</option>
          <option value="Dispatched">Dispatched</option>
        </select>
        <input id="pkl-q" class="input-field w-48 text-xs" placeholder="Search PKL, INV, Customer..." />
      </div>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Picklist No</th>
            <th class="p-3">Date / Ref SO</th>
            <th class="p-3">Customer</th>
            <th class="p-3">Picker</th>
            <th class="p-3">Pick Progress</th>
            <th class="p-3">Status</th>
            <th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="pkl-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const openPickModal = (pkl) => {
    if (!pkl) return;
    const isDispatched = pkl.status === 'Dispatched';
    const items = JSON.parse(JSON.stringify(pkl.items || []));

    Utils.openModal(`Warehouse Picklist & Packing — ${pkl.pickNo}`, `
      <form id="f-pkl-work" class="space-y-3 text-xs" novalidate>
        <div class="p-3 bg-slate-50 rounded-xl border flex flex-wrap justify-between items-center gap-2">
          <div>
            <div class="font-bold text-slate-800">${pkl.refInvoiceNo} • ${pkl.customerName}</div>
            <div class="text-[11px] text-slate-500">Date: ${pkl.date} • Picker: ${pkl.pickerName || '-'}</div>
          </div>
          <div class="flex gap-1.5">
            ${!isDispatched ? `
              <button type="button" id="pkl-scan-btn" class="btn-secondary text-xs text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan (+1)</button>
              <button type="button" id="pkl-all-btn" class="btn-secondary text-xs text-emerald-700"><i class="fa-solid fa-check-double"></i> Pick All</button>` : ''}
            <button type="button" id="pkl-print-btn" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Print</button>
          </div>
        </div>

        <div class="border rounded-xl overflow-x-auto max-h-72">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr>
                <th class="p-2">Product</th>
                <th class="p-2">Warehouse</th>
                <th class="p-2">Bin / Shelf</th>
                <th class="p-2 text-right">Req Qty</th>
                <th class="p-2 text-center w-28">Picked Qty</th>
                <th class="p-2 text-center">Check</th>
              </tr>
            </thead>
            <tbody id="pkl-work-rows" class="divide-y"></tbody>
          </table>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="font-semibold block mb-1">Assigned Picker</label><input id="pkl-picker" class="input-field text-xs" value="${pkl.pickerName || ''}" ${isDispatched ? 'disabled' : ''} /></div>
          <div><label class="font-semibold block mb-1">Packing / QC Notes</label><input id="pkl-note" class="input-field text-xs" value="${pkl.note || ''}" ${isDispatched ? 'disabled' : ''} /></div>
        </div>

        <div class="flex flex-wrap justify-between items-center gap-2 pt-3 border-t">
          <div id="pkl-prog-summary" class="font-bold text-indigo-700"></div>
          <div class="flex flex-wrap gap-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            ${!isDispatched ? `
              <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Picklist</button>
              <button type="button" id="pkl-to-del-btn" class="btn-primary bg-emerald-600 hover:bg-emerald-700"><i class="fa-solid fa-truck-fast"></i> Create Delivery Note</button>` : ''}
          </div>
        </div>
      </form>
    `, 'xl');

    const drawWorkRows = () => {
      const tbody = document.getElementById('pkl-work-rows');
      let reqSum = 0, pickSum = 0;
      tbody.innerHTML = items.map((it, idx) => {
        const rq = Number(it.reqQty || 0);
        const pq = Math.min(rq, Math.max(0, Number(it.pickedQty || 0)));
        it.pickedQty = pq;
        reqSum += rq;
        pickSum += pq;
        const done = rq > 0 && pq >= rq;
        return `
          <tr class="${done ? 'bg-emerald-50/40' : ''}">
            <td class="p-2 font-semibold">${it.name}${it.sku ? `<div class="text-[10px] font-mono text-slate-400">${it.sku}</div>` : ''}</td>
            <td class="p-2"><span class="badge bg-slate-100">${it.warehouseName || '-'}</span></td>
            <td class="p-1.5"><input type="text" data-pbin="${idx}" value="${it.binLocation || ''}" class="input-field text-xs py-1 w-24" placeholder="A-01" ${isDispatched ? 'disabled' : ''} /></td>
            <td class="p-2 text-right font-bold">${rq}</td>
            <td class="p-1.5"><input type="number" min="0" max="${rq}" step="any" data-ppq="${idx}" value="${pq}" class="input-field line-qty-input text-xs py-1 mx-auto font-bold text-purple-700" ${isDispatched ? 'disabled' : ''} /></td>
            <td class="p-2 text-center">${done ? '<i class="fa-solid fa-circle-check text-emerald-600 text-sm"></i>' : '<i class="fa-regular fa-circle text-slate-300"></i>'}</td>
          </tr>`;
      }).join('');

      document.getElementById('pkl-prog-summary').textContent = `Picked: ${pickSum} / ${reqSum} pcs`;

      tbody.querySelectorAll('[data-pbin]').forEach(el => {
        el.oninput = () => { items[Number(el.dataset.pbin)].binLocation = el.value.trim(); };
      });
      tbody.querySelectorAll('[data-ppq]').forEach(el => {
        el.oninput = () => {
          const idx = Number(el.dataset.ppq);
          items[idx].pickedQty = Math.min(Number(items[idx].reqQty || 0), Math.max(0, Number(el.value) || 0));
          drawWorkRows();
        };
      });
    };

    drawWorkRows();
    document.getElementById('pkl-print-btn').onclick = () => StockControl.printPicklist({ ...pkl, items }, settings);

    const savePickState = async (forcedStatus = null) => {
      const reqSum = items.reduce((a, x) => a + Number(x.reqQty || 0), 0);
      const pickSum = items.reduce((a, x) => a + Number(x.pickedQty || 0), 0);
      const nextStatus = forcedStatus || (pickSum <= 0 ? 'Open' : pickSum >= reqSum ? 'Picked' : 'Picking');
      const updated = await DB.save('picklists', {
        ...pkl,
        pickerName: document.getElementById('pkl-picker').value.trim(),
        note: document.getElementById('pkl-note').value.trim(),
        items,
        status: nextStatus
      });

      const sale = sales.find(s => s.id === pkl.refSaleId || s.invoiceNo === pkl.refInvoiceNo);
      if (sale && nextStatus === 'Picked' && (!sale.orderStage || sale.orderStage === 'Confirmed' || sale.orderStage === 'Invoiced')) {
        sale.orderStage = 'Picked';
        await DB.save('sales', sale);
      }
      return updated;
    };

    if (!isDispatched) {
      document.getElementById('pkl-all-btn').onclick = () => {
        items.forEach(it => { it.pickedQty = Number(it.reqQty || 0); });
        drawWorkRows();
      };

      document.getElementById('pkl-scan-btn').onclick = () => runScan((code) => {
        const q = String(code || '').trim().toLowerCase();
        const prod = products.find(p =>
          String(p.barcode || '').trim().toLowerCase() === q ||
          String(p.sku || '').trim().toLowerCase() === q
        );
        const idx = items.findIndex(it => (prod && it.productId === prod.id) || String(it.sku || '').toLowerCase() === q);
        if (idx < 0) return Utils.toast(`Item not on this picklist: ${code}`, 'error');
        const rq = Number(items[idx].reqQty || 0);
        if (Number(items[idx].pickedQty || 0) >= rq) return Utils.toast(`${items[idx].name} already fully picked!`, 'info');
        items[idx].pickedQty = Math.min(rq, Number(items[idx].pickedQty || 0) + 1);
        drawWorkRows();
        Utils.toast(`Picked ${items[idx].name}: ${items[idx].pickedQty}/${rq}`);
      });

      document.getElementById('f-pkl-work').onsubmit = async (e) => {
        e.preventDefault();
        await savePickState();
        await Audit.log('PICKLIST_UPDATED', 'sales', `${pkl.pickNo} updated`);
        Utils.closeModal();
        Utils.toast(`Picklist ${pkl.pickNo} saved!`);
        renderPicklists(container);
      };

      document.getElementById('pkl-to-del-btn').onclick = async () => {
        const toShip = items.filter(it => Number(it.pickedQty || 0) > 0);
        if (!toShip.length) return Utils.toast('Pick at least 1 item before creating a Delivery Note', 'error');

        const btn = document.getElementById('pkl-to-del-btn');
        try {
          btn.disabled = true;
          btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Dispatching...';

          const freshProds = await DB.getAll('products');
          const sale = sales.find(s => s.id === pkl.refSaleId || s.invoiceNo === pkl.refInvoiceNo);
          const cust = customers.find(c => c.id === sale?.customerId || c.name === pkl.customerName);

          let batchCogs = 0;
          const batchBreakdown = [];
          const delItems = [];

          for (const it of toShip) {
            const dq = Number(it.pickedQty || 0);
            const whId = it.warehouseId || pkl.warehouseId || warehouses[0]?.id;
            BranchGuard.assertWarehouseAccess?.(whId);
            const prod = freshProds.find(p => p.id === it.productId);
            if (Number(prod?.stock?.[whId] || 0) < dq) {
              throw new Error(`Insufficient on-hand stock for ${it.name}`);
            }
            const fRes = await FIFO.consume({ productId: it.productId, warehouseId: whId, qty: dq, fallbackCost: prod?.cost || 0 });
            batchCogs += fRes.totalCost;
            batchBreakdown.push(...fRes.breakdown);
            if (prod) {
              prod.stock = prod.stock || {};
              prod.stock[whId] = Number(prod.stock[whId] || 0) - dq;
              await DB.save('products', prod);
            }
            delItems.push({
              lineIndex: it.lineIndex,
              productId: it.productId,
              name: prod?.name || it.name,
              warehouseId: whId,
              warehouseName: warehouses.find(w => w.id === whId)?.name || it.warehouseName || whId,
              qty: dq,
              cost: fRes.avgUnitCost || Number(prod?.cost || 0)
            });
          }

          const delNo = Utils.genDocNo('DEL');
          const savedDel = await DB.save('deliveries', {
            deliveryNo: delNo,
            trackingNo: `AWB${Date.now().toString().slice(-8)}`,
            date: Utils.today(),
            refDocNo: pkl.refInvoiceNo,
            picklistNo: pkl.pickNo,
            customerName: pkl.customerName,
            customerPhone: cust?.phone || '',
            address: sale?.deliveryAddress || cust?.address || '',
            method: sale?.deliveryMethod || 'Company Delivery Van',
            status: 'Packed',
            driverName: '',
            pieces: delItems.reduce((a, x) => a + x.qty, 0),
            weightKg: 1,
            deliveryFee: 0,
            codAmount: Number(sale?.dueAmount || 0),
            items: delItems,
            fifoCogs: batchCogs,
            fifoBreakdown: batchBreakdown,
            warehouseId: delItems[0]?.warehouseId || pkl.warehouseId || '',
            notes: `Created from Picklist ${pkl.pickNo}`
          });

          await syncSaleFromDelivery(savedDel);
          if (sale) {
            const freshSales = await DB.getAll('sales');
            const latestSale = freshSales.find(x => x.id === sale.id);
            if (latestSale) {
              latestSale.orderStage = 'Delivery Note';
              await DB.save('sales', latestSale);
            }
          }

          await savePickState('Dispatched');
          await Audit.log('PICKLIST_TO_DELIVERY', 'deliveries', `${pkl.pickNo} -> ${delNo}`);
          Utils.closeModal();
          Utils.toast(`Delivery Note ${delNo} created & stock deducted!`);
          renderPicklists(container);
        } catch (err) {
          btn.disabled = false;
          btn.innerHTML = '<i class="fa-solid fa-truck-fast"></i> Create Delivery Note';
          Utils.toast(err.message, 'error');
        }
      };
    }
  };

  const openNewPicklistFromSOModal = () => {
    const eligible = sales.filter(s =>
      (s.items || []).some(i => {
        const ord = Number(i.qty || 0);
        const del = i.deliveredQty !== undefined ? Number(i.deliveredQty) : ord;
        return ord > del;
      })
    );

    if (!eligible.length) {
      return Utils.toast('No Sales Orders with remaining undelivered items found.', 'info');
    }

    Utils.openModal('Create Picklist from Sales Order', `
      <form id="f-new-pkl-so" class="space-y-3 text-xs">
        <div>
          <label class="font-bold block mb-1">Select Pending / Partial Sales Order</label>
          <select id="npkl-so" class="input-field">
            ${eligible.slice().reverse().map(s => {
              const ord = (s.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
              const del = (s.items || []).reduce((a, i) => a + Number(i.deliveredQty !== undefined ? i.deliveredQty : i.qty || 0), 0);
              return `<option value="${s.id}">${s.invoiceNo} — ${s.customerName} (${ord - del} pcs left)</option>`;
            }).join('')}
          </select>
        </div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Generate Picklist</button>
        </div>
      </form>
    `, 'md');

    document.getElementById('f-new-pkl-so').onsubmit = async (e) => {
      e.preventDefault();
      const sale = sales.find(s => s.id === document.getElementById('npkl-so').value);
      if (!sale) return;
      const created = await StockControl.createPicklistFromSale(sale, warehouses);
      Utils.closeModal();
      Utils.toast(`Picklist ${created.pickNo} created!`);
      renderPicklists(container);
    };
  };

  const draw = () => {
    const flt = document.getElementById('pkl-flt').value;
    const q = document.getElementById('pkl-q').value.trim().toLowerCase();
    const list = picklists.filter(p => {
      if (flt && p.status !== flt) return false;
      if (!q) return true;
      return `${p.pickNo} ${p.refInvoiceNo || ''} ${p.customerName || ''} ${p.pickerName || ''}`.toLowerCase().includes(q);
    }).slice().reverse();

    const tbody = document.getElementById('pkl-tbody');
    tbody.innerHTML = !list.length
      ? '<tr><td colspan="7" class="p-8 text-center text-slate-400">No picklists created yet.</td></tr>'
      : list.map(p => {
          const req = (p.items || []).reduce((a, x) => a + Number(x.reqQty || 0), 0);
          const picked = (p.items || []).reduce((a, x) => a + Number(x.pickedQty || 0), 0);
          const pct = req > 0 ? Math.min(100, Math.round((picked / req) * 100)) : 0;
          return `
            <tr class="clickable-row" data-open-pkl="${p.id}">
              <td class="p-3 font-mono font-bold text-slate-800">${p.pickNo}</td>
              <td class="p-3"><div>${p.date}</div><div class="font-mono text-[10px] text-blue-600 font-semibold">${p.refInvoiceNo || '-'}</div></td>
              <td class="p-3 font-semibold">${p.customerName || '-'}</td>
              <td class="p-3 text-slate-600">${p.pickerName || '-'}</td>
              <td class="p-3">
                <div class="text-[11px] font-bold">${picked} / ${req} pcs (${pct}%)</div>
                <div class="w-24 h-1.5 bg-slate-200 rounded-full overflow-hidden mt-1"><div class="h-full bg-purple-600" style="width:${pct}%"></div></div>
              </td>
              <td class="p-3"><span class="badge ${PICK_STATUS_CLS[p.status] || 'bg-slate-100'}">${p.status || 'Open'}</span></td>
              <td class="p-3 text-right whitespace-nowrap space-x-1">
                <button data-work-pkl="${p.id}" class="px-2 py-1 bg-purple-600 text-white rounded text-[11px] font-semibold">Pick / Ship</button>
                <button data-pr-pkl="${p.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
                ${canMod() ? `<button data-dl-pkl="${p.id}" class="text-rose-600 px-1">Delete</button>` : ''}
              </td>
            </tr>`;
        }).join('');

    tbody.querySelectorAll('[data-open-pkl]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openPickModal(picklists.find(x => x.id === tr.dataset.openPkl)); });
    tbody.querySelectorAll('[data-work-pkl]').forEach(b => b.onclick = () => openPickModal(picklists.find(x => x.id === b.dataset.workPkl)));
    tbody.querySelectorAll('[data-pr-pkl]').forEach(b => b.onclick = () => StockControl.printPicklist(picklists.find(x => x.id === b.dataset.prPkl), settings));
    tbody.querySelectorAll('[data-dl-pkl]').forEach(b => b.onclick = async () => {
      const p = picklists.find(x => x.id === b.dataset.dlPkl);
      if (p && confirm(`Delete Picklist ${p.pickNo}?`)) {
        await DB.remove('picklists', p.id);
        Utils.toast(`Deleted ${p.pickNo}`);
        renderPicklists(container);
      }
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('pkl-flt').onchange = draw;
  document.getElementById('pkl-q').oninput = draw;
  document.getElementById('btn-new-pkl').onclick = openNewPicklistFromSOModal;
  document.getElementById('btn-exp-pkl').onclick = () => ExcelTool.exportJSON(picklists.map(p => ({
    PickNo: p.pickNo, Date: p.date, RefInvoice: p.refInvoiceNo, Customer: p.customerName, Picker: p.pickerName, Status: p.status
  })), `Picklists_${Utils.today()}.xlsx`, 'Picklists');
  draw();
}
// === END OF picklists.js ===