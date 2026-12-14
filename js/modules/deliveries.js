import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { StockControl } from '../core/stock-control.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const STEPS = ['Pending', 'Packed', 'Dispatched', 'In Transit', 'Delivered'];
const STATUS_STYLE = {
  Pending: 'bg-slate-100 text-slate-700',
  Packed: 'bg-amber-100 text-amber-800',
  Dispatched: 'bg-blue-100 text-blue-700',
  'In Transit': 'bg-indigo-100 text-indigo-700',
  Delivered: 'bg-emerald-100 text-emerald-700',
  Failed: 'bg-rose-100 text-rose-700'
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

function findProdByCode(products, code) {
  const q = String(code || '').trim().toLowerCase();
  if (!q) return null;
  return products.find(p =>
    String(p.barcode || '').trim().toLowerCase() === q ||
    String(p.sku || '').trim().toLowerCase() === q ||
    String(p.name || '').trim().toLowerCase() === q
  ) || null;
}

function calcStatusFromItems(items = []) {
  const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
  const delivered = items.reduce((a, i) => a + Number(i.deliveredQty !== undefined ? i.deliveredQty : i.qty || 0), 0);
  const status = delivered <= 0 ? 'Pending' : (delivered >= ordered ? 'Delivered' : 'Partial');
  return { ordered, delivered, status };
}

// v2.2 Pipeline Sync: Keep linked Sales Order's orderStage in sync with Delivery status
async function syncSaleOrderStage(refDocNo) {
  if (!refDocNo) return null;
  const [sales, deliveries, picklists] = await Promise.all([
    DB.getAll('sales'),
    DB.getAll('deliveries'),
    DB.getAll('picklists').catch(() => [])
  ]);
  const sale = sales.find(s => s.invoiceNo === refDocNo);
  if (!sale) return null;
  const nextStage = StockControl.resolveSalesStage(sale, picklists, deliveries);
  if (sale.orderStage !== nextStage) {
    sale.orderStage = nextStage;
    await DB.save('sales', sale);
  }
  return nextStage;
}

// Forward Sync: Adds deliveredQty from a created/edited Delivery into linked Sales Order
export async function syncSaleFromDelivery(delivery) {
  if (!delivery?.refDocNo) return null;
  const delItems = delivery.items || [];
  if (!delItems.length) {
    await syncSaleOrderStage(delivery.refDocNo);
    return null;
  }

  const [sales, deliveries, picklists] = await Promise.all([
    DB.getAll('sales'),
    DB.getAll('deliveries'),
    DB.getAll('picklists').catch(() => [])
  ]);
  const sale = sales.find(s => s.invoiceNo === delivery.refDocNo);
  if (!sale || !Array.isArray(sale.items)) return null;

  sale.items = sale.items.map(i => ({
    ...i,
    qty: Number(i.qty || 0),
    deliveredQty: i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0)
  }));

  for (const di of delItems) {
    let toAdd = Number(di.qty || 0);
    if (toAdd <= 0) continue;

    if (di.lineIndex !== undefined && sale.items[di.lineIndex]?.productId === di.productId) {
      const ln = sale.items[di.lineIndex];
      const maxAdd = Math.max(0, ln.qty - ln.deliveredQty);
      const add = Math.min(maxAdd, toAdd);
      ln.deliveredQty += add;
      ln.fifoLineCost = Number(ln.fifoLineCost || 0) + (add * Number(di.cost || ln.cost || 0));
      toAdd -= add;
    }

    if (toAdd > 0) {
      for (const ln of sale.items) {
        if (toAdd <= 0) break;
        if (ln.productId === di.productId) {
          const maxAdd = Math.max(0, ln.qty - ln.deliveredQty);
          const add = Math.min(maxAdd, toAdd);
          if (add > 0) {
            ln.deliveredQty += add;
            ln.fifoLineCost = Number(ln.fifoLineCost || 0) + (add * Number(di.cost || ln.cost || 0));
            toAdd -= add;
          }
        }
      }
    }
  }

  const st = calcStatusFromItems(sale.items);
  sale.deliveryStatus = st.status;
  if (Number(delivery.fifoCogs || 0) > 0) {
    sale.fifoCogs = Number(sale.fifoCogs || 0) + Number(delivery.fifoCogs);
    sale.fifoBreakdown = [...(sale.fifoBreakdown || []), ...(delivery.fifoBreakdown || [])];
  }
  sale.orderStage = StockControl.resolveSalesStage(sale, picklists, deliveries);
  await DB.save('sales', sale);
  return { invoiceNo: sale.invoiceNo, status: st.status, orderStage: sale.orderStage, delivered: st.delivered, ordered: st.ordered };
}

// Reverse Sync: Restores stock, FIFO & rolls back linked Sales Order deliveredQty/status/stage on delete
export async function deleteDeliveryWithSync(delivery) {
  if (!delivery) return null;
  let updatedSaleInfo = null;
  const delItems = delivery.items || [];

  if (delItems.length > 0) {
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

  if (Array.isArray(delivery.fifoBreakdown) && delivery.fifoBreakdown.length > 0) {
    await FIFO.reverseConsumption(delivery.fifoBreakdown);
  } else if (delItems.length > 0) {
    for (const it of delItems) {
      const qty = Number(it.qty || 0);
      if (qty > 0 && it.productId && it.warehouseId) {
        await FIFO.addLayer({
          productId: it.productId, warehouseId: it.warehouseId,
          qty, unitCost: Number(it.cost || 0),
          date: delivery.date || Utils.today(),
          refNo: `REV-${delivery.deliveryNo}`, source: 'DELIVERY_DELETED'
        });
      }
    }
  }

  await DB.remove('deliveries', delivery.id);

  if (delivery.refDocNo) {
    const [sales, remDels, picklists] = await Promise.all([
      DB.getAll('sales'),
      DB.getAll('deliveries'),
      DB.getAll('picklists').catch(() => [])
    ]);
    const sale = sales.find(s => s.invoiceNo === delivery.refDocNo);
    if (sale && Array.isArray(sale.items)) {
      sale.items = sale.items.map(i => ({
        ...i,
        deliveredQty: i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0)
      }));

      for (const di of delItems) {
        let toRollback = Number(di.qty || 0);
        if (toRollback <= 0) continue;

        if (di.lineIndex !== undefined && sale.items[di.lineIndex]?.productId === di.productId) {
          const line = sale.items[di.lineIndex];
          const dec = Math.min(Number(line.deliveredQty || 0), toRollback);
          line.deliveredQty = Math.max(0, Number(line.deliveredQty || 0) - dec);
          toRollback -= dec;
        }

        if (toRollback > 0) {
          for (const line of sale.items) {
            if (toRollback <= 0) break;
            if (line.productId === di.productId && Number(line.deliveredQty || 0) > 0) {
              const dec = Math.min(Number(line.deliveredQty || 0), toRollback);
              line.deliveredQty = Math.max(0, Number(line.deliveredQty || 0) - dec);
              toRollback -= dec;
            }
          }
        }
      }

      const st = calcStatusFromItems(sale.items);
      sale.deliveryStatus = st.status;
      if (Number(delivery.fifoCogs || 0) > 0) {
        sale.fifoCogs = Math.max(0, Number(sale.fifoCogs || 0) - Number(delivery.fifoCogs));
      }
      sale.orderStage = StockControl.resolveSalesStage(sale, picklists, remDels);
      await DB.save('sales', sale);
      updatedSaleInfo = { invoiceNo: sale.invoiceNo, status: st.status, delivered: st.delivered, ordered: st.ordered };
    }
  }

  await Audit.log(
    'DELIVERY_DELETED', 'deliveries',
    `Deleted ${delivery.deliveryNo}${updatedSaleInfo ? ` -> ${updatedSaleInfo.invoiceNo} (${updatedSaleInfo.status} ${updatedSaleInfo.delivered}/${updatedSaleInfo.ordered})` : ''}`
  );
  return updatedSaleInfo;
}

function buildStepBar(stepIdx) {
  return STEPS.map((st, idx) => {
    const cls = stepIdx >= idx ? 'bg-blue-600 text-white shadow-xs' : 'bg-slate-100 text-slate-400';
    return `<div class="p-2 rounded-lg font-bold ${cls}"><div class="text-[10px] opacity-80">Step ${idx + 1}</div><div>${st}</div></div>`;
  }).join('');
}

function buildManifestRows(items) {
  if (!items || !items.length) {
    return '<tr><td colspan="3" class="p-3 text-slate-400 text-center">No manifest lines attached</td></tr>';
  }
  return items.map(i =>
    `<tr><td class="p-2 font-semibold">${i.name || ''}</td><td class="p-2"><span class="badge bg-slate-100">${i.warehouseName || '-'}</span></td><td class="p-2 text-right font-bold">${i.qty || 0}</td></tr>`
  ).join('');
}

export async function renderDeliveries(container) {
  const [allDeliveries, allSales, customers, products, allWarehouses, settingsList] = await Promise.all([
    DB.getAll('deliveries'), DB.getAll('sales'), DB.getAll('customers'),
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(allWarehouses) : allWarehouses;
  const sales = BranchGuard.filterRecords ? BranchGuard.filterRecords(allSales) : allSales;
  const deliveries = BranchGuard.filterRecords ? BranchGuard.filterRecords(allDeliveries) : allDeliveries;
  const settings = settingsList[0] || {};

  const counts = {
    pending: deliveries.filter(d => d.status === 'Pending' || d.status === 'Packed').length,
    transit: deliveries.filter(d => d.status === 'Dispatched' || d.status === 'In Transit').length,
    done: deliveries.filter(d => d.status === 'Delivered').length,
    podCount: deliveries.filter(d => d.signatureData || d.podPhoto).length
  };

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Pending / Packed</p><p class="text-xl font-bold text-amber-600">${counts.pending}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Dispatched / In Transit</p><p class="text-xl font-bold text-blue-600">${counts.transit}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Delivered Completed</p><p class="text-xl font-bold text-emerald-600">${counts.done}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Signed / POD Verified</p><p class="text-xl font-bold text-indigo-600">${counts.podCount}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-del" class="btn-primary"><i class="fa-solid fa-truck-fast"></i> New Delivery Order</button>
        <button id="btn-scan-wb" class="btn-secondary text-xs"><i class="fa-solid fa-barcode text-amber-600"></i> Scan Waybill</button>
        <button id="btn-exp-del" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-del" accept=".xlsx,.csv" class="hidden"></label>
      </div>
      <div class="flex gap-2">
        <select id="del-flt" class="input-field w-36 text-xs">
          <option value="">All Statuses</option>
          ${[...STEPS, 'Failed'].map(s => `<option value="${s}">${s}</option>`).join('')}
        </select>
        <input id="del-q" class="input-field w-48 text-xs" placeholder="Search DO, AWB, Ref INV..." />
      </div>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Waybill / DO (Click for Status)</th>
            <th class="p-3">Date / Ref SO</th>
            <th class="p-3">Customer / Items</th>
            <th class="p-3">Method / Driver</th>
            <th class="p-3">Step Status</th>
            <th class="p-3">POD / E-Sign</th>
            <th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="del-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const handleDelete = async (d) => {
    if (!d) return;
    const msg = d.refDocNo
      ? `Delete Delivery ${d.deliveryNo}?\n\n• Warehouse stock & FIFO will be restored\n• Linked Sales Order (${d.refDocNo}) delivered qty & status will roll back.`
      : `Delete Delivery ${d.deliveryNo} and restore warehouse stock?`;
    if (!confirm(msg)) return;
    try {
      const info = await deleteDeliveryWithSync(d);
      Utils.closeModal();
      Utils.toast(info
        ? `Deleted ${d.deliveryNo} • ${info.invoiceNo} is now ${info.status} (${info.delivered}/${info.ordered})`
        : `Deleted ${d.deliveryNo} & stock restored!`);
      renderDeliveries(container);
    } catch (err) {
      Utils.toast('Delete failed: ' + err.message, 'error');
    }
  };

  const openDeliveryInspector = (d) => {
    if (!d) return;
    const stepIdx = STEPS.indexOf(d.status);
    const nextStep = stepIdx >= 0 && stepIdx < STEPS.length - 1 ? STEPS[stepIdx + 1] : null;
    const linkedSale = sales.find(s => s.invoiceNo === d.refDocNo);

    const sigHtml = d.signatureData
      ? `<div class="bg-slate-50 border rounded-lg p-2 text-center"><img src="${d.signatureData}" class="max-h-28 mx-auto object-contain" /><div class="text-[11px] text-slate-500 mt-1">Signed by: <strong>${d.receiverName || '-'}</strong> (${d.deliveredAt || ''})</div></div>`
      : '<p class="text-slate-400 italic py-4 text-center">Not signed yet — click "E-Sign / POD" below.</p>';

    const photoHtml = d.podPhoto
      ? `<a href="${d.podPhoto}" target="_blank" class="block bg-slate-50 border rounded-lg p-2 text-center"><img src="${d.podPhoto}" class="max-h-28 mx-auto object-contain rounded" /></a>`
      : '<p class="text-slate-400 italic py-4 text-center">No POD photo attached yet.</p>';

    const notesHtml = d.notes ? `<div class="p-3 bg-slate-50 rounded-xl border"><strong>Dispatch Remarks:</strong><br/>${Utils.nl2br(d.notes)}</div>` : '';

    Utils.openModal(`360° Delivery & Waybill Status — ${d.deliveryNo}`, `
      <div class="space-y-4 text-xs">
        <div class="grid grid-cols-5 gap-1.5 text-center">${buildStepBar(stepIdx)}</div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3 p-3.5 bg-slate-50 rounded-xl border">
          <div>
            <div class="text-[10px] font-bold uppercase text-slate-400">Consignee / Delivery Address</div>
            <div class="text-sm font-extrabold text-slate-900 mt-0.5">${d.customerName || '-'}</div>
            <div class="text-slate-600">${d.customerPhone || '-'}</div>
            <div class="text-slate-700 mt-1">${Utils.nl2br(d.address || 'Showroom Pickup')}</div>
          </div>
          <div class="space-y-1">
            <div class="text-[10px] font-bold uppercase text-slate-400">Logistics &amp; Linked Sales Order</div>
            <div>Waybill / AWB: <strong class="font-mono text-blue-700">${d.trackingNo || d.deliveryNo}</strong></div>
            <div>Ref SO: <strong class="font-mono">${d.refDocNo || 'Standalone'}</strong> ${linkedSale ? `<span class="badge bg-blue-100 text-blue-700 ml-1">SO: ${linkedSale.orderStage || linkedSale.deliveryStatus || 'Delivered'}</span>` : ''}</div>
            <div>Method: <strong>${d.method || '-'}</strong> | Driver: <strong>${d.driverName || 'Unassigned'}</strong></div>
            <div>Pieces: <strong>${d.pieces || 1}</strong> | Fee: <strong>${Utils.formatMoney(d.deliveryFee || 0)}</strong> | COD: <strong class="text-rose-600">${Utils.formatMoney(d.codAmount || 0)}</strong></div>
          </div>
        </div>

        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Item Dispatched</th><th class="p-2">Pickup Location</th><th class="p-2 text-right">Qty</th></tr></thead>
            <tbody class="divide-y">${buildManifestRows(d.items)}</tbody>
          </table>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div class="card p-3"><div class="font-bold text-slate-700 mb-2"><i class="fa-solid fa-signature text-blue-600 mr-1"></i> Customer E-Signature</div>${sigHtml}</div>
          <div class="card p-3"><div class="font-bold text-slate-700 mb-2"><i class="fa-solid fa-camera text-emerald-600 mr-1"></i> Attached POD Photo</div>${photoHtml}</div>
        </div>

        ${notesHtml}

        <div class="flex flex-wrap justify-between gap-2 pt-3 border-t">
          <div>${canMod() ? `<button id="insp-d-del" class="btn-danger text-xs"><i class="fa-solid fa-trash"></i> Delete &amp; Rollback SO/Stock</button>` : ''}</div>
          <div class="flex flex-wrap gap-2">
            ${nextStep ? `<button id="insp-d-adv" class="btn-secondary text-xs"><i class="fa-solid fa-forward-step text-blue-600"></i> Mark ${nextStep}</button>` : ''}
            <button id="insp-d-pod" class="btn-primary text-xs bg-emerald-600"><i class="fa-solid fa-signature"></i> E-Sign / POD</button>
            <button id="insp-d-wb" class="btn-primary text-xs bg-amber-500"><i class="fa-solid fa-barcode"></i> DHL Waybill</button>
            ${canMod() ? `<button id="insp-d-ed" class="btn-secondary text-xs"><i class="fa-solid fa-pen"></i> Edit</button>` : ''}
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary text-xs">${i18n.t('cancel')}</button>
          </div>
        </div>
      </div>
    `, 'xl');

    if (nextStep) {
      document.getElementById('insp-d-adv').onclick = async () => {
        d.status = nextStep;
        if (d.status === 'Delivered') d.deliveredAt = new Date().toISOString().replace('T', ' ').slice(0, 16);
        await DB.save('deliveries', d);
        await syncSaleOrderStage(d.refDocNo);
        await Audit.log('DELIVERY_STATUS', 'deliveries', `${d.deliveryNo} -> ${d.status}`);
        Utils.toast(`${d.deliveryNo} marked as ${d.status}`);
        openDeliveryInspector(d);
        renderDeliveries(container);
      };
    }
    document.getElementById('insp-d-pod').onclick = () => { Utils.closeModal(); openPODModal(d); };
    document.getElementById('insp-d-wb').onclick = () => Utils.printDHLWaybill(d, settings);
    if (canMod()) {
      document.getElementById('insp-d-ed').onclick = () => { Utils.closeModal(); openDeliveryModal(d); };
      document.getElementById('insp-d-del').onclick = () => handleDelete(d);
    }
  };

  const openPODModal = (d) => {
    let podPhotoData = d.podPhoto || '';
    const previewHtml = podPhotoData
      ? `<img src="${podPhotoData}" class="w-full h-full object-cover" />`
      : '<i class="fa-solid fa-camera text-slate-300 text-2xl"></i>';

    Utils.openModal(`Customer POD (E-Sign & Photo) — ${d.deliveryNo}`, `
      <form id="f-pod" class="space-y-4" novalidate>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Receiver Full Name *</label><input id="pod-rec" class="input-field" value="${d.receiverName || d.customerName || ''}"></div>
          <div><label class="text-xs font-semibold">Delivery Outcome</label>
            <select id="pod-st" class="input-field"><option value="Delivered" selected>Delivered Successfully</option><option value="Failed">Failed / Reschedule</option></select>
          </div>
        </div>
        <div class="space-y-1.5">
          <div class="flex justify-between items-center">
            <label class="text-xs font-bold text-slate-700"><i class="fa-solid fa-pen-nib text-blue-600 mr-1"></i> Customer E-Signature</label>
            <button type="button" id="btn-clr-sig" class="text-xs text-rose-600 font-semibold hover:underline">Clear Signature</button>
          </div>
          <canvas id="esign-canvas" width="560" height="170" class="esign-pad w-full h-40"></canvas>
        </div>
        <div class="p-3 bg-slate-50 rounded-xl border flex flex-wrap items-center gap-4">
          <div id="pod-img-prev" class="w-24 h-20 rounded-lg bg-white border flex items-center justify-center overflow-hidden shrink-0">${previewHtml}</div>
          <div class="flex-1 space-y-1.5">
            <label class="text-xs font-bold block">Attach Signed Receipt / Package Photo</label>
            <div class="flex gap-2">
              <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-camera"></i> Take / Upload Photo<input type="file" id="pod-photo-file" accept="image/*" capture="environment" class="hidden" /></label>
              <button type="button" id="pod-photo-clr" class="btn-secondary text-xs text-rose-600">Remove</button>
            </div>
          </div>
        </div>
        <div><label class="text-xs font-semibold">Completion Remarks (Paragraph)</label><textarea id="pod-note" rows="2" class="input-field">${d.notes || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary"><i class="fa-solid fa-check-double"></i> Save POD &amp; Complete</button>
        </div>
      </form>
    `, 'lg');

    const canvas = document.getElementById('esign-canvas');
    const ctx = canvas.getContext('2d');
    ctx.strokeStyle = '#0f172a'; ctx.lineWidth = 2.6; ctx.lineCap = 'round'; ctx.lineJoin = 'round';
    let drawing = false, hasDrawn = false;
    if (d.signatureData) {
      const img = new Image();
      img.onload = () => ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      img.src = d.signatureData;
    }
    const getPos = (evt) => {
      const rect = canvas.getBoundingClientRect();
      const touch = evt.touches ? evt.touches[0] : evt;
      return { x: (touch.clientX - rect.left) * (canvas.width / rect.width), y: (touch.clientY - rect.top) * (canvas.height / rect.height) };
    };
    const startDraw = (e) => { e.preventDefault(); drawing = true; hasDrawn = true; const p = getPos(e); ctx.beginPath(); ctx.moveTo(p.x, p.y); };
    const moveDraw = (e) => { if (!drawing) return; e.preventDefault(); const p = getPos(e); ctx.lineTo(p.x, p.y); ctx.stroke(); };
    const stopDraw = () => { drawing = false; };
    canvas.addEventListener('mousedown', startDraw);
    canvas.addEventListener('mousemove', moveDraw);
    canvas.addEventListener('mouseup', stopDraw);
    canvas.addEventListener('mouseleave', stopDraw);
    canvas.addEventListener('touchstart', startDraw, { passive: false });
    canvas.addEventListener('touchmove', moveDraw, { passive: false });
    canvas.addEventListener('touchend', stopDraw);

    document.getElementById('btn-clr-sig').onclick = () => { ctx.clearRect(0, 0, canvas.width, canvas.height); hasDrawn = false; d.signatureData = ''; };
    document.getElementById('pod-photo-file').onchange = async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      podPhotoData = await Utils.compressImage(file, 640, 0.72);
      document.getElementById('pod-img-prev').innerHTML = `<img src="${podPhotoData}" class="w-full h-full object-cover" />`;
    };
    document.getElementById('pod-photo-clr').onclick = () => { podPhotoData = ''; document.getElementById('pod-img-prev').innerHTML = '<i class="fa-solid fa-camera text-slate-300 text-2xl"></i>'; };

    document.getElementById('f-pod').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const rec = document.getElementById('pod-rec').value.trim();
        if (!rec) return Utils.toast('Enter Receiver Name', 'error');
        d.receiverName = rec; d.status = document.getElementById('pod-st').value;
        d.deliveredAt = new Date().toISOString().replace('T', ' ').slice(0, 16);
        d.notes = document.getElementById('pod-note').value.trim();
        if (hasDrawn) d.signatureData = canvas.toDataURL('image/png');
        d.podPhoto = podPhotoData;
        await DB.save('deliveries', d);
        await syncSaleOrderStage(d.refDocNo);
        await Audit.log('DELIVERY_POD_SIGNED', 'deliveries', `${d.deliveryNo} signed by ${d.receiverName}`);
        Utils.closeModal(); Utils.toast('POD & E-Signature saved!'); renderDeliveries(container);
      } catch (err) { Utils.toast('Save failed: ' + err.message, 'error'); }
    };
  };

  const openDeliveryModal = (existing = null) => {
    const defWh = BranchGuard.getDefaultWarehouseId ? BranchGuard.getDefaultWarehouseId(allWarehouses) : (warehouses[0]?.id || '');
    const d = existing || {
      date: Utils.today(), trackingNo: 'AWB' + Date.now().toString().slice(-8),
      refDocNo: '', customerName: '', customerPhone: '', address: '', method: 'Company Delivery Van',
      status: 'Pending', driverName: '', pieces: 1, weightKg: 1, deliveryFee: 0, codAmount: 0,
      receiverName: '', notes: '', items: []
    };
    let manifestLines = JSON.parse(JSON.stringify(existing?.items || []));

    const saleOpts = sales.slice().reverse().map(s => {
      const st = calcStatusFromItems(s.items || []);
      return `<option value="${s.invoiceNo}" ${s.invoiceNo === d.refDocNo ? 'selected' : ''}>${s.invoiceNo} — ${s.customerName} [${st.status}: ${st.delivered}/${st.ordered}]</option>`;
    }).join('');
    const statusOpts = [...STEPS, 'Failed'].map(s => `<option value="${s}" ${s === d.status ? 'selected' : ''}>${s}</option>`).join('');
    const methOpts = ['Company Delivery Van', 'Courier / Express', 'Self-Pickup', 'Cross-Location Pickup'].map(m => `<option value="${m}" ${m === d.method ? 'selected' : ''}>${m}</option>`).join('');

    Utils.openModal(existing ? 'Edit Delivery: ' + d.deliveryNo : 'New Delivery Order & Waybill (Syncs to Sales Order)', `
      <form id="f-del" class="space-y-3" novalidate>
        <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
          <div><label class="text-[11px] font-semibold">Date</label><input id="dl-date" type="date" class="input-field text-xs" value="${d.date}"></div>
          <div><label class="text-[11px] font-semibold">AWB / Barcode</label><input id="dl-trk" class="input-field text-xs font-mono" value="${d.trackingNo || ''}"></div>
          <div><label class="text-[11px] font-semibold">Ref Sales Order (SO)</label>
            <select id="dl-ref" class="input-field text-xs" ${existing ? 'disabled' : ''}><option value="">-- Standalone Delivery --</option>${saleOpts}</select>
          </div>
          <div><label class="text-[11px] font-semibold">Status</label><select id="dl-st" class="input-field text-xs">${statusOpts}</select></div>
        </div>
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Customer Name *</label><input id="dl-cname" class="input-field" value="${d.customerName || ''}"></div>
          <div><label class="text-xs font-semibold">Phone</label><input id="dl-cph" class="input-field" value="${d.customerPhone || ''}"></div>
        </div>
        <div><label class="text-xs font-semibold">Delivery Address (Paragraph)</label><textarea id="dl-addr" rows="2" class="input-field">${d.address || ''}</textarea></div>

        <div class="border rounded-xl overflow-x-auto">
          <div class="px-3 py-2 bg-slate-50 border-b flex flex-wrap justify-between items-center gap-2">
            <span class="text-xs font-bold text-slate-700"><i class="fa-solid fa-boxes-stacked mr-1 text-blue-600"></i> Dispatch Items (Updates Linked Sales Order Delivered Qty)</span>
            ${!existing ? `
              <div class="flex gap-1.5">
                <button type="button" id="dl-scan-item" class="btn-secondary text-[11px] py-1 px-2 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode mr-1"></i>Scan Product</button>
                <button type="button" id="dl-add-item" class="btn-secondary text-[11px] py-1 px-2">+ Add Item</button>
              </div>` : ''}
          </div>
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50/60 border-b text-slate-600">
              <tr><th class="p-2 min-w-[200px]">Product</th><th class="p-2">Pickup WH</th><th class="p-2 text-right">SO Left</th><th class="p-2 text-center w-28">Deliver Qty</th><th class="p-2 w-8"></th></tr>
            </thead>
            <tbody id="dl-items-body" class="divide-y"></tbody>
          </table>
        </div>

        <div class="grid grid-cols-2 md:grid-cols-5 gap-2.5">
          <div><label class="text-[11px] font-semibold">Delivery Option</label><select id="dl-meth" class="input-field text-xs">${methOpts}</select></div>
          <div><label class="text-[11px] font-semibold">Driver / Courier</label><input id="dl-drv" class="input-field text-xs" value="${d.driverName || ''}"></div>
          <div><label class="text-[11px] font-semibold">Pieces</label><input id="dl-pcs" type="number" min="1" class="input-field text-xs" value="${d.pieces || 1}"></div>
          <div><label class="text-[11px] font-semibold">Weight (kg)</label><input id="dl-wt" type="number" step="any" min="0" class="input-field text-xs" value="${d.weightKg || 1}"></div>
          <div><label class="text-[11px] font-semibold">Delivery Fee</label><input id="dl-fee" type="number" min="0" class="input-field text-xs" value="${d.deliveryFee || 0}"></div>
        </div>
        <div><label class="text-[11px] font-semibold">Dispatch Remarks (Paragraph)</label><textarea id="dl-note" rows="2" class="input-field">${d.notes || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" id="btn-dl-sub" class="btn-primary"><i class="fa-solid fa-check"></i> Save &amp; Sync SO</button>
        </div>
      </form>`, 'xl');

    const syncPieces = () => {
      const tot = manifestLines.reduce((a, x) => a + Number(x.qty || 0), 0);
      if (tot > 0) document.getElementById('dl-pcs').value = tot;
    };

    const renderManifestEditor = () => {
      const tbody = document.getElementById('dl-items-body');
      const isLinkedSO = !!document.getElementById('dl-ref').value;
      if (!manifestLines.length) {
        tbody.innerHTML = `<tr><td colspan="5" class="p-3 text-center text-slate-400">Select a Reference Sales Order to auto-load remaining items, or click "+ Add Item" / "Scan Product".</td></tr>`;
        return;
      }
      tbody.innerHTML = manifestLines.map((it, idx) => {
        const prod = products.find(p => p.id === it.productId);
        const maxRem = it.maxRem !== undefined ? Number(it.maxRem) : '';
        const prodCell = (!existing && !isLinkedSO)
          ? `<select data-dlprod="${idx}" class="input-field text-xs py-1">${products.map(p => `<option value="${p.id}" ${p.id === it.productId ? 'selected' : ''}>${p.name} (${p.sku})</option>`).join('')}</select>`
          : `<span class="font-semibold">${it.name || prod?.name || ''}</span>`;
        return `<tr>
          <td class="p-1.5">${prodCell}</td>
          <td class="p-1.5">
            <select data-dlwh="${idx}" class="input-field text-xs py-1" ${existing ? 'disabled' : ''}>
              ${warehouses.map(w => `<option value="${w.id}" ${w.id === it.warehouseId ? 'selected' : ''}>${w.code || w.name} (Stk: ${Number(prod?.stock?.[w.id] || 0)})</option>`).join('')}
            </select>
          </td>
          <td class="p-2 text-right font-bold text-amber-700">${maxRem !== '' ? maxRem : '-'}</td>
          <td class="p-1.5"><input type="number" min="0" ${maxRem !== '' ? `max="${maxRem}"` : ''} step="any" value="${it.qty}" data-dlq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto" ${existing ? 'disabled' : ''}></td>
          <td class="p-1.5 text-center">${!existing ? `<button type="button" data-dlrm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button>` : ''}</td>
        </tr>`;
      }).join('');

      tbody.querySelectorAll('[data-dlprod]').forEach(el => el.onchange = () => {
        const idx = Number(el.dataset.dlprod);
        const p = products.find(x => x.id === el.value);
        if (!p) return;
        manifestLines[idx].productId = p.id;
        manifestLines[idx].name = p.name;
        manifestLines[idx].cost = Number(p.cost || 0);
        renderManifestEditor();
      });
      tbody.querySelectorAll('[data-dlwh]').forEach(el => el.onchange = () => {
        const idx = Number(el.dataset.dlwh);
        manifestLines[idx].warehouseId = el.value;
        manifestLines[idx].warehouseName = warehouses.find(w => w.id === el.value)?.name || el.value;
      });
      tbody.querySelectorAll('[data-dlq]').forEach(el => el.oninput = () => {
        const idx = Number(el.dataset.dlq);
        manifestLines[idx].qty = Math.max(0, Number(el.value) || 0);
        syncPieces();
      });
      tbody.querySelectorAll('[data-dlrm]').forEach(el => el.onclick = () => {
        manifestLines.splice(Number(el.dataset.dlrm), 1);
        renderManifestEditor();
        syncPieces();
      });
    };

    const loadFromRefSale = () => {
      if (existing) { renderManifestEditor(); return; }
      const s = sales.find(x => x.invoiceNo === document.getElementById('dl-ref').value);
      if (!s) { manifestLines = []; renderManifestEditor(); return; }
      const cust = customers.find(c => c.id === s.customerId || c.name === s.customerName);
      document.getElementById('dl-cname').value = s.customerName || '';
      document.getElementById('dl-cph').value = cust?.phone || '';
      document.getElementById('dl-addr').value = s.deliveryAddress || cust?.address || '';
      document.getElementById('dl-fee').value = s.deliveryFee || 0;
      manifestLines = (s.items || []).map((it, idx) => {
        const ord = Number(it.qty || 0);
        const del = it.deliveredQty !== undefined ? Number(it.deliveredQty) : ord;
        const rem = Math.max(0, ord - del);
        return {
          lineIndex: idx, productId: it.productId, name: it.name,
          warehouseId: it.warehouseId || defWh, warehouseName: it.warehouseName || '',
          maxRem: rem, qty: rem, cost: Number(it.cost || 0)
        };
      }).filter(x => x.maxRem > 0);
      syncPieces();
      renderManifestEditor();
    };

    document.getElementById('dl-ref').onchange = loadFromRefSale;
    const addBtn = document.getElementById('dl-add-item');
    if (addBtn) {
      addBtn.onclick = () => {
        if (!products.length) return Utils.toast('Add products first', 'error');
        const p = products[0];
        manifestLines.push({ productId: p.id, name: p.name, warehouseId: defWh, warehouseName: warehouses.find(w => w.id === defWh)?.name || defWh, qty: 1, cost: Number(p.cost || 0) });
        renderManifestEditor();
        syncPieces();
      };
    }

    const scanBtn = document.getElementById('dl-scan-item');
    if (scanBtn) {
      scanBtn.onclick = () => runScan((code) => {
        const hit = findProdByCode(products, code);
        if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');
        const isLinkedSO = !!document.getElementById('dl-ref').value;
        const ex = manifestLines.find(l => l.productId === hit.id);

        if (isLinkedSO) {
          if (!ex) return Utils.toast(`${hit.name} is not in this Sales Order's remaining items`, 'error');
          const max = Number(ex.maxRem ?? ex.qty);
          ex.qty = Math.min(max, Number(ex.qty || 0) + 1);
          Utils.toast(`${hit.name}: Deliver Qty = ${ex.qty} / ${max}`);
        } else if (ex) {
          ex.qty = Number(ex.qty || 0) + 1;
          Utils.toast(`+1 Qty: ${hit.name} (Total: ${ex.qty})`);
        } else {
          manifestLines.push({ productId: hit.id, name: hit.name, warehouseId: defWh, warehouseName: warehouses.find(w => w.id === defWh)?.name || defWh, qty: 1, cost: Number(hit.cost || 0) });
          Utils.toast(`Added: ${hit.name}`);
        }
        renderManifestEditor();
        syncPieces();
      });
    }

    loadFromRefSale();

    document.getElementById('f-del').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('btn-dl-sub');
      try {
        const cname = document.getElementById('dl-cname').value.trim();
        if (!cname) return Utils.toast('Enter Customer Name', 'error');
        const refNo = document.getElementById('dl-ref').value;
        const sale = sales.find(s => s.invoiceNo === refNo);
        const deliveryNo = existing?.deliveryNo || Utils.genDocNo('DEL');

        let batchCogs = existing?.fifoCogs || 0;
        let batchBreakdown = existing?.fifoBreakdown || [];
        let finalItems = existing?.items || [];

        if (!existing) {
          const activeLines = manifestLines.filter(x => x.productId && Number(x.qty) > 0);
          if (refNo && !activeLines.length) {
            return Utils.toast('Enter Deliver Qty > 0 for at least one item to sync Sales Order', 'error');
          }
          const freshProds = await DB.getAll('products');
          batchCogs = 0;
          batchBreakdown = [];
          finalItems = [];

          for (const it of activeLines) {
            const dq = Number(it.qty);
            if (it.maxRem !== undefined && dq > Number(it.maxRem)) {
              return Utils.toast(`Cannot deliver more than remaining (${it.maxRem}) for ${it.name}`, 'error');
            }
            const prod = freshProds.find(p => p.id === it.productId);
            const whId = it.warehouseId || defWh;
            BranchGuard.assertWarehouseAccess?.(whId);
            if (Number(prod?.stock?.[whId] || 0) < dq) {
              return Utils.toast(`Insufficient stock of ${it.name} in selected warehouse!`, 'error');
            }
            const fRes = await FIFO.consume({ productId: it.productId, warehouseId: whId, qty: dq, fallbackCost: prod?.cost || it.cost || 0 });
            batchCogs += fRes.totalCost;
            batchBreakdown.push(...fRes.breakdown);
            if (prod) {
              prod.stock = prod.stock || {};
              prod.stock[whId] = Number(prod.stock[whId] || 0) - dq;
              await DB.save('products', prod);
            }
            finalItems.push({
              lineIndex: it.lineIndex, productId: it.productId, name: prod?.name || it.name,
              warehouseId: whId, warehouseName: warehouses.find(w => w.id === whId)?.name || whId,
              qty: dq, cost: fRes.avgUnitCost || Number(prod?.cost || it.cost || 0)
            });
          }
        }

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Saving...`;

        const savedDel = await DB.save('deliveries', {
          ...d,
          deliveryNo, date: document.getElementById('dl-date').value || Utils.today(),
          trackingNo: document.getElementById('dl-trk').value.trim() || deliveryNo,
          refDocNo: refNo, customerName: cname,
          customerPhone: document.getElementById('dl-cph').value.trim(),
          address: document.getElementById('dl-addr').value.trim(),
          method: document.getElementById('dl-meth').value,
          status: document.getElementById('dl-st').value,
          driverName: document.getElementById('dl-drv').value.trim(),
          pieces: Number(document.getElementById('dl-pcs').value) || 1,
          weightKg: Number(document.getElementById('dl-wt').value) || 0,
          deliveryFee: Number(document.getElementById('dl-fee').value) || 0,
          codAmount: existing?.codAmount ?? Number(sale?.dueAmount || 0),
          notes: document.getElementById('dl-note').value.trim(),
          items: finalItems, fifoCogs: batchCogs, fifoBreakdown: batchBreakdown,
          warehouseId: finalItems[0]?.warehouseId || d.warehouseId || defWh,
          isCrossLocation: existing ? existing.isCrossLocation : (new Set(finalItems.map(x => x.warehouseId)).size > 1)
        });

        const syncedSale = !existing ? await syncSaleFromDelivery(savedDel) : null;
        if (existing && refNo) await syncSaleOrderStage(refNo);

        await Audit.log(existing ? 'DELIVERY_EDITED' : 'DELIVERY_CREATED', 'deliveries', `${deliveryNo}${syncedSale ? ` -> ${syncedSale.invoiceNo} (${syncedSale.status})` : ''}`);
        Utils.closeModal();
        Utils.toast(syncedSale
          ? `Saved ${deliveryNo} • ${syncedSale.invoiceNo} updated to ${syncedSale.orderStage || syncedSale.status} (${syncedSale.delivered}/${syncedSale.ordered})!`
          : `Delivery ${deliveryNo} saved!`);
        renderDeliveries(container);
      } catch (err) {
        btn.disabled = false;
        btn.innerHTML = `<i class="fa-solid fa-check"></i> Save &amp; Sync SO`;
        Utils.toast('Save failed: ' + err.message, 'error');
      }
    };
  };

  const draw = () => {
    const flt = document.getElementById('del-flt').value;
    const q = document.getElementById('del-q').value.trim().toLowerCase();
    const list = deliveries.filter(d => {
      if (flt && d.status !== flt) return false;
      if (!q) return true;
      return `${d.deliveryNo} ${d.trackingNo || ''} ${d.refDocNo || ''} ${d.customerName || ''} ${d.driverName || ''}`.toLowerCase().includes(q);
    }).slice().reverse();

    const tbody = document.getElementById('del-tbody');
    if (!list.length) {
      tbody.innerHTML = '<tr><td colspan="7" class="p-8 text-center text-slate-400">No delivery orders found.</td></tr>';
      return;
    }

    tbody.innerHTML = list.map(d => {
      const stBadge = STATUS_STYLE[d.status] || 'bg-slate-100';
      const qtySum = (d.items || []).reduce((a, i) => a + Number(i.qty || 0), 0) || Number(d.pieces || 0);
      const podHtml = d.signatureData
        ? '<span class="badge bg-emerald-100 text-emerald-700"><i class="fa-solid fa-signature mr-1"></i>Signed</span>'
        : '<span class="badge bg-slate-100 text-slate-400">Unsigned</span>';
      const photoIcon = d.podPhoto ? ' <span class="badge bg-blue-100 text-blue-700"><i class="fa-solid fa-image"></i></span>' : '';
      const modBtns = canMod()
        ? `<button data-ed-d="${d.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-d="${d.id}" class="text-rose-600 px-1">Delete</button>`
        : '';

      return `<tr class="clickable-row" data-insp-d="${d.id}">
        <td class="p-3"><div class="font-mono font-bold text-slate-800">${d.deliveryNo}</div><div class="font-mono text-[10px] text-amber-700"><i class="fa-solid fa-barcode mr-1"></i>${d.trackingNo || d.deliveryNo}</div></td>
        <td class="p-3"><div>${d.date}</div><div class="font-mono text-[10px] text-blue-600 font-semibold">${d.refDocNo || '-'}</div></td>
        <td class="p-3"><div class="font-semibold">${d.customerName || '-'}</div><div class="text-[11px] text-slate-500">${d.items?.length || 0} item(s) • <strong>${qtySum} pcs</strong></div></td>
        <td class="p-3"><div>${d.method || '-'}</div><div class="text-[11px] text-slate-400">${d.driverName || 'Unassigned'}</div></td>
        <td class="p-3"><span class="badge ${stBadge}">${d.status || 'Pending'}</span></td>
        <td class="p-3 whitespace-nowrap">${podHtml}${photoIcon}</td>
        <td class="p-3 text-right whitespace-nowrap space-x-1">
          <button data-pod-d="${d.id}" class="px-2 py-1 bg-emerald-600 text-white rounded text-[11px]" title="E-Sign & POD"><i class="fa-solid fa-signature"></i></button>
          <button data-wb-d="${d.id}" class="px-2 py-1 bg-amber-500 text-white rounded text-[11px]" title="DHL Waybill"><i class="fa-solid fa-barcode"></i></button>
          ${modBtns}
        </td>
      </tr>`;
    }).join('');

    tbody.querySelectorAll('[data-insp-d]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openDeliveryInspector(deliveries.find(x => x.id === tr.dataset.inspD)); });
    tbody.querySelectorAll('[data-pod-d]').forEach(b => b.onclick = () => openPODModal(deliveries.find(x => x.id === b.dataset.podD)));
    tbody.querySelectorAll('[data-wb-d]').forEach(b => b.onclick = () => Utils.printDHLWaybill(deliveries.find(x => x.id === b.dataset.wbD), settings));
    tbody.querySelectorAll('[data-ed-d]').forEach(b => b.onclick = () => openDeliveryModal(deliveries.find(x => x.id === b.dataset.edD)));
    tbody.querySelectorAll('[data-dl-d]').forEach(b => b.onclick = () => handleDelete(deliveries.find(x => x.id === b.dataset.dlD)));
    Utils.enableTableSort?.(container);
  };

  document.getElementById('del-flt').onchange = draw;
  document.getElementById('del-q').oninput = draw;
  document.getElementById('btn-new-del').onclick = () => openDeliveryModal();
  document.getElementById('btn-scan-wb').onclick = () => {
    runScan((code) => {
      const hit = deliveries.find(d => (d.trackingNo || '').toLowerCase() === code.toLowerCase() || d.deliveryNo.toLowerCase() === code.toLowerCase() || (d.refDocNo || '').toLowerCase() === code.toLowerCase());
      if (hit) openDeliveryInspector(hit);
      else Utils.toast(`Waybill "${code}" not found`, 'error');
    });
  };
  document.getElementById('btn-exp-del').onclick = () => ExcelTool.exportJSON(deliveries.map(d => ({
    DO: d.deliveryNo, TrackingAWB: d.trackingNo, Date: d.date, RefInvoice: d.refDocNo, Customer: d.customerName,
    Method: d.method, Driver: d.driverName, Status: d.status, Signed: d.signatureData ? 'Yes' : 'No', Receiver: d.receiverName || '', Fee: d.deliveryFee
  })), `Deliveries_Waybills_${Utils.today()}.xlsx`, 'Deliveries');
  document.getElementById('inp-imp-del').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) if (r.CustomerName || r.Customer) {
      await DB.save('deliveries', { deliveryNo: Utils.genDocNo('DEL'), trackingNo: r.TrackingAWB || ('AWB' + Date.now().toString().slice(-8)), date: r.Date || Utils.today(), refDocNo: r.RefInvoice || '', customerName: r.CustomerName || r.Customer, customerPhone: r.Phone || '', address: r.Address || '', method: r.Method || 'Company Delivery Van', status: r.Status || 'Pending', driverName: r.Driver || '', deliveryFee: Number(r.Fee) || 0, items: [] });
    }
    renderDeliveries(container);
  });
  draw();
}
// === END OF deliveries.js ===