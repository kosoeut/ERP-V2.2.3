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

function getSaleStats(sale) {
  const items = (sale.items || []).map(i => ({ ...i, qty: Number(i.qty || 0), deliveredQty: i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0) }));
  const ordered = items.reduce((a, i) => a + i.qty, 0), delivered = items.reduce((a, i) => a + i.deliveredQty, 0), remaining = Math.max(0, ordered - delivered);
  return { items, ordered, delivered, remaining, status: delivered <= 0 ? 'Pending' : (delivered >= ordered ? 'Delivered' : 'Partial') };
}

// Explodes BOM lines on a Sales Order into Component Parts for Delivery
function expandSaleItemsToDeliveryLines(sale, products = [], warehouses = []) {
  if (!sale) return [];
  const st = getSaleStats(sale);
  const out = [];
  st.items.forEach((it, idx) => {
    const rem = Math.max(0, it.qty - it.deliveredQty);
    if (rem <= 0) return;
    const prod = products.find(p => p.id === it.productId);
    const baseWh = it.warehouseId || sale.warehouseId || warehouses[0]?.id || '';

    if (prod?.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
      prod.bom.forEach(comp => {
        const raw = products.find(x => x.id === comp.productId);
        const perSet = Number(comp.qty || 1);
        const compQty = +(perSet * rem).toFixed(4);
        if (compQty <= 0) return;
        out.push({
          lineIndex: idx,
          productId: comp.productId,
          sku: raw?.sku || '',
          name: raw?.name || comp.productId,
          fromBomName: prod.name || it.name || '',
          compQtyPerSet: perSet,
          bomSetQty: rem,
          warehouseId: baseWh,
          qty: compQty,
          cost: Number(raw?.cost || 0)
        });
      });
    } else {
      out.push({
        lineIndex: idx,
        productId: it.productId,
        sku: it.sku || prod?.sku || '',
        name: it.name || prod?.name || '',
        fromBomName: '',
        compQtyPerSet: 1,
        bomSetQty: 0,
        warehouseId: baseWh,
        qty: rem,
        cost: Number(it.cost || prod?.cost || 0)
      });
    }
  });
  return out;
}

async function applyDeliveryItemsToStockAndFifo(items, multiplier, refNo, sourceTag, date = Utils.today(), existingFifoBreakdown = []) {
  const freshProds = await DB.getAll('products');
  let totalCogs = 0; const breakdown = [];

  if (multiplier > 0 && Array.isArray(existingFifoBreakdown) && existingFifoBreakdown.length) {
    await FIFO.reverseConsumption(existingFifoBreakdown);
  }

  for (const it of (items || [])) {
    const qty = Number(it.qty || 0);
    if (qty <= 0 || !it.productId || !it.warehouseId) continue;
    const prod = freshProds.find(p => p.id === it.productId);
    if (multiplier < 0) {
      const fRes = await FIFO.consume({ productId: it.productId, warehouseId: it.warehouseId, qty, fallbackCost: Number(prod?.cost || it.cost || 0) });
      totalCogs += fRes.totalCost; breakdown.push(...fRes.breakdown); it.cost = fRes.avgUnitCost;
      if (prod) {
        prod.stock = prod.stock || {};
        prod.stock[it.warehouseId] = Math.max(0, Number(prod.stock[it.warehouseId] || 0) - qty);
        if (it.binId) WMSEngine.adjustProductBinStock(prod, it.warehouseId, it.binId, -qty);
        await DB.save('products', prod);
      }
    } else {
      if (prod) {
        prod.stock = prod.stock || {};
        prod.stock[it.warehouseId] = Number(prod.stock[it.warehouseId] || 0) + qty;
        if (it.binId) WMSEngine.adjustProductBinStock(prod, it.warehouseId, it.binId, qty);
        await DB.save('products', prod);
      }
      if (!Array.isArray(existingFifoBreakdown) || !existingFifoBreakdown.length) {
        await FIFO.addLayer({ productId: it.productId, warehouseId: it.warehouseId, qty, unitCost: Number(it.cost || prod?.cost || 0), date, refNo, source: sourceTag });
      }
    }
  }
  return { totalCogs, breakdown };
}

async function syncSaleWithDeliveryItems(saleId, deltaItems, sign, extraCogs = 0, extraBreakdown = []) {
  if (!saleId || !(deltaItems || []).length) return null;
  const [sales, deliveries, picklists, products] = await Promise.all([
    DB.getAll('sales'), DB.getAll('deliveries'), DB.getAll('picklists').catch(() => []), DB.getAll('products').catch(() => [])
  ]);
  const sale = sales.find(s => s.id === saleId || s.invoiceNo === saleId);
  if (!sale || !Array.isArray(sale.items)) return null;

  sale.items = sale.items.map(i => ({ ...i, deliveredQty: i.deliveredQty !== undefined ? Number(i.deliveredQty) : Number(i.qty || 0) }));
  const bomSetsByLine = {};

  for (const di of deltaItems) {
    let rem = Number(di.qty || 0);
    if (rem <= 0) continue;

    const targetLine = di.lineIndex !== undefined ? sale.items[di.lineIndex] : null;
    const targetProd = targetLine ? products.find(p => p.id === targetLine.productId) : null;

    // BOM line synced via component parts: collect sets per component and apply min sets once per BOM line
    if ((di.fromBomName || targetProd?.type === 'bom') && targetLine) {
      let perSet = Number(di.compQtyPerSet || 0);
      if (!perSet && targetProd?.bom?.length) {
        const comp = targetProd.bom.find(c => c.productId === di.productId);
        perSet = Number(comp?.qty || 0);
      }
      const impliedSets = perSet > 0 ? (rem / perSet) : Number(di.bomSetQty || rem);
      bomSetsByLine[di.lineIndex] = bomSetsByLine[di.lineIndex] || [];
      bomSetsByLine[di.lineIndex].push(impliedSets);
      continue;
    }

    if (targetLine && targetLine.productId === di.productId) {
      targetLine.deliveredQty = sign > 0
        ? Math.min(Number(targetLine.qty || 0), Number(targetLine.deliveredQty || 0) + rem)
        : Math.max(0, Number(targetLine.deliveredQty || 0) - rem);
      rem = 0;
    }
    if (rem > 0) {
      for (const ln of sale.items) {
        if (rem <= 0) break;
        if (ln.productId === di.productId) {
          if (sign > 0) {
            const space = Math.max(0, Number(ln.qty || 0) - Number(ln.deliveredQty || 0));
            const add = Math.min(space, rem);
            ln.deliveredQty = Number(ln.deliveredQty || 0) + add;
            rem -= add;
          } else {
            const dec = Math.min(Number(ln.deliveredQty || 0), rem);
            ln.deliveredQty = Math.max(0, Number(ln.deliveredQty || 0) - dec);
            rem -= dec;
          }
        }
      }
    }
  }

  for (const [idxStr, setsList] of Object.entries(bomSetsByLine)) {
    const ln = sale.items[Number(idxStr)];
    if (!ln || !setsList.length) continue;
    const setsDelta = Math.round(Math.min(...setsList) * 1000) / 1000;
    ln.deliveredQty = sign > 0
      ? Math.min(Number(ln.qty || 0), Number(ln.deliveredQty || 0) + setsDelta)
      : Math.max(0, Number(ln.deliveredQty || 0) - setsDelta);
  }

  const st = getSaleStats(sale);
  sale.deliveryStatus = st.status;
  if (sign > 0) {
    sale.fifoCogs = Number(sale.fifoCogs || 0) + extraCogs;
    sale.fifoBreakdown = [...(sale.fifoBreakdown || []), ...extraBreakdown];
    sale.orderStage = 'Shipped';
  } else {
    sale.fifoCogs = Math.max(0, Number(sale.fifoCogs || 0) - extraCogs);
    sale.orderStage = StockControl.resolveSalesStage(sale, picklists, deliveries);
  }
  await DB.save('sales', sale);
  return { invoiceNo: sale.invoiceNo, status: st.status, orderStage: sale.orderStage, delivered: st.delivered, ordered: st.ordered };
}

async function rollbackDeliveryAndSync(delivery) {
  if (!delivery) return null;
  await applyDeliveryItemsToStockAndFifo(
    delivery.items || [], 1, `REV-${delivery.deliveryNo}`, 'DELIVERY_DELETED',
    delivery.date || Utils.today(), delivery.fifoBreakdown || []
  );
  await WMSEngine.removeLogsByRef(delivery.deliveryNo);
  await DB.remove('deliveries', delivery.id);
  const info = delivery.refDocNo
    ? await syncSaleWithDeliveryItems(delivery.refDocNo, delivery.items || [], -1, Number(delivery.fifoCogs || 0))
    : null;
  await Audit.log('DELIVERY_DELETED', 'deliveries', `Deleted ${delivery.deliveryNo}`);
  return info;
}

export async function renderDeliveries(container) {
  const [allDeliveries, allSales, products, allWarehouses, settingsList] = await Promise.all([
    DB.getAll('deliveries'), DB.getAll('sales'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const deliveries = BranchGuard.filterRecords(allDeliveries);
  const sales = BranchGuard.filterRecords(allSales);
  const settings = settingsList[0] || {};
  const docModeLabel = (settings.printConfig?.deliveryDocType === 'delivery_note') ? 'Delivery Note (Letterhead)' : 'Waybill (DHL Style)';

  // Physical non-BOM items (Standalone Products + Component Parts) for dispatch
  const physicalProducts = products.filter(p => p.type !== 'bom');

  const openSOs = sales.filter(s => getSaleStats(s).remaining > 0);
  const totalRemPcs = openSOs.reduce((a, s) => a + getSaleStats(s).remaining, 0);
  const partialSOs = openSOs.filter(s => getSaleStats(s).status === 'Partial').length;
  const activeTransits = deliveries.filter(d => d.status === 'Pending' || d.status === 'Dispatched' || d.status === 'In Transit').length;
  const codPending = deliveries.filter(d => d.status !== 'Delivered').reduce((a, d) => a + Number(d.codAmount || 0), 0);

  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Pending / Partial SOs</p><p class="text-xl font-bold text-amber-600">${openSOs.length} <span class="text-xs text-blue-600">(${partialSOs} partial)</span></p><p class="text-[10px] text-slate-400">${totalRemPcs} pcs left to deliver</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Active Dispatches</p><p class="text-xl font-bold text-blue-600">${activeTransits}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Completed Deliveries</p><p class="text-xl font-bold text-emerald-600">${deliveries.filter(d => d.status === 'Delivered').length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Pending COD Collection</p><p class="text-xl font-bold text-indigo-600">${Utils.formatMoney(codPending)}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2 items-center">
        <button id="btn-new-del" class="btn-primary"><i class="fa-solid fa-truck-fast"></i> New Delivery / Dispatch</button>
        <button id="btn-exp-del" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <span class="badge bg-slate-100 text-slate-700 border py-1.5 px-2.5"><i class="fa-solid fa-file-lines mr-1 text-blue-600"></i>Print Mode: <strong class="ml-1">${docModeLabel}</strong></span>
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="del-page-size" class="input-field w-24 text-xs"><option value="25">25 / pg</option><option value="50" selected>50 / pg</option><option value="100">100 / pg</option><option value="99999">All</option></select>
        <select id="del-st-flt" class="input-field w-36 text-xs"><option value="">All Status</option><option value="Pending">Pending</option><option value="Dispatched">Dispatched</option><option value="In Transit">In Transit</option><option value="Delivered">Delivered</option></select>
        <input id="del-search" class="input-field w-44 sm:w-52 text-xs" placeholder="Search DO, Tracking, Ref..." />
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600"><tr><th class="p-3">DO / Tracking</th><th class="p-3">Ref SO</th><th class="p-3">Consignee</th><th class="p-3">Method &amp; Driver</th><th class="p-3">Status</th><th class="p-3 text-right">COD</th><th class="p-3 text-right">Actions</th></tr></thead>
          <tbody id="del-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="del-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>`;

  const openDeliveryModal = (existing = null) => {
    const isEdit = !!existing;
    const defaultSale = !isEdit && openSOs.length ? openSOs[0] : null;
    const defaultExpanded = defaultSale ? expandSaleItemsToDeliveryLines(defaultSale, products, warehouses) : [];
    const d = existing || {
      date: Utils.today(),
      refDocNo: defaultSale?.invoiceNo || '',
      customerName: defaultSale?.customerName || '',
      customerPhone: '',
      address: defaultSale?.deliveryAddress || '',
      method: defaultSale?.deliveryMethod || 'Company Delivery Van',
      driverName: '',
      deliveryFee: 0,
      codAmount: Number(defaultSale?.dueAmount || 0),
      pieces: defaultExpanded.reduce((a, x) => a + Number(x.qty || 0), 0) || 1,
      weightKg: 1,
      status: 'Pending',
      notes: '',
      items: defaultExpanded
    };
    let lines = JSON.parse(JSON.stringify(d.items || []));

    const refOptions = [
      `<option value="">-- Standalone / Manual --</option>`,
      ...openSOs.map(s => {
        const st = getSaleStats(s);
        return `<option value="${s.invoiceNo}" ${s.invoiceNo === d.refDocNo ? 'selected' : ''}>${s.invoiceNo} — ${s.customerName} (${st.delivered}/${st.ordered} del, ${st.remaining} left)</option>`;
      }),
      ...(isEdit && d.refDocNo && !openSOs.some(s => s.invoiceNo === d.refDocNo)
        ? [`<option value="${d.refDocNo}" selected>${d.refDocNo} — ${d.customerName} (Linked)</option>`]
        : [])
    ].join('');

    Utils.openModal(isEdit ? `Edit Delivery: ${d.deliveryNo}` : 'Create Delivery / Dispatch', `
      <form id="f-del" class="space-y-3" novalidate>
        <div class="grid grid-cols-2 md:grid-cols-3 gap-3">
          <div><label class="text-[11px] font-semibold">Date</label><input id="dl-date" type="date" class="input-field text-xs" value="${d.date}"></div>
          <div><label class="text-[11px] font-semibold">Ref Sales Order (Partial Allowed)</label><select id="dl-ref" class="input-field text-xs" ${isEdit ? 'disabled' : ''}>${refOptions}</select></div>
          <div><label class="text-[11px] font-semibold">Status</label><select id="dl-st" class="input-field text-xs"><option value="Pending" ${d.status === 'Pending' ? 'selected' : ''}>Pending</option><option value="Dispatched" ${d.status === 'Dispatched' ? 'selected' : ''}>Dispatched</option><option value="In Transit" ${d.status === 'In Transit' ? 'selected' : ''}>In Transit</option><option value="Delivered" ${d.status === 'Delivered' ? 'selected' : ''}>Delivered</option></select></div>
          <div><label class="text-[11px] font-semibold">Consignee Name *</label><input id="dl-cust" class="input-field text-xs" value="${d.customerName}"></div>
          <div><label class="text-[11px] font-semibold">Phone</label><input id="dl-ph" class="input-field text-xs" value="${d.customerPhone || ''}"></div>
          <div><label class="text-[11px] font-semibold">Delivery Option</label><select id="dl-meth" class="input-field text-xs"><option value="Company Delivery Van" ${d.method === 'Company Delivery Van' ? 'selected' : ''}>Company Delivery Van</option><option value="Self-Pickup" ${d.method === 'Self-Pickup' ? 'selected' : ''}>Self-Pickup</option><option value="Cross-Location Pickup" ${d.method === 'Cross-Location Pickup' ? 'selected' : ''}>Cross-Location Pickup</option><option value="Courier / Express" ${d.method === 'Courier / Express' ? 'selected' : ''}>Courier / Express</option></select></div>
          <div><label class="text-[11px] font-semibold">Driver / Courier</label><input id="dl-drv" class="input-field text-xs" value="${d.driverName || ''}"></div>
          <div><label class="text-[11px] font-semibold">COD Amount</label><input id="dl-cod" type="number" min="0" step="any" class="input-field text-xs" value="${d.codAmount || 0}"></div>
          <div><label class="text-[11px] font-semibold">Pieces</label><input id="dl-pcs" type="number" min="1" class="input-field text-xs" value="${d.pieces || 1}"></div>
        </div>
        <div><label class="text-[11px] font-semibold">Delivery Address</label><textarea id="dl-addr" rows="2" class="input-field text-xs">${d.address || ''}</textarea></div>
        <div class="flex flex-wrap justify-between items-center gap-2 pt-2 border-t">
          <span id="dl-items-hint" class="text-xs font-bold text-slate-700">Items to Dispatch</span>
          <div class="flex gap-1.5">
            <button type="button" id="dl-scan" class="btn-secondary text-xs py-1 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan (+1)</button>
            <button type="button" id="dl-add-item" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Item</button>
          </div>
        </div>
        <div class="border rounded-xl overflow-x-auto max-h-56"><table class="w-full text-xs text-left"><thead class="bg-slate-50 border-b"><tr><th class="p-2">Product / Component Part</th><th class="p-2">Pickup WH</th><th class="p-2 text-right">Left</th><th class="p-2 w-24 text-center">Deliver Qty</th><th class="p-2 w-8"></th></tr></thead><tbody id="dl-items-body" class="divide-y"></tbody></table></div>
        <div><label class="text-[11px] font-semibold">Dispatch Remarks</label><textarea id="dl-notes" rows="2" class="input-field text-xs">${d.notes || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" id="btn-dl-submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Delivery</button></div>
      </form>`, 'xl');

    const getRemFor = (invNo, line) => {
      if (!invNo) return Infinity;
      const sale = sales.find(s => s.invoiceNo === invNo);
      if (!sale) return Infinity;
      const st = getSaleStats(sale);
      const soLine = line.lineIndex !== undefined ? st.items[line.lineIndex] : null;
      const soProd = soLine ? products.find(p => p.id === soLine.productId) : null;

      if ((line.fromBomName || soProd?.type === 'bom') && soLine) {
        let perSet = Number(line.compQtyPerSet || 0);
        if (!perSet && soProd?.bom?.length) {
          perSet = Number(soProd.bom.find(c => c.productId === line.productId)?.qty || 1);
        }
        const remSets = Math.max(0, soLine.qty - soLine.deliveredQty);
        const origPartQty = isEdit
          ? (d.items || []).filter(x => x.productId === line.productId && x.lineIndex === line.lineIndex).reduce((a, b) => a + Number(b.qty || 0), 0)
          : 0;
        return +(remSets * (perSet || 1)).toFixed(4) + origPartQty;
      }

      if (soLine && soLine.productId === line.productId) {
        return Math.max(0, soLine.qty - soLine.deliveredQty) + (isEdit ? (d.items || []).filter(x => x.productId === line.productId && x.lineIndex === line.lineIndex).reduce((a, b) => a + Number(b.qty || 0), 0) : 0);
      }
      return st.items.filter(i => i.productId === line.productId).reduce((a, i) => a + Math.max(0, i.qty - i.deliveredQty), 0) + (isEdit ? (d.items || []).filter(x => x.productId === line.productId).reduce((a, b) => a + Number(b.qty || 0), 0) : 0);
    };

    const renderLines = () => {
      const invNo = document.getElementById('dl-ref').value, tbody = document.getElementById('dl-items-body');
      document.getElementById('dl-items-hint').textContent = invNo
        ? `Items from ${invNo} (BOMs auto-exploded to Component Parts)`
        : 'Standalone Dispatch Items (Products & Parts — Deducts Stock & FIFO)';
      tbody.innerHTML = !lines.length ? `<tr><td colspan="5" class="p-4 text-center text-slate-400">No items added.</td></tr>` :
        lines.map((l, idx) => {
          const prod = products.find(p => p.id === l.productId);
          const rem = getRemFor(invNo, l);
          const pickerPool = (prod && !physicalProducts.some(x => x.id === prod.id))
            ? [prod, ...physicalProducts]
            : physicalProducts;
          return `<tr>
            <td class="p-1.5">
              <select data-dlp="${idx}" class="input-field line-prod-select text-xs py-1">
                ${pickerPool.map(p => `<option value="${p.id}" ${p.id === l.productId ? 'selected' : ''}>${p.name} (${p.sku})${p.type === 'part' ? ' [Part]' : ''}</option>`).join('')}
              </select>
              ${l.fromBomName ? `<div class="text-[10px] text-purple-700 font-semibold mt-0.5"><i class="fa-solid fa-layer-group mr-1"></i>BOM Component: ${l.fromBomName}${l.compQtyPerSet ? ` (×${l.compQtyPerSet}/set)` : ''}</div>` : ''}
            </td>
            <td class="p-1.5"><select data-dlw="${idx}" class="input-field line-wh-select text-xs py-1">${warehouses.map(w => `<option value="${w.id}" ${w.id === l.warehouseId ? 'selected' : ''}>${w.code || w.name} (Stk: ${Number(prod?.stock?.[w.id] || 0)})</option>`).join('')}</select></td>
            <td class="p-1.5 text-right font-bold ${rem < Infinity ? 'text-amber-700' : 'text-slate-400'}">${rem < Infinity ? rem : '—'}</td>
            <td class="p-1.5"><input type="number" min="0" ${rem < Infinity ? `max="${rem}"` : ''} step="any" data-dlq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto" value="${l.qty}"></td>
            <td class="p-1.5 text-center"><button type="button" data-dlrm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
          </tr>`;
        }).join('');
      tbody.querySelectorAll('[data-dlp]').forEach(el => el.onchange = () => {
        const p = products.find(x => x.id === el.value);
        if (!p) return;
        lines[el.dataset.dlp].productId = p.id;
        lines[el.dataset.dlp].sku = p.sku || '';
        lines[el.dataset.dlp].name = p.name;
        lines[el.dataset.dlp].cost = p.cost || 0;
        renderLines();
      });
      tbody.querySelectorAll('[data-dlw]').forEach(el => el.onchange = () => { lines[el.dataset.dlw].warehouseId = el.value; });
      tbody.querySelectorAll('[data-dlq]').forEach(el => el.oninput = () => { lines[el.dataset.dlq].qty = Math.max(0, Number(el.value) || 0); });
      tbody.querySelectorAll('[data-dlrm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.dlrm, 1); renderLines(); });
    };

    document.getElementById('dl-ref').onchange = (e) => {
      const sale = sales.find(s => s.invoiceNo === e.target.value);
      if (sale) {
        document.getElementById('dl-cust').value = sale.customerName || '';
        document.getElementById('dl-addr').value = sale.deliveryAddress || '';
        document.getElementById('dl-cod').value = Number(sale.dueAmount || 0);
        lines = expandSaleItemsToDeliveryLines(sale, products, warehouses);
        document.getElementById('dl-pcs').value = lines.reduce((a, x) => a + Number(x.qty || 0), 0) || 1;
      } else {
        lines = [];
      }
      renderLines();
    };
    document.getElementById('dl-add-item').onclick = () => {
      const first = physicalProducts[0];
      if (first) {
        lines.push({ productId: first.id, sku: first.sku || '', name: first.name, fromBomName: '', compQtyPerSet: 1, bomSetQty: 0, warehouseId: warehouses[0]?.id || '', qty: 1, cost: first.cost || 0 });
        renderLines();
      }
    };
    document.getElementById('dl-scan').onclick = () => runScan((code) => {
      const m = findProdByCode(physicalProducts, code);
      if (!m) return Utils.toast(`Barcode "${code}" not found`, 'error');
      const existingLine = lines.find(l => l.productId === m.id);
      if (existingLine) {
        existingLine.qty = Number(existingLine.qty || 0) + 1;
        Utils.toast(`+1 Qty: ${m.name} (Total: ${existingLine.qty})`);
      } else {
        lines.push({ productId: m.id, sku: m.sku || '', name: m.name, fromBomName: '', compQtyPerSet: 1, bomSetQty: 0, warehouseId: warehouses[0]?.id || '', qty: 1, cost: m.cost || 0 });
        Utils.toast(`Added: ${m.name}`);
      }
      renderLines();
    });
    renderLines();

    document.getElementById('f-del').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('btn-dl-submit');
      try {
        const custName = document.getElementById('dl-cust').value.trim();
        if (!custName) return Utils.toast('Enter Consignee Name', 'error');
        const invNo = document.getElementById('dl-ref').value;
        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length && !invNo) return Utils.toast('Add at least one item to dispatch', 'error');

        const freshProds = await DB.getAll('products'), reqMap = {};
        for (const l of validLines) {
          BranchGuard.assertWarehouseAccess(l.warehouseId);
          const rem = getRemFor(invNo, l);
          if (rem < Infinity && Number(l.qty) > rem + 0.0001) return Utils.toast(`Max remaining for ${l.name} in ${invNo} is ${rem}`, 'error');
          const key = `${l.productId}__${l.warehouseId}`;
          reqMap[key] = (reqMap[key] || 0) + Number(l.qty);
          const p = freshProds.find(x => x.id === l.productId);
          let stk = Number(p?.stock?.[l.warehouseId] || 0);
          if (isEdit) stk += (d.items || []).filter(x => x.productId === l.productId && x.warehouseId === l.warehouseId).reduce((a, b) => a + Number(b.qty || 0), 0);
          if (reqMap[key] > stk) return Utils.toast(`Insufficient stock for ${l.name} (Have ${stk}, Need ${reqMap[key]})`, 'error');
        }

        btn.disabled = true; btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Saving...`;
        const delDate = document.getElementById('dl-date').value || Utils.today();
        const delNote = document.getElementById('dl-notes').value.trim();

        if (isEdit) {
          await applyDeliveryItemsToStockAndFifo(d.items || [], 1, d.deliveryNo, 'DELIVERY_EDIT', delDate, d.fifoBreakdown || []);
          await WMSEngine.removeLogsByRef(d.deliveryNo);
          if (d.refDocNo) await syncSaleWithDeliveryItems(d.refDocNo, d.items || [], -1, Number(d.fifoCogs || 0));
        }

        const deliveryNo = d.deliveryNo || Utils.genDocNo('DO');
        const enriched = validLines.map(l => {
          const p = products.find(x => x.id === l.productId);
          const w = warehouses.find(x => x.id === l.warehouseId);
          const qty = Number(l.qty);
          const perSet = Number(l.compQtyPerSet || 1);
          const bomSetQty = l.fromBomName && perSet > 0 ? +(qty / perSet).toFixed(4) : 0;
          return {
            ...l,
            sku: p?.sku || l.sku || '',
            name: p?.name || l.name,
            warehouseName: w?.name || l.warehouseId,
            qty,
            bomSetQty
          };
        });
        const fifoRes = await applyDeliveryItemsToStockAndFifo(enriched, -1, deliveryNo, 'DELIVERY', delDate);
        for (const en of enriched) {
          const pObj = products.find(x => x.id === en.productId);
          await WMSEngine.logMovement({
            type: 'OUT', date: delDate, warehouseId: en.warehouseId, warehouseName: en.warehouseName,
            product: pObj || { id: en.productId, name: en.name, sku: en.sku }, qty: en.qty,
            refType: 'DELIVERY', refDocNo: `${invNo || 'DO'} (${deliveryNo})`,
            note: delNote || (en.fromBomName ? `Exploded from BOM: ${en.fromBomName} (${custName})` : `To ${custName}`)
          });
        }
        if (invNo) await syncSaleWithDeliveryItems(invNo, enriched, 1, fifoRes.totalCogs, fifoRes.breakdown);

        await DB.save('deliveries', {
          ...d, deliveryNo, trackingNo: d.trackingNo || `AWB${Date.now().toString().slice(-8)}`, date: delDate, refDocNo: invNo,
          customerName: custName, customerPhone: document.getElementById('dl-ph').value.trim(), address: document.getElementById('dl-addr').value.trim(),
          method: document.getElementById('dl-meth').value, driverName: document.getElementById('dl-drv').value.trim(),
          codAmount: Number(document.getElementById('dl-cod').value) || 0, pieces: Number(document.getElementById('dl-pcs').value) || 1,
          status: document.getElementById('dl-st').value, items: enriched, fifoCogs: fifoRes.totalCogs, fifoBreakdown: fifoRes.breakdown, notes: delNote
        });
        await Audit.log(isEdit ? 'DELIVERY_EDITED' : 'DELIVERY_CREATED', 'deliveries', `${deliveryNo} (${enriched.reduce((a, x) => a + x.qty, 0)} pcs)`);
        Utils.closeModal(); Utils.toast(`Saved ${deliveryNo} & synced stock & WMS!`);
        await window.ERP?.refreshWmsBadges?.();
        renderDeliveries(container);
      } catch (err) { btn.disabled = false; btn.innerHTML = `<i class="fa-solid fa-floppy-disk"></i> Save Delivery`; Utils.toast(`Save failed: ${err.message}`, 'error'); }
    };
  };

  const openSignModal = (del) => {
    Utils.openModal(`Proof of Delivery & Signature — ${del.deliveryNo}`, `
      <form id="f-sign" class="space-y-3" novalidate>
        <div class="grid grid-cols-2 gap-3"><div><label class="text-xs font-semibold">Receiver Name *</label><input id="sg-name" class="input-field" value="${del.receiverName || del.customerName || ''}"></div><div><label class="text-xs font-semibold">Delivered Time</label><input id="sg-time" class="input-field" value="${del.deliveredAt || new Date().toLocaleString()}"></div></div>
        <div><div class="flex justify-between items-center mb-1"><label class="text-xs font-semibold">Signature Pad</label><button type="button" id="btn-clear-sig" class="text-xs text-rose-600 font-semibold">Clear</button></div><canvas id="sig-canvas" width="520" height="150" class="esign-pad w-full h-36"></canvas></div>
        <div class="flex justify-end gap-2 pt-2 border-t"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary"><i class="fa-solid fa-check-double"></i> Confirm Delivered</button></div>
      </form>`, 'md');
    const canvas = document.getElementById('sig-canvas'), ctx = canvas.getContext('2d');
    ctx.strokeStyle = '#0f172a'; ctx.lineWidth = 2.5; ctx.lineCap = 'round';
    let drawing = false, hasDrawn = false;
    const pos = (e) => { const r = canvas.getBoundingClientRect(), t = e.touches?.[0] || e; return { x: (t.clientX - r.left) * (canvas.width / r.width), y: (t.clientY - r.top) * (canvas.height / r.height) }; };
    canvas.addEventListener('pointerdown', (e) => { drawing = true; hasDrawn = true; const p = pos(e); ctx.beginPath(); ctx.moveTo(p.x, p.y); });
    canvas.addEventListener('pointermove', (e) => { if (!drawing) return; const p = pos(e); ctx.lineTo(p.x, p.y); ctx.stroke(); });
    window.addEventListener('pointerup', () => { drawing = false; });
    document.getElementById('btn-clear-sig').onclick = () => { ctx.clearRect(0, 0, canvas.width, canvas.height); hasDrawn = false; };
    document.getElementById('f-sign').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const rName = document.getElementById('sg-name').value.trim(); if (!rName) return Utils.toast('Enter Receiver Name', 'error');
        del.receiverName = rName; del.deliveredAt = document.getElementById('sg-time').value.trim(); del.status = 'Delivered';
        if (hasDrawn) del.signatureData = canvas.toDataURL('image/png');
        await DB.save('deliveries', del);
        if (del.refDocNo) {
          const allS = await DB.getAll('sales'), sale = allS.find(x => x.invoiceNo === del.refDocNo);
          if (sale && getSaleStats(sale).status === 'Delivered') { sale.orderStage = 'Delivered'; await DB.save('sales', sale); }
        }
        Utils.closeModal(); Utils.toast(`${del.deliveryNo} marked Delivered!`); renderDeliveries(container);
      } catch (err) { Utils.toast(`Failed: ${err.message}`, 'error'); }
    };
  };

  const renderDelRow = (d) => {
    const stCls = d.status === 'Delivered' ? 'bg-emerald-100 text-emerald-700' : d.status === 'In Transit' ? 'bg-blue-100 text-blue-700' : d.status === 'Dispatched' ? 'bg-indigo-100 text-indigo-700' : 'bg-amber-100 text-amber-800';
    return `<tr>
      <td class="p-3"><div class="font-mono font-bold">${d.deliveryNo}</div><div class="text-[10px] text-slate-400">${d.trackingNo || ''} • ${d.date}</div></td>
      <td class="p-3 font-mono">${d.refDocNo || '-'}</td>
      <td class="p-3"><div class="font-semibold">${d.customerName}</div><div class="text-[10px] text-slate-400 truncate max-w-[160px]">${d.address || ''}</div></td>
      <td class="p-3"><div>${d.method}</div><div class="text-[10px] text-slate-400">${d.driverName || '-'}</div></td>
      <td class="p-3"><span class="badge ${stCls}">${d.status}</span>${d.receiverName ? `<div class="text-[10px] text-emerald-700 mt-0.5">Sign: ${d.receiverName}</div>` : ''}</td>
      <td class="p-3 text-right font-bold" data-sort="${d.codAmount || 0}">${Utils.formatMoney(d.codAmount)}</td>
      <td class="p-3 text-right whitespace-nowrap space-x-1">${d.status !== 'Delivered' ? `<button data-sg="${d.id}" class="px-2 py-1 bg-emerald-600 text-white rounded text-[11px] font-semibold">Sign</button>` : ''}<button data-wb="${d.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>${canMod() ? `<button data-ed-dl="${d.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-dl="${d.id}" class="text-rose-600 px-1">Delete</button>` : ''}</td>
    </tr>`;
  };

  const drawDeliveries = () => {
    const q = document.getElementById('del-search').value.trim().toLowerCase(), sf = document.getElementById('del-st-flt').value;
    const list = deliveries.filter(d => (!sf || d.status === sf) && (!q || `${d.deliveryNo} ${d.trackingNo || ''} ${d.refDocNo || ''} ${d.customerName}`.toLowerCase().includes(q))).slice().reverse();
    const tbody = document.getElementById('del-tbody');
    const pager = document.getElementById('del-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderDelRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No deliveries found.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawDeliveries(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-wb]').forEach(b => b.onclick = () => StockControl.printDeliveryDocument(deliveries.find(x => x.id === b.dataset.wb), settings));
    tbody.querySelectorAll('[data-sg]').forEach(b => b.onclick = () => openSignModal(deliveries.find(x => x.id === b.dataset.sg)));
    tbody.querySelectorAll('[data-ed-dl]').forEach(b => b.onclick = () => openDeliveryModal(deliveries.find(x => x.id === b.dataset.edDl)));
    tbody.querySelectorAll('[data-dl-dl]').forEach(b => b.onclick = async () => {
      const del = deliveries.find(x => x.id === b.dataset.dlDl);
      if (!del || !confirm(`Delete Delivery ${del.deliveryNo}? Stock & FIFO will be restored.`)) return;
      try {
        const info = await rollbackDeliveryAndSync(del);
        Utils.toast(info ? `Deleted ${del.deliveryNo} → ${info.invoiceNo} is now ${info.orderStage || info.status}` : `Deleted ${del.deliveryNo}`);
        await window.ERP?.refreshWmsBadges?.();
        renderDeliveries(container);
      } catch (err) { Utils.toast(`Delete failed: ${err.message}`, 'error'); }
    });
    Utils.enableTableSort?.(container);
  };
  document.getElementById('del-search').oninput = Utils.debounce(() => { curPage = 1; drawDeliveries(); }, 220);
  document.getElementById('del-st-flt').onchange = () => { curPage = 1; drawDeliveries(); };
  document.getElementById('del-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawDeliveries(); };
  document.getElementById('btn-new-del').onclick = () => openDeliveryModal();
  document.getElementById('btn-exp-del').onclick = () => ExcelTool.exportJSON(deliveries, `Deliveries_${Utils.today()}.xlsx`, 'Deliveries');
  drawDeliveries();
}
// === END OF deliveries.js ===
