import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;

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

function findProductByCode(products, code) {
  const q = String(code || '').trim().toLowerCase();
  if (!q) return null;
  return products.find(p =>
    String(p.barcode || '').trim().toLowerCase() === q ||
    String(p.sku || '').trim().toLowerCase() === q ||
    String(p.name || '').trim().toLowerCase() === q
  ) || null;
}

export function explodeBomComponents(bomProd, multiplierQty, allProducts, warehouses) {
  const qty = Math.max(1, Number(multiplierQty) || 1);
  return (bomProd.bom || []).map(comp => {
    const raw = allProducts.find(x => x.id === comp.productId);
    const totalQty = Number(comp.qty || 1) * qty;
    const bestWh = warehouses?.find(w => Number(raw?.stock?.[w.id] || 0) >= totalQty)
      || warehouses?.find(w => Number(raw?.stock?.[w.id] || 0) > 0)
      || warehouses?.[0];
    return {
      productId: comp.productId,
      name: raw?.name || comp.productId,
      sku: raw?.sku || '',
      warehouseId: bestWh?.id || '',
      qty: totalQty,
      price: Number(raw?.price || 0),
      cost: Number(raw?.cost || 0),
      discVal: 0,
      discType: 'amt',
      fromBom: bomProd.sku
    };
  });
}

function analyzeBomCapacity(bomProd, allProducts, warehouses) {
  const comps = bomProd.bom || [];
  if (!comps.length) return { crossMax: 0, bottleneck: 'No components', perWh: {}, details: [] };
  let crossMax = Infinity, bottleneck = '';
  const details = comps.map(c => {
    const raw = allProducts.find(x => x.id === c.productId);
    const allQty = warehouses.reduce((s, w) => s + Number(raw?.stock?.[w.id] || 0), 0);
    const canMake = c.qty > 0 ? Math.floor(allQty / c.qty) : 0;
    if (canMake < crossMax) {
      crossMax = canMake;
      bottleneck = raw ? `${raw.name} (${allQty} ${raw.unit || ''})` : c.productId;
    }
    return { ...c, raw, allQty, canMake };
  });
  const perWh = {};
  warehouses.forEach(w => {
    let m = Infinity;
    comps.forEach(c => {
      const raw = allProducts.find(x => x.id === c.productId);
      const cm = c.qty > 0 ? Math.floor(Number(raw?.stock?.[w.id] || 0) / c.qty) : 0;
      if (cm < m) m = cm;
    });
    perWh[w.id] = m === Infinity ? 0 : m;
  });
  return { crossMax: crossMax === Infinity ? 0 : crossMax, bottleneck, perWh, details };
}

export async function renderBOM(container) {
  const [products, allWarehouses, productions, settingsList] = await Promise.all([
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('productions'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(allWarehouses) : allWarehouses;
  const settings = settingsList[0] || {};
  const bomProducts = products.filter(p => p.type === 'bom');

  container.innerHTML = `
    <div class="flex flex-wrap justify-between items-center gap-2 mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-bom" class="btn-primary"><i class="fa-solid fa-plus"></i> Add / Configure BOM</button>
        <label class="btn-secondary cursor-pointer">
          <i class="fa-solid fa-file-import text-blue-600"></i> Import BOM Excel
          <input type="file" id="inp-imp-bom" accept=".xlsx,.xls,.csv" class="hidden" />
        </label>
        <button id="btn-exp-bom" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export BOM List</button>
        <button id="btn-exp-wo" class="btn-secondary"><i class="fa-solid fa-file-excel text-purple-600"></i> Export Work Orders</button>
      </div>
      <div class="flex gap-1">
        <input id="bom-search" class="input-field w-48 text-xs" placeholder="Search BOM SKU, Barcode, Name..." />
        <button type="button" id="btn-scan-bom-search" class="btn-secondary px-2.5 text-xs text-blue-700 border-blue-200 bg-blue-50/70" title="Scan BOM Barcode"><i class="fa-solid fa-barcode"></i></button>
      </div>
    </div>

    <div class="card overflow-x-auto mb-6">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">BOM Product (Click for Details)</th>
            <th class="p-3">Components</th>
            ${canCost() ? `<th class="p-3 text-right">BOM Cost</th>` : ''}
            <th class="p-3 text-right">In Stock</th>
            <th class="p-3 text-right">Cross-WH Can Make</th>
            <th class="p-3">Direct Order (No Produce)</th>
            <th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="bom-tbody" class="divide-y"></tbody>
      </table>
    </div>

    <div class="card p-4">
      <h3 class="font-bold text-sm mb-3">Production &amp; Unbundle Work Orders</h3>
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-2.5">Batch / WO</th><th class="p-2.5">Date</th><th class="p-2.5">Action</th>
              <th class="p-2.5">BOM Product</th><th class="p-2.5">Target WH</th><th class="p-2.5 text-right">Qty</th>
              ${canCost() ? `<th class="p-2.5 text-right">FIFO Cost</th>` : ''}
              <th class="p-2.5 text-right">Actions</th>
            </tr>
          </thead>
          <tbody class="divide-y">
            ${!productions.length ? `<tr><td colspan="8" class="p-6 text-center text-slate-400">No production work orders recorded.</td></tr>` :
              productions.slice().reverse().map(pr => `
                <tr class="hover:bg-slate-50">
                  <td class="p-2.5 font-mono font-bold">${pr.batchNo}</td>
                  <td class="p-2.5">${pr.date}</td>
                  <td class="p-2.5"><span class="badge ${pr.action === 'PRODUCE' ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-700'}">${pr.action}</span> ${pr.crossLocation ? '<span class="badge bg-indigo-100 text-indigo-700">Cross-WH</span>' : ''}</td>
                  <td class="p-2.5 font-semibold">${pr.productName}</td>
                  <td class="p-2.5">${pr.warehouseName}</td>
                  <td class="p-2.5 text-right font-bold" data-sort="${pr.qty || 0}">${pr.qty}</td>
                  ${canCost() ? `<td class="p-2.5 text-right" data-sort="${pr.totalCost || 0}">${Utils.formatMoney(pr.totalCost)}</td>` : ''}
                  <td class="p-2.5 text-right whitespace-nowrap space-x-1">
                    <button data-pr-wo="${pr.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
                    ${canMod() ? `<button data-dl-wo="${pr.id}" class="text-rose-600 font-semibold px-1">Reverse &amp; Delete</button>` : ''}
                  </td>
                </tr>`).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;

  const triggerDirectOrder = (bomProd, targetRoute) => {
    const qtyStr = prompt(`Enter quantity of "${bomProd.name}" sets to explode into ${targetRoute.toUpperCase()}:`, '1');
    const sets = Math.max(1, Number(qtyStr) || 0);
    if (!qtyStr || sets <= 0) return;
    const explodedItems = explodeBomComponents(bomProd, sets, products, warehouses);
    window.ERP.pendingOrderExplosion = { targetRoute, bomName: `${bomProd.name} (${sets} set)`, items: explodedItems };
    Utils.toast(`Loaded ${explodedItems.length} BOM components into ${targetRoute.toUpperCase()}!`, 'info');
    window.ERP.navigate(targetRoute);
  };

  const openBomInspector = (bp) => {
    if (!bp) return;
    const cap = analyzeBomCapacity(bp, products, warehouses);
    const matCost = cap.details.reduce((s, c) => s + (Number(c.raw?.cost || 0) * Number(c.qty || 0)), 0);
    const totalUnitCost = matCost + Number(bp.laborCost || 0);
    const inStock = warehouses.reduce((s, w) => s + Number(bp.stock?.[w.id] || 0), 0);

    Utils.openModal(`360° BOM Inspector — ${bp.sku}`, `
      <div class="space-y-4 text-xs">
        <div class="p-4 bg-gradient-to-r from-indigo-50 to-purple-50 rounded-xl border border-indigo-200 flex flex-wrap justify-between items-center gap-3">
          <div>
            <div class="font-mono font-bold text-purple-700">${bp.sku}</div>
            <h3 class="text-base font-extrabold text-slate-900">${bp.name}</h3>
            <div class="text-slate-500 mt-0.5">Bottleneck: <strong>${cap.bottleneck}</strong></div>
          </div>
          <div class="text-right">
            <div class="text-[11px] font-bold text-indigo-900 uppercase">Cross-Location Max Producible</div>
            <div class="text-2xl font-extrabold ${cap.crossMax > 0 ? 'text-indigo-700' : 'text-rose-600'}">${cap.crossMax} ${bp.unit}</div>
            <div class="text-slate-500">Finished Stock: <strong>${inStock} ${bp.unit}</strong></div>
          </div>
        </div>
        <div class="flex flex-wrap gap-2">
          ${warehouses.map(w => `<span class="badge bg-slate-100 text-slate-700">${w.name}: <strong class="ml-1 text-blue-700">${cap.perWh[w.id]} producible</strong></span>`).join('')}
        </div>
        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Component</th><th class="p-2 text-right">Qty / Set</th><th class="p-2 text-right">All-WH Stock</th><th class="p-2 text-right">Can Make</th>${canCost() ? `<th class="p-2 text-right">Line Cost</th>` : ''}</tr></thead>
            <tbody class="divide-y">
              ${cap.details.map(c => `<tr><td class="p-2 font-semibold">${c.raw?.name || c.productId} (${c.raw?.sku || ''})</td><td class="p-2 text-right">${c.qty} ${c.raw?.unit || ''}</td><td class="p-2 text-right font-bold">${c.allQty}</td><td class="p-2 text-right text-indigo-700 font-bold">${c.canMake}x</td>${canCost() ? `<td class="p-2 text-right">${Utils.formatMoney((c.raw?.cost || 0) * c.qty)}</td>` : ''}</tr>`).join('')}
            </tbody>
          </table>
        </div>
        ${canCost() ? `<div class="text-right font-bold text-slate-700">Unit BOM Cost: <span class="text-blue-700">${Utils.formatMoney(totalUnitCost)}</span></div>` : ''}
        <div class="flex flex-wrap gap-2 justify-end pt-3 border-t">
          <button id="insp-bom-so" class="btn-primary text-xs"><i class="fa-solid fa-file-invoice-dollar"></i> Direct SO (Explode)</button>
          <button id="insp-bom-qt" class="btn-secondary text-xs"><i class="fa-solid fa-file-signature text-blue-600"></i> Direct Quote</button>
          <button id="insp-bom-po" class="btn-secondary text-xs"><i class="fa-solid fa-cart-plus text-emerald-600"></i> Direct PO</button>
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary text-xs">${i18n.t('cancel')}</button>
        </div>
      </div>`, 'lg');

    document.getElementById('insp-bom-so').onclick = () => { Utils.closeModal(); triggerDirectOrder(bp, 'sales'); };
    document.getElementById('insp-bom-qt').onclick = () => { Utils.closeModal(); triggerDirectOrder(bp, 'quotations'); };
    document.getElementById('insp-bom-po').onclick = () => { Utils.closeModal(); triggerDirectOrder(bp, 'purchases'); };
  };

  const drawBomList = () => {
    const q = document.getElementById('bom-search').value.trim().toLowerCase();
    const list = bomProducts.filter(bp => !q || `${bp.sku} ${bp.barcode || ''} ${bp.name}`.toLowerCase().includes(q));
    const tbody = document.getElementById('bom-tbody');
    tbody.innerHTML = !list.length
      ? `<tr><td colspan="7" class="p-8 text-center text-slate-400">No BOM items configured.</td></tr>`
      : list.map(bp => {
          const cap = analyzeBomCapacity(bp, products, warehouses);
          const matCost = cap.details.reduce((s, c) => s + (Number(c.raw?.cost || 0) * Number(c.qty || 0)), 0);
          const unitCost = matCost + Number(bp.laborCost || 0);
          const inStock = warehouses.reduce((s, w) => s + Number(bp.stock?.[w.id] || 0), 0);
          return `
            <tr class="clickable-row" data-insp-b="${bp.id}">
              <td class="p-3"><div class="font-bold text-slate-800">${bp.name}</div><div class="font-mono text-[11px] text-purple-700">${bp.sku} • ${Utils.formatMoney(bp.price)}</div></td>
              <td class="p-3 max-w-[240px]"><div class="text-[11px] text-slate-600 truncate">${cap.details.map(c => `${c.raw?.name || c.productId} ×${c.qty}`).join(', ') || 'Empty'}</div><div class="text-[10px] text-slate-400">Bottleneck: ${cap.bottleneck}</div></td>
              ${canCost() ? `<td class="p-3 text-right font-semibold" data-sort="${unitCost}">${Utils.formatMoney(unitCost)}</td>` : ''}
              <td class="p-3 text-right font-bold" data-sort="${inStock}">${inStock} ${bp.unit}</td>
              <td class="p-3 text-right" data-sort="${cap.crossMax}"><span class="badge ${cap.crossMax > 0 ? 'bg-indigo-100 text-indigo-800' : 'bg-rose-100 text-rose-700'} text-xs font-bold">${cap.crossMax} ${bp.unit}</span></td>
              <td class="p-3 whitespace-nowrap space-x-1">
                <button data-dir-so="${bp.id}" class="px-2 py-1 bg-blue-600 text-white rounded text-[11px] font-semibold">SO</button>
                <button data-dir-qt="${bp.id}" class="px-2 py-1 bg-indigo-600 text-white rounded text-[11px] font-semibold">QT</button>
                <button data-dir-po="${bp.id}" class="px-2 py-1 bg-emerald-600 text-white rounded text-[11px] font-semibold">PO</button>
              </td>
              <td class="p-3 text-right whitespace-nowrap space-x-1">
                <button data-prod-b="${bp.id}" class="btn-secondary text-[11px] py-1 px-2" title="Produce"><i class="fa-solid fa-industry text-purple-600"></i></button>
                <button data-unb-b="${bp.id}" class="btn-secondary text-[11px] py-1 px-2" title="Unbundle"><i class="fa-solid fa-boxes-packing"></i></button>
                ${canMod() ? `<button data-ed-b="${bp.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-b="${bp.id}" class="text-rose-600 px-1">Delete</button>` : ''}
              </td>
            </tr>`;
        }).join('');

    tbody.querySelectorAll('[data-insp-b]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openBomInspector(products.find(x => x.id === tr.dataset.inspB)); });
    tbody.querySelectorAll('[data-dir-so]').forEach(b => b.onclick = () => triggerDirectOrder(products.find(x => x.id === b.dataset.dirSo), 'sales'));
    tbody.querySelectorAll('[data-dir-qt]').forEach(b => b.onclick = () => triggerDirectOrder(products.find(x => x.id === b.dataset.dirQt), 'quotations'));
    tbody.querySelectorAll('[data-dir-po]').forEach(b => b.onclick = () => triggerDirectOrder(products.find(x => x.id === b.dataset.dirPo), 'purchases'));
    tbody.querySelectorAll('[data-prod-b]').forEach(b => b.onclick = () => openWorkOrderModal('PRODUCE', products.find(x => x.id === b.dataset.prodB), products, warehouses, container));
    tbody.querySelectorAll('[data-unb-b]').forEach(b => b.onclick = () => openWorkOrderModal('UNBUNDLE', products.find(x => x.id === b.dataset.unbB), products, warehouses, container));
    tbody.querySelectorAll('[data-ed-b]').forEach(b => b.onclick = () => openRecipeModal(products.find(x => x.id === b.dataset.edB), products, container));
    tbody.querySelectorAll('[data-dl-b]').forEach(b => b.onclick = async () => {
      const bp = products.find(x => x.id === b.dataset.dlB);
      if (bp && confirm(`Remove BOM recipe from "${bp.name}"?`)) {
        bp.type = 'standard'; bp.bom = []; bp.laborCost = 0;
        await DB.save('products', bp); Utils.toast('BOM removed!'); renderBOM(container);
      }
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('bom-search').oninput = drawBomList;
  document.getElementById('btn-scan-bom-search').onclick = () => launchScanInto((code) => {
    const inp = document.getElementById('bom-search');
    inp.value = String(code || '').trim();
    drawBomList();
  });
  document.getElementById('btn-new-bom').onclick = () => openRecipeModal(null, products, container);
  document.getElementById('btn-exp-bom').onclick = () => {
    const rows = [];
    bomProducts.forEach(bp => {
      const cap = analyzeBomCapacity(bp, products, warehouses);
      (bp.bom || []).forEach(c => {
        const raw = products.find(x => x.id === c.productId);
        rows.push({ BOM_SKU: bp.sku, BOM_Name: bp.name, LaborCost: bp.laborCost || 0, Component_SKU: raw?.sku || '', Component_Name: raw?.name || '', Qty: c.qty, CrossWH_MaxProducible: cap.crossMax });
      });
    });
    ExcelTool.exportJSON(rows, `BOM_Recipes_${Utils.today()}.xlsx`, 'BOM_Recipes');
  };
  document.getElementById('inp-imp-bom').onchange = (e) => {
    ExcelTool.importFile(e.target.files[0], async (rows) => {
      const allProds = await DB.getAll('products');
      const grouped = {};
      for (const r of rows) {
        const bomSku = String(r.BOM_SKU || '').trim();
        const compSku = String(r.Component_SKU || '').trim();
        const qty = Number(r.Qty) || 0;
        if (!bomSku || !compSku || qty <= 0) continue;
        if (!grouped[bomSku]) grouped[bomSku] = { name: r.BOM_Name || bomSku, labor: Number(r.LaborCost) || 0, comps: [] };
        const raw = allProds.find(p => p.sku.toLowerCase() === compSku.toLowerCase());
        if (raw) grouped[bomSku].comps.push({ productId: raw.id, qty });
      }
      let cnt = 0;
      for (const [bomSku, info] of Object.entries(grouped)) {
        if (!info.comps.length) continue;
        let target = allProds.find(p => p.sku.toLowerCase() === bomSku.toLowerCase());
        const matCost = info.comps.reduce((s, c) => s + (Number(allProds.find(x => x.id === c.productId)?.cost || 0) * c.qty), 0);
        if (!target) {
          const stock = {}; warehouses.forEach(w => stock[w.id] = 0);
          target = { sku: bomSku, barcode: `885${Math.floor(1000000 + Math.random() * 9000000)}`, name: info.name, category: 'BOM', type: 'bom', unit: 'set', minStock: 5, price: Math.round((matCost + info.labor) * 1.3), stock, tierPrices: {} };
        }
        target.type = 'bom'; target.bom = info.comps; target.laborCost = info.labor; target.cost = matCost + info.labor;
        await DB.save('products', target); cnt++;
      }
      Utils.toast(`Imported ${cnt} BOM items!`); renderBOM(container);
    });
  };
  document.getElementById('btn-exp-wo').onclick = () => {
    const flat = productions.map(pr => ({
      BatchNo: pr.batchNo,
      Date: pr.date,
      Action: pr.action,
      BOM_Product: pr.productName,
      Warehouse: pr.warehouseName,
      Qty: pr.qty,
      CrossLocation: pr.crossLocation ? 'Yes' : 'No',
      Components: (pr.deductions || []).map(d => `${d.productName} (${d.warehouseName}) x${d.qty}`).join('; '),
      TotalFIFOCost: pr.totalCost || 0
    }));
    ExcelTool.exportJSON(flat, `BOM_WorkOrders_${Utils.today()}.xlsx`, 'WorkOrders');
  };

  container.querySelectorAll('[data-pr-wo]').forEach(b => b.onclick = () => {
    const wo = productions.find(x => x.id === b.dataset.prWo);
    Utils.printDocument({
      title: `BOM ${wo.action} ORDER`, docNo: wo.batchNo, date: wo.date, statusBadge: 'COMPLETED',
      partyTitle: 'BOM Product', partyName: `${wo.productName} (Qty: ${wo.qty})`,
      partyMeta: `Target Warehouse: ${wo.warehouseName} | Cross-Location: ${wo.crossLocation ? 'Yes' : 'No'}`,
      bodyHTML: `<table><thead><tr><th>Component</th><th>Source Warehouse</th><th style="text-align:right;">Qty</th></tr></thead><tbody>${(wo.deductions || []).map(d => `<tr><td>${d.productName}</td><td>${d.warehouseName}</td><td style="text-align:right;">${d.qty}</td></tr>`).join('')}</tbody></table>`,
      totalsHTML: canCost() ? `<div style="font-size:14px;font-weight:800;">Total FIFO Cost: ${Utils.formatMoney(wo.totalCost)}</div>` : '',
      settings, forceA4: true
    });
  });

  container.querySelectorAll('[data-dl-wo]').forEach(b => b.onclick = async () => {
    const wo = productions.find(x => x.id === b.dataset.dlWo);
    if (!wo || !confirm(`Reverse FIFO & stock and delete Work Order ${wo.batchNo}?`)) return;
    const allProds = await DB.getAll('products');
    const finished = allProds.find(p => p.id === wo.productId);
    const dir = wo.action === 'PRODUCE' ? 1 : -1;
    if (finished && wo.warehouseId) {
      finished.stock = finished.stock || {};
      finished.stock[wo.warehouseId] = Number(finished.stock[wo.warehouseId] || 0) - (dir * Number(wo.qty));
      await DB.save('products', finished);
    }
    for (const d of (wo.deductions || [])) {
      const raw = allProds.find(p => p.id === d.productId);
      if (raw) {
        raw.stock = raw.stock || {};
        raw.stock[d.warehouseId] = Number(raw.stock[d.warehouseId] || 0) + (dir * Number(d.qty));
        await DB.save('products', raw);
      }
    }
    await FIFO.removeByRef(wo.batchNo);
    await FIFO.reverseConsumption(wo.fifoBreakdown || []);
    await DB.remove('productions', wo.id);
    Utils.toast(`Work Order ${wo.batchNo} reversed!`); renderBOM(container);
  });

  drawBomList();
}

function openRecipeModal(targetProd, allProducts, container) {
  let selectedId = targetProd?.id || '';
  let bomList = JSON.parse(JSON.stringify(targetProd?.bom || []));
  let laborCost = Number(targetProd?.laborCost || 0);
  let targetPicker = null;
  let compPickers = [];

  const cleanupPickers = () => {
    targetPicker?.destroy?.();
    targetPicker = null;
    compPickers.forEach(pk => pk?.destroy?.());
    compPickers = [];
  };

  Utils.openModal('Configure BOM Recipe', `
    <form id="f-bom-rec" class="space-y-3" novalidate>
      <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
        <div>
          <label class="text-xs font-semibold block mb-1">Finished / Bundle Product *</label>
          <div class="flex gap-1">
            ${targetProd
              ? `<input class="input-field flex-1 bg-slate-50 font-semibold" value="${(targetProd.name + ' (' + targetProd.sku + ')').replace(/"/g, '&quot;')}" readonly />`
              : `<div id="br-target-pp" class="flex-1"></div>
                 <button type="button" id="br-scan-target" class="btn-secondary px-2.5 text-xs text-blue-700 border-blue-200 bg-blue-50/70 shrink-0" title="Scan Finished Product"><i class="fa-solid fa-barcode"></i></button>`}
          </div>
        </div>
        <div class="${canCost() ? '' : 'hidden'}">
          <label class="text-xs font-semibold block mb-1">Labor / Overhead Cost per Unit</label>
          <input id="br-labor" type="number" min="0" step="any" class="input-field" value="${laborCost}">
        </div>
      </div>

      <div class="p-3 bg-purple-50 rounded-xl border border-purple-200 space-y-2.5">
        <div class="flex flex-wrap justify-between items-center gap-2">
          <span class="text-xs font-bold text-purple-900">Components / Ingredients (Type keyword to shortlist)</span>
          <div class="flex gap-1.5">
            <button type="button" id="br-scan" class="btn-secondary text-xs py-1 text-blue-700 border-blue-200 bg-white"><i class="fa-solid fa-barcode"></i> Scan Component</button>
            <button type="button" id="br-add" class="btn-primary text-xs py-1 bg-purple-600"><i class="fa-solid fa-plus"></i> Add Component</button>
          </div>
        </div>
        <div class="border rounded-lg bg-white overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-purple-100/60 border-b text-purple-900">
              <tr><th class="p-2 min-w-[240px]">Component Material</th><th class="p-2 w-28 text-center">Qty Required</th><th class="p-2 w-10"></th></tr>
            </thead>
            <tbody id="br-rows" class="divide-y"></tbody>
          </table>
        </div>
        ${canCost() ? `<div id="br-cost" class="text-xs font-bold text-right text-purple-900 pt-1"></div>` : ''}
      </div>

      <div class="flex justify-end gap-2 pt-2 border-t">
        <button type="button" id="br-cancel" class="btn-secondary">${i18n.t('cancel')}</button>
        <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save BOM Recipe</button>
      </div>
    </form>
  `, 'lg');

  const updateCostOnly = () => {
    if (!canCost()) return;
    const matCost = bomList.reduce((s, b) => {
      if (!b.productId) return s;
      return s + (Number(allProducts.find(x => x.id === b.productId)?.cost || 0) * Number(b.qty || 0));
    }, 0);
    const lCost = Number(document.getElementById('br-labor').value || 0);
    const el = document.getElementById('br-cost');
    if (el) el.textContent = `Auto-Calculated Unit Cost: ${Utils.formatMoney(matCost + lCost)}`;
  };

  const renderRows = () => {
    compPickers.forEach(pk => pk?.destroy?.());
    compPickers = [];
    const tbody = document.getElementById('br-rows');
    tbody.innerHTML = !bomList.length
      ? `<tr><td colspan="3" class="p-4 text-center text-slate-400">Click "+ Add Component" or "Scan Component" to add materials.</td></tr>`
      : bomList.map((b, idx) => `
          <tr>
            <td class="p-2"><div id="br-comp-pp-${idx}"></div></td>
            <td class="p-2">
              <input type="number" step="any" min="0.01" data-bq="${idx}" class="input-field line-qty-input text-xs mx-auto" value="${b.qty}">
            </td>
            <td class="p-2 text-center">
              <button type="button" data-brm="${idx}" class="text-rose-600 p-1"><i class="fa-solid fa-trash"></i></button>
            </td>
          </tr>`).join('');

    bomList.forEach((b, idx) => {
      const pk = Utils.mountProductPicker(document.getElementById(`br-comp-pp-${idx}`), {
        products: allProducts,
        selectedId: b.productId || '',
        excludeIds: selectedId ? [selectedId] : [],
        placeholder: 'Type Component SKU, Name, Barcode...',
        onSelect: (p) => {
          bomList[idx].productId = p?.id || '';
          updateCostOnly();
        }
      });
      if (pk) compPickers.push(pk);
    });

    tbody.querySelectorAll('[data-bq]').forEach(el => el.oninput = () => { bomList[el.dataset.bq].qty = Number(el.value) || 0; updateCostOnly(); });
    tbody.querySelectorAll('[data-brm]').forEach(el => el.onclick = () => { bomList.splice(el.dataset.brm, 1); renderRows(); });
    updateCostOnly();
  };

  if (!targetProd) {
    targetPicker = Utils.mountProductPicker(document.getElementById('br-target-pp'), {
      products: allProducts,
      selectedId: '',
      compact: false,
      placeholder: 'Type Finished Product SKU or Name...',
      onSelect: (p) => {
        selectedId = p?.id || '';
        if (selectedId) {
          bomList = bomList.filter(b => b.productId !== selectedId);
        }
        renderRows();
      }
    });
    targetPicker?.focus?.();
  }

  renderRows();
  document.getElementById('br-labor').oninput = updateCostOnly;

  const scanTargetBtn = document.getElementById('br-scan-target');
  if (scanTargetBtn) {
    scanTargetBtn.onclick = () => launchScanInto((code) => {
      const hit = findProductByCode(allProducts, code);
      if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');
      selectedId = hit.id;
      targetPicker?.setProduct(hit);
      bomList = bomList.filter(b => b.productId !== hit.id);
      renderRows();
      Utils.toast(`Selected Finished Product: ${hit.name}`);
    });
  }

  document.getElementById('br-add').onclick = () => {
    bomList.push({ productId: '', qty: 1 });
    renderRows();
    compPickers[compPickers.length - 1]?.focus?.();
  };

  document.getElementById('br-scan').onclick = () => launchScanInto((code) => {
    const hit = findProductByCode(allProducts, code);
    if (!hit) return Utils.toast(`Component not found for code: ${code}`, 'error');
    if (selectedId && hit.id === selectedId) return Utils.toast('Cannot add the finished BOM product as its own component', 'error');
    const ex = bomList.find(b => b.productId === hit.id);
    if (ex) {
      ex.qty = Number(ex.qty || 0) + 1;
      Utils.toast(`+1 Qty: ${hit.name} (Total: ${ex.qty})`);
    } else {
      const blankIdx = bomList.findIndex(b => !b.productId);
      if (blankIdx >= 0) bomList[blankIdx] = { productId: hit.id, qty: 1 };
      else bomList.push({ productId: hit.id, qty: 1 });
      Utils.toast(`Added Component: ${hit.name}`);
    }
    renderRows();
  });

  document.getElementById('br-cancel').onclick = () => {
    cleanupPickers();
    window.ERP.closeModal();
  };

  document.getElementById('f-bom-rec').onsubmit = async (e) => {
    e.preventDefault();
    try {
      const prod = allProducts.find(x => x.id === selectedId);
      if (!prod) return Utils.toast('Select a Finished / Bundle Product first', 'error');
      const cleanBom = bomList
        .filter(b => b.productId && b.productId !== selectedId && Number(b.qty) > 0)
        .map(b => ({ productId: b.productId, qty: Number(b.qty) }));
      if (!cleanBom.length) return Utils.toast('Add at least one component with qty greater than 0', 'error');
      const lCost = Number(document.getElementById('br-labor').value || 0);
      const matCost = cleanBom.reduce((s, b) => s + (Number(allProducts.find(x => x.id === b.productId)?.cost || 0) * b.qty), 0);
      prod.type = 'bom'; prod.bom = cleanBom; prod.laborCost = lCost; prod.cost = matCost + lCost;
      await DB.save('products', prod);
      await Audit.log('BOM_SAVED', 'bom', `Saved BOM for ${prod.sku} (${cleanBom.length} components)`);
      cleanupPickers();
      Utils.closeModal(); Utils.toast('BOM Recipe saved!'); renderBOM(container);
    } catch (err) {
      Utils.toast(`Save failed: ${err.message}`, 'error');
    }
  };
}

function openWorkOrderModal(action, bomProd, allProducts, warehouses, container) {
  const isProduce = action === 'PRODUCE';
  const cap = analyzeBomCapacity(bomProd, allProducts, warehouses);

  Utils.openModal(`${isProduce ? 'Produce BOM Work Order' : 'Unbundle BOM'}: ${bomProd.name}`, `
    <form id="f-wo" class="space-y-3" novalidate>
      <div class="grid grid-cols-2 gap-3">
        <div><label class="text-xs font-semibold">Target Warehouse</label><select id="wo-wh" class="input-field">${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}</select></div>
        <div><label class="text-xs font-semibold">Quantity (${bomProd.unit})</label><input id="wo-qty" type="number" min="1" value="1" class="input-field" required /></div>
      </div>
      ${isProduce ? `<label class="flex items-center gap-2 p-2.5 bg-indigo-50 rounded-lg border border-indigo-200 text-xs font-semibold text-indigo-900"><input id="wo-cross" type="checkbox" checked /> Cross-Location Material Pull (Max Producible: ${cap.crossMax})</label>` : ''}
      <div id="wo-preview" class="p-3 bg-slate-50 rounded-xl border text-xs space-y-1"></div>
      <div class="flex justify-end gap-2 pt-2 border-t">
        <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
        <button type="submit" id="btn-wo-sub" class="btn-primary">Confirm ${action}</button>
      </div>
    </form>`, 'md');

  const planPulls = (whId, qty, allowCross) => {
    const deductions = [], shortages = [];
    for (const c of (bomProd.bom || [])) {
      const raw = allProducts.find(x => x.id === c.productId);
      let rem = Number(c.qty) * qty;
      const order = allowCross ? [warehouses.find(w => w.id === whId), ...warehouses.filter(w => w.id !== whId)].filter(Boolean) : [warehouses.find(w => w.id === whId)].filter(Boolean);
      for (const w of order) {
        if (rem <= 0) break;
        const avail = Number(raw?.stock?.[w.id] || 0);
        if (avail > 0) {
          const take = Math.min(avail, rem);
          deductions.push({ productId: raw.id, productName: raw.name, warehouseId: w.id, warehouseName: w.name, qty: take, fallbackCost: raw.cost || 0 });
          rem -= take;
        }
      }
      if (rem > 0) shortages.push(`${raw?.name || c.productId} (Short ${rem})`);
    }
    return { deductions, shortages };
  };

  const upd = () => {
    const whId = document.getElementById('wo-wh').value;
    const qty = Math.max(1, Number(document.getElementById('wo-qty').value) || 1);
    const box = document.getElementById('wo-preview');
    if (isProduce) {
      const { deductions, shortages } = planPulls(whId, qty, document.getElementById('wo-cross').checked);
      box.innerHTML = deductions.map(d => `<div class="flex justify-between text-emerald-700"><span>✓ ${d.productName} ← ${d.warehouseName}</span><span>-${d.qty}</span></div>`).join('')
        + shortages.map(s => `<div class="text-rose-600 font-bold">✗ Shortage: ${s}</div>`).join('');
    } else {
      box.innerHTML = `Available finished stock: <strong>${Number(bomProd.stock?.[whId] || 0)} ${bomProd.unit}</strong>`;
    }
  };
  upd();
  document.getElementById('wo-wh').onchange = upd;
  document.getElementById('wo-qty').oninput = upd;
  if (isProduce) document.getElementById('wo-cross').onchange = upd;

  document.getElementById('f-wo').onsubmit = async (e) => {
    e.preventDefault();
    const btn = document.getElementById('btn-wo-sub');
    try {
      const wh = warehouses.find(w => w.id === document.getElementById('wo-wh').value);
      const qty = Math.max(1, Number(document.getElementById('wo-qty').value) || 0);
      if (!wh) return Utils.toast('Select a warehouse', 'error');
      BranchGuard.assertWarehouseAccess?.(wh.id);

      const batchNo = Utils.genDocNo(isProduce ? 'WO' : 'UNB');
      let deductions = [], fifoBreakdown = [], totalCost = 0, crossLocation = false;

      if (isProduce) {
        crossLocation = document.getElementById('wo-cross').checked;
        const plan = planPulls(wh.id, qty, crossLocation);
        if (plan.shortages.length) return Utils.toast(`Shortage: ${plan.shortages[0]}`, 'error');

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Processing...`;

        deductions = plan.deductions;
        for (const d of deductions) {
          const raw = allProducts.find(x => x.id === d.productId);
          raw.stock[d.warehouseId] = Number(raw.stock[d.warehouseId] || 0) - d.qty;
          await DB.save('products', raw);
          const fRes = await FIFO.consume({ productId: raw.id, warehouseId: d.warehouseId, qty: d.qty, fallbackCost: d.fallbackCost });
          totalCost += fRes.totalCost;
          fifoBreakdown.push(...fRes.breakdown);
        }
        totalCost += (Number(bomProd.laborCost || 0) * qty);
        bomProd.stock = bomProd.stock || {};
        bomProd.stock[wh.id] = Number(bomProd.stock[wh.id] || 0) + qty;
        bomProd.cost = Math.round(totalCost / qty);
        await DB.save('products', bomProd);
        await FIFO.addLayer({ productId: bomProd.id, warehouseId: wh.id, qty, unitCost: totalCost / qty, refNo: batchNo, source: 'BOM_PRODUCE' });
      } else {
        if (Number(bomProd.stock?.[wh.id] || 0) < qty) return Utils.toast('Insufficient finished stock', 'error');

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Processing...`;

        bomProd.stock[wh.id] -= qty;
        await DB.save('products', bomProd);
        const fRes = await FIFO.consume({ productId: bomProd.id, warehouseId: wh.id, qty, fallbackCost: bomProd.cost });
        fifoBreakdown = fRes.breakdown || [];
        for (const c of (bomProd.bom || [])) {
          const raw = allProducts.find(x => x.id === c.productId);
          if (raw) {
            const addQ = Number(c.qty) * qty;
            raw.stock = raw.stock || {};
            raw.stock[wh.id] = Number(raw.stock[wh.id] || 0) + addQ;
            await DB.save('products', raw);
            await FIFO.addLayer({ productId: raw.id, warehouseId: wh.id, qty: addQ, unitCost: raw.cost || 0, refNo: batchNo, source: 'BOM_UNBUNDLE' });
            deductions.push({ productId: raw.id, productName: raw.name, warehouseId: wh.id, warehouseName: wh.name, qty: addQ });
          }
        }
        totalCost = Number(bomProd.cost || 0) * qty;
      }

      await DB.save('productions', { batchNo, date: Utils.today(), action, crossLocation, productId: bomProd.id, productName: bomProd.name, warehouseId: wh.id, warehouseName: wh.name, qty, totalCost, deductions, fifoBreakdown });
      await Audit.log(`BOM_${action}`, 'bom', `${batchNo}: ${qty}x ${bomProd.name}`);
      Utils.closeModal(); Utils.toast(`${batchNo} completed!`); renderBOM(container);
    } catch (err) {
      btn.disabled = false;
      btn.innerHTML = `Confirm ${action}`;
      Utils.toast(`Error: ${err.message}`, 'error');
    }
  };
}

export const renderBom = renderBOM;
// === END OF bom.js ===
