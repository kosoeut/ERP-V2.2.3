import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { StockControl } from '../core/stock-control.js';
import { WMSEngine } from '../core/wms-engine.js';
import { BarcodeTool } from '../core/barcode.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';
import { i18n } from '../core/i18n.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;

export function normalizeImageUrl(rawUrl) {
  const u = String(rawUrl || '').trim();
  if (!u) return '';
  const m1 = u.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/);
  if (m1?.[1]) return `https://drive.google.com/thumbnail?id=${m1[1]}&sz=w1000`;
  const m2 = u.match(/drive\.google\.com\/(?:open|uc)\?.*[?&]id=([a-zA-Z0-9_-]+)/);
  if (m2?.[1]) return `https://drive.google.com/thumbnail?id=${m2[1]}&sz=w1000`;
  return u;
}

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

function getTransferItems(t) {
  if (Array.isArray(t.items) && t.items.length) return t.items;
  if (t.productId) return [{ productId: t.productId, sku: t.sku || '', productName: t.productName || '', qty: Number(t.qty || 0), fifoCost: Number(t.fifoCost || 0) }];
  return [];
}

function getAdjustmentItems(a) {
  if (Array.isArray(a.items) && a.items.length) return a.items;
  if (a.productId) return [{ productId: a.productId, sku: a.sku || '', productName: a.productName || '', warehouseId: a.warehouseId, warehouseName: a.warehouseName || '', delta: Number(a.delta || 0) }];
  return [];
}

export async function renderInventory(container, initialTab = 'products') {
  const [products, allWarehouses, categories, custTiers, sales, purchases, transfers, adjustments, settingsList] = await Promise.all([
    DB.getAll('products'),
    DB.getAll('warehouses'),
    DB.getAll('productCategories').catch(() => []),
    DB.getAll('customerTiers').catch(() => []),
    DB.getAll('sales').catch(() => []),
    DB.getAll('purchases').catch(() => []),
    DB.getAll('transfers').catch(() => []),
    DB.getAll('adjustments').catch(() => []),
    DB.getAll('settings').catch(() => [])
  ]);

  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const settings = settingsList[0] || {};
  const matrix = StockControl.buildInventoryMatrix(products, sales, purchases, allWarehouses);

  const TABS = [
    { id: 'products', label: 'Products & Stock', icon: 'fa-boxes-stacked' },
    { id: 'transfers', label: 'Stock Transfers', icon: 'fa-truck-arrow-right' },
    { id: 'adjustments', label: 'Stock Adjustments', icon: 'fa-sliders' }
  ];

  container.innerHTML = `
    <div class="card p-2 mb-4 flex gap-1.5 overflow-x-auto">
      ${TABS.map(t => `
        <button type="button" data-itab="${t.id}" class="tab-btn ${initialTab === t.id ? 'active' : ''}">
          <i class="fa-solid ${t.icon} mr-1"></i>${t.label}
        </button>`).join('')}
    </div>
    <div id="inv-panel"></div>
  `;

  container.querySelectorAll('[data-itab]').forEach(btn => {
    btn.onclick = () => renderInventory(container, btn.dataset.itab);
  });

  const panel = document.getElementById('inv-panel');

  /* =========================================================
     TAB 1: PRODUCTS SETUP
     ========================================================= */
  if (initialTab === 'products') {
    const defWhId = BranchGuard.getDefaultWarehouseId(allWarehouses) || warehouses[0]?.id || '';
    const whMap = {};
    allWarehouses.forEach(w => { whMap[w.id] = w.name; });

    const totalSkus = products.length;
    const totalUnits = products.reduce((s, p) => s + warehouses.reduce((a, w) => a + Number(p.stock?.[w.id] || 0), 0), 0);
    const totalVal = products.reduce((s, p) => s + warehouses.reduce((a, w) => a + Number(p.stock?.[w.id] || 0), 0) * Number(p.cost || 0), 0);
    const lowStockCnt = products.filter(p => {
      const oh = warehouses.reduce((a, w) => a + Number(p.stock?.[w.id] || 0), 0);
      return Number(p.reorderLevel || 0) > 0 && oh <= Number(p.reorderLevel || 0);
    }).length;

    let curPage = 1;
    let pageSize = 50;

    panel.innerHTML = `
      <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
        <div class="kpi-card"><p class="text-xs text-slate-500">Total Products (SKU)</p><p class="text-xl font-bold text-slate-800">${totalSkus.toLocaleString()}</p></div>
        <div class="kpi-card"><p class="text-xs text-slate-500">Total On-Hand Units</p><p class="text-xl font-bold text-blue-600">${totalUnits.toLocaleString()}</p></div>
        ${canCost() ? `<div class="kpi-card"><p class="text-xs text-slate-500">Inventory Value (Cost)</p><p class="text-xl font-bold text-emerald-600">${Utils.formatMoney(totalVal)}</p></div>` : `<div class="kpi-card"><p class="text-xs text-slate-500">Active Warehouses</p><p class="text-xl font-bold text-indigo-600">${warehouses.length}</p></div>`}
        <div class="kpi-card"><p class="text-xs text-slate-500">Low / Reorder Alert</p><p class="text-xl font-bold text-rose-600">${lowStockCnt}</p></div>
      </div>

      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div class="flex flex-wrap gap-2">
          ${canMod() ? `<button type="button" id="btn-add-prod" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add Product</button>` : ''}
          <button type="button" id="btn-exp-prod" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel') || 'Export Excel'}</button>
          ${canMod() ? `<label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel') || 'Import Excel'}<input type="file" id="inp-imp-prod" accept=".xlsx,.csv" class="hidden" /></label>` : ''}
        </div>
        <div class="flex flex-wrap gap-2 items-center">
          <select id="prod-pgsize" class="input-field w-24 text-xs"><option value="25">25 / pg</option><option value="50" selected>50 / pg</option><option value="100">100 / pg</option><option value="99999">All</option></select>
          <select id="prod-wh-flt" class="input-field w-36 text-xs"><option value="">All Locations</option>${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}</select>
          <select id="prod-cat-flt" class="input-field w-36 text-xs"><option value="">All Categories</option>${[...new Set(products.map(p => p.category).filter(Boolean))].map(c => `<option>${c}</option>`).join('')}</select>
          <div class="flex gap-1">
            <input id="prod-search" class="input-field w-44 sm:w-52 text-xs" placeholder="Search SKU, Name, Barcode..." />
            <button type="button" id="prod-scan-flt" class="btn-secondary px-2.5 text-xs text-blue-700 border-blue-200 bg-blue-50/70" title="Scan"><i class="fa-solid fa-qrcode"></i></button>
          </div>
        </div>
      </div>

      <div class="card overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr>
                <th class="p-3">Product / SKU</th>
                <th class="p-3">Category / Unit</th>
                ${canCost() ? `<th class="p-3 text-right">Cost</th>` : ''}
                <th class="p-3 text-right">Price</th>
                <th class="p-3 text-right">On-Hand</th>
                <th class="p-3 text-right">Avail</th>
                <th class="p-3 text-right">Actions</th>
              </tr>
            </thead>
            <tbody id="prod-tbody" class="divide-y"></tbody>
          </table>
        </div>
        <div id="prod-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
      </div>
    `;

    const catOptions = [...new Set([
      ...categories.map(c => c.name),
      ...products.map(p => p.category)
    ].filter(Boolean))].sort();

    const openProductModal = (existing = null) => {
      const p = existing || {
        sku: '', name: '', barcode: '', category: catOptions[0] || '', unit: 'pcs',
        cost: 0, price: 0, reorderLevel: 5, imageUrl: '', description: '',
        stock: {}, tierPrices: {}
      };
      const initImg = normalizeImageUrl(p.imageUrl || p.photoUrl || p.photo || p.image || '');

      Utils.openModal(existing ? `Edit Product: ${p.name}` : 'Add New Product', `
        <form id="f-prod" class="space-y-3 text-xs" novalidate>
          <div class="flex flex-wrap items-center gap-3 p-3 bg-slate-50 rounded-xl border border-slate-200">
            <div id="p-img-prev" class="w-20 h-20 rounded-xl bg-white border border-slate-200 flex items-center justify-center overflow-hidden shrink-0 p-1">
              ${initImg ? `<img src="${initImg}" class="w-full h-full object-contain rounded-lg" />` : `<i class="fa-solid fa-image text-slate-300 text-2xl"></i>`}
            </div>
            <div class="flex-1 min-w-[200px] space-y-1.5">
              <div class="flex flex-wrap items-center gap-1.5">
                <label class="btn-secondary text-[11px] py-1 px-2.5 cursor-pointer bg-white">
                  <i class="fa-solid fa-upload text-blue-600"></i> Upload Photo
                  <input type="file" id="p-img-file" accept="image/*" class="hidden" />
                </label>
                <button type="button" id="p-img-clr" class="btn-secondary text-[11px] py-1 px-2 text-rose-600 bg-white">Remove</button>
                <span class="text-[10px] text-slate-400">Upload or paste Image / Google Drive Link</span>
              </div>
              <input id="p-img-url" type="text" class="input-field text-xs py-1.5 bg-white" value="${initImg.replace(/"/g, '&quot;')}" placeholder="Paste Image URL or Google Drive Share Link..." />
            </div>
          </div>

          <div class="grid grid-cols-1 md:grid-cols-3 gap-2.5">
            <div><label class="font-semibold text-slate-600 block mb-0.5">SKU *</label><input id="p-sku" class="input-field font-mono uppercase" value="${p.sku || ''}" placeholder="e.g. SKU-1001" required /></div>
            <div class="md:col-span-2"><label class="font-semibold text-slate-600 block mb-0.5">Product Name *</label><input id="p-name" class="input-field" value="${(p.name || '').replace(/"/g, '&quot;')}" placeholder="Full product name..." required /></div>
            <div><label class="font-semibold text-slate-600 block mb-0.5">Barcode / QR Code</label><input id="p-bc" class="input-field font-mono" value="${p.barcode || ''}" placeholder="Leave blank to use SKU" /></div>
            <div>
              <label class="font-semibold text-slate-600 block mb-0.5">Category</label>
              <input id="p-cat" list="p-cat-list" class="input-field" value="${(p.category || '').replace(/"/g, '&quot;')}" placeholder="Select or type category" />
              <datalist id="p-cat-list">${catOptions.map(c => `<option value="${c}">`).join('')}</datalist>
            </div>
            <div><label class="font-semibold text-slate-600 block mb-0.5">Unit</label><input id="p-unit" class="input-field" value="${p.unit || 'pcs'}" placeholder="pcs, box, kg, bag..." /></div>
          </div>

          <div class="grid grid-cols-3 gap-2.5">
            <div><label class="font-semibold text-slate-600 block mb-0.5">Cost Price</label><input id="p-cost" type="number" min="0" step="any" class="input-field" value="${p.cost || 0}" ${!canCost() ? 'disabled' : ''} /></div>
            <div><label class="font-semibold text-blue-700 block mb-0.5">Selling Price *</label><input id="p-price" type="number" min="0" step="any" class="input-field font-bold" value="${p.price || 0}" required /></div>
            <div><label class="font-semibold text-slate-600 block mb-0.5">Reorder Level</label><input id="p-reord" type="number" min="0" step="any" class="input-field" value="${p.reorderLevel ?? 5}" /></div>
          </div>

          <div>
            <label class="font-semibold text-slate-600 block mb-0.5">Description / Specs</label>
            <textarea id="p-desc" rows="2" class="input-field" placeholder="Product details, specs, compatibility...">${p.description || p.note || ''}</textarea>
          </div>

          ${custTiers.length ? `
            <div class="p-2.5 bg-indigo-50/60 rounded-xl border border-indigo-200 space-y-1.5">
              <div class="font-bold text-indigo-900 text-[11px]"><i class="fa-solid fa-medal mr-1"></i>Custom Tier Prices (Optional — 0 uses Tier % Discount)</div>
              <div class="grid grid-cols-2 sm:grid-cols-3 gap-2">
                ${custTiers.map(t => `
                  <div>
                    <label class="text-[10px] font-semibold text-indigo-800 block">${t.name}</label>
                    <input type="number" min="0" step="any" data-tp-id="${t.id}" class="input-field text-xs py-1 bg-white" value="${p.tierPrices?.[t.id] || 0}" />
                  </div>`).join('')}
              </div>
            </div>` : ''}

          <div class="p-2.5 bg-slate-50 rounded-xl border border-slate-200 space-y-1.5">
            <div class="font-bold text-slate-700 text-[11px]"><i class="fa-solid fa-warehouse text-blue-600 mr-1"></i>${existing ? 'Current Stock by Warehouse' : 'Opening Stock by Warehouse'}</div>
            <div class="grid grid-cols-2 sm:grid-cols-3 gap-2">
              ${warehouses.map(w => `
                <div>
                  <label class="text-[10px] font-semibold text-slate-600 block truncate">${w.name}</label>
                  <input type="number" min="0" step="any" data-pwh="${w.id}" class="input-field text-xs py-1 bg-white" value="${Number(p.stock?.[w.id] || 0)}" />
                </div>`).join('')}
            </div>
          </div>

          <div class="flex justify-end gap-2 pt-2 border-t">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Product</button>
          </div>
        </form>`, 'lg');

      const prevBox = document.getElementById('p-img-prev');
      const urlInp = document.getElementById('p-img-url');

      const updatePhotoPreview = (rawSrc) => {
        const clean = normalizeImageUrl(rawSrc);
        if (clean && clean !== String(rawSrc || '').trim()) {
          urlInp.value = clean;
        }
        if (!clean) {
          prevBox.innerHTML = `<i class="fa-solid fa-image text-slate-300 text-2xl"></i>`;
          return;
        }
        prevBox.innerHTML = `<img id="p-img-live" src="${clean.replace(/"/g, '&quot;')}" class="w-full h-full object-contain rounded-lg" />`;
        const imgEl = document.getElementById('p-img-live');
        if (imgEl) {
          imgEl.onerror = () => {
            prevBox.innerHTML = `<div class="text-[9px] text-rose-600 text-center font-semibold px-1 leading-tight"><i class="fa-solid fa-lock block text-xs mb-0.5"></i>Check Public Share</div>`;
          };
        }
      };

      urlInp.addEventListener('input', Utils.debounce(() => updatePhotoPreview(urlInp.value), 250));
      urlInp.addEventListener('change', () => updatePhotoPreview(urlInp.value));

      document.getElementById('p-img-file').onchange = async (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        try {
          const dataUrl = await Utils.compressImage(file, 480, 0.8);
          urlInp.value = dataUrl;
          updatePhotoPreview(dataUrl);
        } catch (err) {
          Utils.toast('Photo upload failed: ' + err.message, 'error');
        }
      };

      document.getElementById('p-img-clr').onclick = () => {
        urlInp.value = '';
        updatePhotoPreview('');
      };

      document.getElementById('f-prod').onsubmit = async (e) => {
        e.preventDefault();
        const sku = document.getElementById('p-sku').value.trim().toUpperCase();
        const name = document.getElementById('p-name').value.trim();
        if (!sku || !name) return Utils.toast('SKU and Product Name are required', 'error');

        const dup = products.find(x => x.id !== p.id && String(x.sku || '').toUpperCase() === sku);
        if (dup) return Utils.toast(`SKU "${sku}" already exists!`, 'error');

        const stock = { ...(p.stock || {}) };
        document.querySelectorAll('[data-pwh]').forEach(el => {
          stock[el.dataset.pwh] = Math.max(0, Number(el.value || 0));
        });

        const tierPrices = { ...(p.tierPrices || {}) };
        document.querySelectorAll('[data-tp-id]').forEach(el => {
          const v = Number(el.value || 0);
          if (v > 0) tierPrices[el.dataset.tpId] = v;
          else delete tierPrices[el.dataset.tpId];
        });

        const cost = canCost() ? Math.max(0, Number(document.getElementById('p-cost').value || 0)) : Number(p.cost || 0);
        const saved = await DB.save('products', {
          ...p,
          sku,
          name,
          barcode: document.getElementById('p-bc').value.trim() || sku,
          category: document.getElementById('p-cat').value.trim(),
          unit: document.getElementById('p-unit').value.trim() || 'pcs',
          cost,
          price: Math.max(0, Number(document.getElementById('p-price').value || 0)),
          reorderLevel: Math.max(0, Number(document.getElementById('p-reord').value || 0)),
          imageUrl: normalizeImageUrl(urlInp.value),
          description: document.getElementById('p-desc').value.trim(),
          tierPrices,
          stock
        });

        if (!existing) {
          for (const [whId, qty] of Object.entries(stock)) {
            if (Number(qty) > 0) {
              await FIFO.addLayer({ productId: saved.id, warehouseId: whId, qty: Number(qty), unitCost: cost, date: Utils.today(), refNo: 'OPENING', source: 'OPENING' });
            }
          }
        }
        await Audit.log(existing ? 'PRODUCT_UPDATED' : 'PRODUCT_CREATED', 'inventory', `${sku} - ${name}`);
        Utils.closeModal();
        Utils.toast(`Product "${name}" saved!`);
        renderInventory(container, 'products');
      };
    };

    const drawProducts = () => {
      const q = document.getElementById('prod-search').value.trim().toLowerCase();
      const whFlt = document.getElementById('prod-wh-flt').value;
      const catFlt = document.getElementById('prod-cat-flt').value;

      const list = products.filter(p =>
        (!catFlt || p.category === catFlt) &&
        (!q || `${p.sku || ''} ${p.name || ''} ${p.barcode || ''} ${p.category || ''} ${p.description || ''}`.toLowerCase().includes(q))
      );

      const tbody = document.getElementById('prod-tbody');
      const pager = document.getElementById('prod-pager');
      const colSpan = canCost() ? 7 : 6;

      const res = Utils.paginateTable({
        rows: list, page: curPage, pageSize, tbodyEl: tbody, pagerEl: pager,
        renderRow: (p) => {
          const oh = whFlt
            ? Number(p.stock?.[whFlt] || 0)
            : warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
          const m = matrix.byProduct[p.id];
          const avail = whFlt
            ? (m?.byWarehouse?.[whFlt]?.available ?? oh)
            : warehouses.reduce((s, w) => s + (m?.byWarehouse?.[w.id]?.available ?? Number(p.stock?.[w.id] || 0)), 0);
          const isLow = Number(p.reorderLevel || 0) > 0 && oh <= Number(p.reorderLevel || 0);
          const img = normalizeImageUrl(p.imageUrl || p.photoUrl || p.photo || p.image || '');

          return `
            <tr class="hover:bg-slate-50">
              <td class="p-3">
                <div class="flex items-center gap-2.5">
                  <div class="w-9 h-9 rounded-lg bg-slate-100 border flex items-center justify-center overflow-hidden shrink-0">
                    ${img ? `<img src="${img}" class="w-full h-full object-cover" loading="lazy" />` : `<i class="fa-solid fa-box text-slate-300"></i>`}
                  </div>
                  <div class="min-w-0">
                    <div class="font-bold text-slate-800 truncate max-w-[220px]">${p.name}</div>
                    <div class="font-mono text-[10px] text-slate-400">${p.sku}${p.barcode && p.barcode !== p.sku ? ` • ${p.barcode}` : ''}</div>
                  </div>
                </div>
              </td>
              <td class="p-3"><span class="badge bg-slate-100 text-slate-700">${p.category || '-'}</span> <span class="text-slate-400 ml-1">${p.unit || 'pcs'}</span></td>
              ${canCost() ? `<td class="p-3 text-right text-slate-600" data-sort="${p.cost || 0}">${Utils.formatMoney(p.cost || 0)}</td>` : ''}
              <td class="p-3 text-right font-bold text-blue-700" data-sort="${p.price || 0}">${Utils.formatMoney(p.price || 0)}</td>
              <td class="p-3 text-right font-extrabold ${isLow ? 'text-rose-600' : 'text-slate-800'}" data-sort="${oh}">${oh.toLocaleString()}</td>
              <td class="p-3 text-right font-bold ${avail > 0 ? 'text-emerald-700' : 'text-rose-600'}" data-sort="${avail}">${avail.toLocaleString()}</td>
              <td class="p-3 text-right whitespace-nowrap space-x-1">
                <button type="button" data-pr-bc="${p.id}" class="btn-secondary text-[11px] py-1 px-2" title="Print QR / Barcode"><i class="fa-solid fa-qrcode"></i></button>
                ${canMod() ? `<button type="button" data-ed-p="${p.id}" class="text-blue-600 font-semibold px-1">Edit</button><button type="button" data-dl-p="${p.id}" class="text-rose-600 px-1">Delete</button>` : ''}
              </td>
            </tr>`;
        },
        emptyHtml: `<tr><td colspan="${colSpan}" class="p-8 text-center text-slate-400">No products found.</td></tr>`,
        onPageChange: (nextPg) => { curPage = nextPg; drawProducts(); }
      });
      curPage = res.page;

      tbody.querySelectorAll('[data-pr-bc]').forEach(b => b.onclick = () => {
        const prod = products.find(x => x.id === b.dataset.prBc);
        if (!prod) return;
        const cnt = prompt(`Print how many QR/Barcode labels for "${prod.name}"?`, '2');
        if (!cnt || Number(cnt) <= 0) return;
        BarcodeTool.printLabels(prod, Number(cnt), settings.companyName || 'SmartBiz ERP', settings.barcodeConfig || {});
      });
      tbody.querySelectorAll('[data-ed-p]').forEach(b => b.onclick = () => openProductModal(products.find(x => x.id === b.dataset.edP)));
      tbody.querySelectorAll('[data-dl-p]').forEach(b => b.onclick = async () => {
        const prod = products.find(x => x.id === b.dataset.dlP);
        if (!prod || !confirm(`Delete product "${prod.name}" (${prod.sku})?`)) return;
        await DB.remove('products', prod.id);
        await Audit.log('PRODUCT_DELETED', 'inventory', `${prod.sku} - ${prod.name}`);
        Utils.toast('Product deleted!');
        renderInventory(container, 'products');
      });
      Utils.enableTableSort?.(panel);
    };

    if (canMod()) {
      document.getElementById('btn-add-prod').onclick = () => openProductModal();
      document.getElementById('inp-imp-prod').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
        let imported = 0;
        for (const r of rows) {
          const name = String(r.Name || r.ProductName || '').trim();
          const sku = String(r.SKU || r.Code || '').trim().toUpperCase() || `SKU-${Math.floor(10000 + Math.random() * 90000)}`;
          if (!name) continue;
          const existing = products.find(x => String(x.sku || '').toUpperCase() === sku);
          const whObj = warehouses.find(w =>
            String(w.name || '').toLowerCase() === String(r.Warehouse || '').toLowerCase() ||
            String(w.code || '').toLowerCase() === String(r.Warehouse || '').toLowerCase()
          ) || warehouses.find(w => w.id === defWhId) || warehouses[0];
          const stockQty = Number(r.Stock ?? r.Qty ?? 0) || 0;
          const stockMap = { ...(existing?.stock || {}) };
          if (whObj && stockQty > 0) stockMap[whObj.id] = stockQty;

          const cost = Number(r.Cost || 0) || 0;
          const saved = await DB.save('products', {
            ...(existing || {}),
            sku,
            name,
            barcode: String(r.Barcode || existing?.barcode || sku).trim(),
            category: String(r.Category || existing?.category || '').trim(),
            unit: String(r.Unit || existing?.unit || 'pcs').trim(),
            cost,
            price: Number(r.Price || existing?.price || 0) || 0,
            reorderLevel: Number(r.ReorderLevel ?? existing?.reorderLevel ?? 5) || 0,
            imageUrl: normalizeImageUrl(r.ImageUrl || existing?.imageUrl || ''),
            description: String(r.Description || r.Note || existing?.description || '').trim(),
            stock: stockMap
          });

          if (!existing && whObj && stockQty > 0) {
            await FIFO.addLayer({ productId: saved.id, warehouseId: whObj.id, qty: stockQty, unitCost: cost, date: Utils.today(), refNo: 'IMPORT', source: 'IMPORT' });
          }
          imported++;
        }
        if (imported === 0) Utils.toast('No valid rows with Product Name were found.', 'warning');
        renderInventory(container, 'products');
      }, { preset: 'products' });
    }

    document.getElementById('btn-exp-prod').onclick = () => {
      const defWhName = whMap[defWhId] || warehouses[0]?.name || '';
      const exportRows = products.map(p => {
        const firstWhId = Object.keys(p.stock || {}).find(id => Number(p.stock[id] || 0) > 0) || defWhId;
        const totStock = warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
        return {
          SKU: p.sku || '',
          Name: p.name || '',
          Barcode: p.barcode || p.sku || '',
          Category: p.category || '',
          Unit: p.unit || 'pcs',
          Cost: canCost() ? Number(p.cost || 0) : 0,
          Price: Number(p.price || 0),
          ReorderLevel: Number(p.reorderLevel || 0),
          Stock: totStock,
          Warehouse: whMap[firstWhId] || defWhName,
          ImageUrl: p.imageUrl || '',
          Description: p.description || p.note || ''
        };
      });
      ExcelTool.exportJSON(exportRows, `Products_${Utils.today()}.xlsx`, 'Products');
    };

    document.getElementById('prod-search').oninput = Utils.debounce(() => { curPage = 1; drawProducts(); }, 200);
    document.getElementById('prod-wh-flt').onchange = () => { curPage = 1; drawProducts(); };
    document.getElementById('prod-cat-flt').onchange = () => { curPage = 1; drawProducts(); };
    document.getElementById('prod-pgsize').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawProducts(); };
    document.getElementById('prod-scan-flt').onclick = () => runScan((code) => {
      document.getElementById('prod-search').value = String(code || '').trim();
      curPage = 1;
      drawProducts();
    });
    drawProducts();
  }

  /* =========================================================
     TAB 2: STOCK TRANSFERS
     ========================================================= */
  else if (initialTab === 'transfers') {
    panel.innerHTML = `
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div class="flex gap-2">
          <button type="button" id="btn-new-tr" class="btn-primary text-xs"><i class="fa-solid fa-truck-arrow-right"></i> New Stock Transfer</button>
          <button type="button" id="btn-exp-tr" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        </div>
        <input id="tr-search" class="input-field w-52 text-xs" placeholder="Search Transfer No, WH..." />
      </div>
      <div class="card overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Transfer No / Date</th><th class="p-3">From → To Warehouse</th><th class="p-3">Items</th><th class="p-3">Note</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody id="tr-tbody" class="divide-y"></tbody>
        </table>
      </div>
    `;

    const openTransferModal = () => {
      if (warehouses.length < 2) return Utils.toast('Need at least 2 warehouses to transfer stock.', 'error');
      const lines = [{ productId: '', qty: 1 }];
      let trPickers = [];

      Utils.openModal('New Multi-Item Stock Transfer', `
        <form id="f-tr" class="space-y-3 text-xs" novalidate>
          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
            <div><label class="font-semibold block mb-0.5">Date</label><input id="tr-date" type="date" class="input-field" value="${Utils.today()}" /></div>
            <div><label class="font-semibold block mb-0.5">From Warehouse *</label><select id="tr-from" class="input-field">${warehouses.map((w, i) => `<option value="${w.id}" ${i === 0 ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
            <div><label class="font-semibold block mb-0.5">To Warehouse *</label><select id="tr-to" class="input-field">${warehouses.map((w, i) => `<option value="${w.id}" ${i === 1 ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
          </div>

          <div class="border border-slate-200 rounded-xl overflow-hidden bg-white">
            <div class="overflow-x-auto max-h-60">
              <table class="w-full text-xs text-left">
                <thead class="bg-slate-50 border-b text-slate-500 text-[11px]">
                  <tr><th class="p-1.5 min-w-[240px]">Item (Type keyword to shortlist)</th><th class="p-1.5 text-right w-24">Source Stk</th><th class="p-1.5 text-center w-24">Transfer Qty</th><th class="p-1.5 w-8"></th></tr>
                </thead>
                <tbody id="tr-lines-body" class="divide-y divide-slate-100"></tbody>
              </table>
            </div>
            <div class="px-2.5 py-1.5 bg-slate-50 border-t flex gap-1.5">
              <button type="button" id="tr-add-ln" class="btn-primary text-[11px] py-1 px-2.5"><i class="fa-solid fa-plus"></i> Add Item</button>
              <button type="button" id="tr-scan-ln" class="btn-secondary text-[11px] py-1 px-2.5 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode"></i> Scan</button>
            </div>
          </div>

          <div><label class="font-semibold block mb-0.5">Transfer Remarks</label><input id="tr-note" class="input-field" placeholder="Reason / driver / note..." /></div>
          <div class="flex justify-end gap-2 pt-2 border-t">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary"><i class="fa-solid fa-check"></i> Confirm Transfer</button>
          </div>
        </form>`, 'lg');

      const drawLines = () => {
        trPickers.forEach(pk => pk?.destroy?.());
        trPickers = [];
        const fromId = document.getElementById('tr-from').value;
        const tbody = document.getElementById('tr-lines-body');
        tbody.innerHTML = lines.map((l, idx) => {
          const p = l.productId ? products.find(x => x.id === l.productId) : null;
          const avail = p ? Number(p.stock?.[fromId] || 0) : 0;
          return `
            <tr>
              <td class="p-1.5"><div id="tr-pp-${idx}"></div></td>
              <td class="p-1.5 text-right font-bold ${p && avail < Number(l.qty || 0) ? 'text-rose-600' : 'text-slate-600'}">${p ? avail : '-'}</td>
              <td class="p-1.5"><input type="number" min="1" step="any" data-trq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}" /></td>
              <td class="p-1.5 text-center"><button type="button" data-trrm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
            </tr>`;
        }).join('');

        lines.forEach((l, idx) => {
          const pk = Utils.mountProductPicker(document.getElementById(`tr-pp-${idx}`), {
            products, selectedId: l.productId || '', placeholder: 'Type SKU, Name, Barcode...',
            metaFn: (p) => `${p.sku || '-'} • Source OH: ${Number(p.stock?.[fromId] || 0)}`,
            onSelect: (p) => { lines[idx].productId = p?.id || ''; drawLines(); }
          });
          trPickers.push(pk);
        });

        tbody.querySelectorAll('[data-trq]').forEach(el => el.oninput = () => { lines[el.dataset.trq].qty = Number(el.value) || 0; });
        tbody.querySelectorAll('[data-trrm]').forEach(el => el.onclick = () => { lines.splice(Number(el.dataset.trrm), 1); drawLines(); });
      };

      drawLines();
      document.getElementById('tr-from').onchange = drawLines;
      document.getElementById('tr-add-ln').onclick = () => {
        lines.push({ productId: '', qty: 1 });
        drawLines();
        trPickers[trPickers.length - 1]?.focus?.();
      };
      document.getElementById('tr-scan-ln').onclick = () => runScan((code) => {
        const hit = findProdByCode(products, code);
        if (!hit) return Utils.toast(`Code "${code}" not found`, 'error');
        const ex = lines.find(l => l.productId === hit.id);
        if (ex) ex.qty = Number(ex.qty || 0) + 1;
        else {
          const blankIdx = lines.findIndex(l => !l.productId);
          if (blankIdx >= 0) lines[blankIdx] = { productId: hit.id, qty: 1 };
          else lines.push({ productId: hit.id, qty: 1 });
        }
        drawLines();
      });

      document.getElementById('f-tr').onsubmit = async (e) => {
        e.preventDefault();
        const fromId = document.getElementById('tr-from').value;
        const toId = document.getElementById('tr-to').value;
        if (fromId === toId) return Utils.toast('Source and Target Warehouse must be different', 'error');
        const valid = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!valid.length) return Utils.toast('Select at least one item', 'error');

        const date = document.getElementById('tr-date').value || Utils.today();
        const note = document.getElementById('tr-note').value.trim();
        const fromWh = warehouses.find(w => w.id === fromId);
        const toWh = warehouses.find(w => w.id === toId);
        const freshProds = await DB.getAll('products');

        for (const l of valid) {
          const p = freshProds.find(x => x.id === l.productId);
          const have = Number(p?.stock?.[fromId] || 0);
          if (have < Number(l.qty)) return Utils.toast(`Insufficient stock for ${p?.name} in ${fromWh?.name} (Have ${have})`, 'error');
        }

        const transferNo = Utils.genDocNo('TRF');
        const savedItems = [];
        for (const l of valid) {
          const p = freshProds.find(x => x.id === l.productId);
          const qty = Number(l.qty);
          const fRes = await FIFO.consume({ productId: p.id, warehouseId: fromId, qty, fallbackCost: Number(p.cost || 0) });
          await FIFO.addLayer({ productId: p.id, warehouseId: toId, qty, unitCost: fRes.avgUnitCost || Number(p.cost || 0), date, refNo: transferNo, source: 'TRANSFER_IN' });
          p.stock = p.stock || {};
          p.stock[fromId] = Math.max(0, Number(p.stock[fromId] || 0) - qty);
          p.stock[toId] = Number(p.stock[toId] || 0) + qty;
          await DB.save('products', p);
          await WMSEngine.logMovement({ type: 'OUT', date, warehouseId: fromId, warehouseName: fromWh?.name || fromId, product: p, qty, refType: 'TRANSFER', refDocNo: transferNo, note: `To ${toWh?.name}` });
          await WMSEngine.logMovement({ type: 'IN', date, warehouseId: toId, warehouseName: toWh?.name || toId, product: p, qty, refType: 'TRANSFER', refDocNo: transferNo, note: `From ${fromWh?.name}` });
          savedItems.push({ productId: p.id, sku: p.sku || '', productName: p.name, qty, fifoCost: fRes.totalCost });
        }

        await DB.save('transfers', { transferNo, date, fromId, fromName: fromWh?.name || fromId, toId, toName: toWh?.name || toId, items: savedItems, note });
        await Audit.log('STOCK_TRANSFER', 'inventory', `${transferNo}: ${fromWh?.name} -> ${toWh?.name}`);
        trPickers.forEach(pk => pk?.destroy?.());
        Utils.closeModal();
        Utils.toast(`Transfer ${transferNo} completed!`);
        renderInventory(container, 'transfers');
      };
    };

    const drawTransfers = () => {
      const q = document.getElementById('tr-search').value.trim().toLowerCase();
      const list = transfers.filter(t => !q || `${t.transferNo} ${t.fromName} ${t.toName} ${t.note || ''}`.toLowerCase().includes(q)).slice().reverse();
      const tbody = document.getElementById('tr-tbody');
      tbody.innerHTML = !list.length
        ? `<tr><td colspan="5" class="p-8 text-center text-slate-400">No stock transfers recorded.</td></tr>`
        : list.map(t => {
            const its = getTransferItems(t);
            return `
              <tr class="hover:bg-slate-50">
                <td class="p-3"><div class="font-mono font-bold">${t.transferNo || t.id}</div><div class="text-[10px] text-slate-400">${t.date}</div></td>
                <td class="p-3 font-semibold">${t.fromName} <i class="fa-solid fa-arrow-right text-slate-400 mx-1"></i> ${t.toName}</td>
                <td class="p-3">${its.map(i => `<span class="badge bg-indigo-50 text-indigo-700 mr-1">${i.productName} ×${i.qty}</span>`).join('')}</td>
                <td class="p-3 text-slate-500">${t.note || '-'}</td>
                <td class="p-3 text-right">
                  <button type="button" data-pr-tr="${t.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
                </td>
              </tr>`;
          }).join('');

      tbody.querySelectorAll('[data-pr-tr]').forEach(b => b.onclick = () => {
        const t = transfers.find(x => x.id === b.dataset.prTr);
        if (!t) return;
        const its = getTransferItems(t);
        Utils.printDocument({
          title: 'STOCK TRANSFER NOTE', docNo: t.transferNo || t.id, date: t.date, statusBadge: 'COMPLETED',
          partyTitle: 'Transfer Route', partyName: `${t.fromName} → ${t.toName}`, partyMeta: t.note || '',
          bodyHTML: `<table><thead><tr><th>SKU</th><th>Product</th><th style="text-align:right;">Qty</th></tr></thead><tbody>${its.map(i => `<tr><td style="font-family:monospace;">${i.sku || '-'}</td><td><strong>${i.productName}</strong></td><td style="text-align:right;font-weight:700;">${i.qty}</td></tr>`).join('')}</tbody></table>`,
          settings, forceA4: true
        });
      });
      Utils.enableTableSort?.(panel);
    };

    document.getElementById('btn-new-tr').onclick = openTransferModal;
    document.getElementById('btn-exp-tr').onclick = () => ExcelTool.exportJSON(transfers, `Stock_Transfers_${Utils.today()}.xlsx`, 'Transfers');
    document.getElementById('tr-search').oninput = Utils.debounce(drawTransfers, 200);
    drawTransfers();
  }

  /* =========================================================
     TAB 3: STOCK ADJUSTMENTS
     ========================================================= */
  else if (initialTab === 'adjustments') {
    panel.innerHTML = `
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div class="flex gap-2">
          <button type="button" id="btn-new-adj" class="btn-primary text-xs"><i class="fa-solid fa-sliders"></i> New Stock Adjustment</button>
          <button type="button" id="btn-exp-adj" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        </div>
        <input id="adj-search" class="input-field w-52 text-xs" placeholder="Search Adj No, Reason..." />
      </div>
      <div class="card overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Adj No / Date</th><th class="p-3">Warehouse</th><th class="p-3">Adjusted Items</th><th class="p-3">Reason</th></tr>
          </thead>
          <tbody id="adj-tbody" class="divide-y"></tbody>
        </table>
      </div>
    `;

    const openAdjModal = () => {
      const defWh = BranchGuard.getDefaultWarehouseId(allWarehouses) || warehouses[0]?.id || '';
      const lines = [{ productId: '', delta: 1 }];
      let adjPickers = [];

      Utils.openModal('New Multi-Item Stock Adjustment', `
        <form id="f-adj" class="space-y-3 text-xs" novalidate>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            <div><label class="font-semibold block mb-0.5">Date</label><input id="adj-date" type="date" class="input-field" value="${Utils.today()}" /></div>
            <div><label class="font-semibold block mb-0.5">Warehouse *</label><select id="adj-wh" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === defWh ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
          </div>

          <div class="border border-slate-200 rounded-xl overflow-hidden bg-white">
            <div class="overflow-x-auto max-h-60">
              <table class="w-full text-xs text-left">
                <thead class="bg-slate-50 border-b text-slate-500 text-[11px]">
                  <tr><th class="p-1.5 min-w-[240px]">Item (Type keyword to shortlist)</th><th class="p-1.5 text-right w-24">Current Stk</th><th class="p-1.5 text-center w-28">Adjust (+/-)</th><th class="p-1.5 w-8"></th></tr>
                </thead>
                <tbody id="adj-lines-body" class="divide-y divide-slate-100"></tbody>
              </table>
            </div>
            <div class="px-2.5 py-1.5 bg-slate-50 border-t flex gap-1.5">
              <button type="button" id="adj-add-ln" class="btn-primary text-[11px] py-1 px-2.5"><i class="fa-solid fa-plus"></i> Add Item</button>
              <button type="button" id="adj-scan-ln" class="btn-secondary text-[11px] py-1 px-2.5 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode"></i> Scan</button>
            </div>
          </div>

          <div><label class="font-semibold block mb-0.5">Adjustment Reason *</label><input id="adj-reason" class="input-field" placeholder="e.g. Stock Count Variance, Damaged, Expired..." required /></div>
          <div class="flex justify-end gap-2 pt-2 border-t">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary"><i class="fa-solid fa-check"></i> Save Adjustment</button>
          </div>
        </form>`, 'lg');

      const drawLines = () => {
        adjPickers.forEach(pk => pk?.destroy?.());
        adjPickers = [];
        const whId = document.getElementById('adj-wh').value;
        const tbody = document.getElementById('adj-lines-body');
        tbody.innerHTML = lines.map((l, idx) => {
          const p = l.productId ? products.find(x => x.id === l.productId) : null;
          const cur = p ? Number(p.stock?.[whId] || 0) : 0;
          return `
            <tr>
              <td class="p-1.5"><div id="adj-pp-${idx}"></div></td>
              <td class="p-1.5 text-right font-bold text-slate-600">${p ? cur : '-'}</td>
              <td class="p-1.5"><input type="number" step="any" data-adjd="${idx}" class="input-field text-xs py-1 text-center font-bold ${Number(l.delta) >= 0 ? 'text-emerald-700' : 'text-rose-600'}" value="${l.delta}" /></td>
              <td class="p-1.5 text-center"><button type="button" data-adjrm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
            </tr>`;
        }).join('');

        lines.forEach((l, idx) => {
          const pk = Utils.mountProductPicker(document.getElementById(`adj-pp-${idx}`), {
            products, selectedId: l.productId || '', placeholder: 'Type SKU, Name, Barcode...',
            metaFn: (p) => `${p.sku || '-'} • Current OH: ${Number(p.stock?.[whId] || 0)}`,
            onSelect: (p) => { lines[idx].productId = p?.id || ''; drawLines(); }
          });
          adjPickers.push(pk);
        });

        tbody.querySelectorAll('[data-adjd]').forEach(el => el.oninput = () => {
          lines[el.dataset.adjd].delta = Number(el.value) || 0;
          el.classList.toggle('text-emerald-700', Number(el.value) >= 0);
          el.classList.toggle('text-rose-600', Number(el.value) < 0);
        });
        tbody.querySelectorAll('[data-adjrm]').forEach(el => el.onclick = () => { lines.splice(Number(el.dataset.adjrm), 1); drawLines(); });
      };

      drawLines();
      document.getElementById('adj-wh').onchange = drawLines;
      document.getElementById('adj-add-ln').onclick = () => {
        lines.push({ productId: '', delta: 1 });
        drawLines();
        adjPickers[adjPickers.length - 1]?.focus?.();
      };
      document.getElementById('adj-scan-ln').onclick = () => runScan((code) => {
        const hit = findProdByCode(products, code);
        if (!hit) return Utils.toast(`Code "${code}" not found`, 'error');
        const blankIdx = lines.findIndex(l => !l.productId);
        if (blankIdx >= 0) lines[blankIdx] = { productId: hit.id, delta: 1 };
        else lines.push({ productId: hit.id, delta: 1 });
        drawLines();
      });

      document.getElementById('f-adj').onsubmit = async (e) => {
        e.preventDefault();
        const reason = document.getElementById('adj-reason').value.trim();
        if (!reason) return Utils.toast('Enter adjustment reason', 'error');
        const valid = lines.filter(l => l.productId && Number(l.delta) !== 0);
        if (!valid.length) return Utils.toast('Select at least one item with non-zero adjustment', 'error');

        const whId = document.getElementById('adj-wh').value;
        const wh = warehouses.find(w => w.id === whId);
        const date = document.getElementById('adj-date').value || Utils.today();
        const adjNo = Utils.genDocNo('ADJ');
        const freshProds = await DB.getAll('products');
        const savedItems = [];

        for (const l of valid) {
          const p = freshProds.find(x => x.id === l.productId);
          if (!p) continue;
          const delta = Number(l.delta);
          p.stock = p.stock || {};
          p.stock[whId] = Math.max(0, Number(p.stock[whId] || 0) + delta);
          await DB.save('products', p);

          if (delta > 0) {
            await FIFO.addLayer({ productId: p.id, warehouseId: whId, qty: delta, unitCost: Number(p.cost || 0), date, refNo: adjNo, source: 'ADJUSTMENT' });
            await WMSEngine.logMovement({ type: 'IN', date, warehouseId: whId, warehouseName: wh?.name || whId, product: p, qty: delta, refType: 'ADJUSTMENT', refDocNo: adjNo, note: reason });
          } else {
            await FIFO.consume({ productId: p.id, warehouseId: whId, qty: Math.abs(delta), fallbackCost: Number(p.cost || 0) });
            await WMSEngine.logMovement({ type: 'OUT', date, warehouseId: whId, warehouseName: wh?.name || whId, product: p, qty: Math.abs(delta), refType: 'ADJUSTMENT', refDocNo: adjNo, note: reason });
          }
          savedItems.push({ productId: p.id, sku: p.sku || '', productName: p.name, warehouseId: whId, warehouseName: wh?.name || whId, delta });
        }

        await DB.save('adjustments', { adjNo, date, warehouseId: whId, warehouseName: wh?.name || whId, reason, items: savedItems });
        await Audit.log('STOCK_ADJUSTMENT', 'inventory', `${adjNo}: ${reason}`);
        adjPickers.forEach(pk => pk?.destroy?.());
        Utils.closeModal();
        Utils.toast(`Adjustment ${adjNo} saved!`);
        renderInventory(container, 'adjustments');
      };
    };

    const drawAdjustments = () => {
      const q = document.getElementById('adj-search').value.trim().toLowerCase();
      const list = adjustments.filter(a => !q || `${a.adjNo} ${a.warehouseName} ${a.reason}`.toLowerCase().includes(q)).slice().reverse();
      document.getElementById('adj-tbody').innerHTML = !list.length
        ? `<tr><td colspan="4" class="p-8 text-center text-slate-400">No stock adjustments recorded.</td></tr>`
        : list.map(a => {
            const its = getAdjustmentItems(a);
            return `
              <tr class="hover:bg-slate-50">
                <td class="p-3"><div class="font-mono font-bold">${a.adjNo || a.id}</div><div class="text-[10px] text-slate-400">${a.date}</div></td>
                <td class="p-3 font-semibold">${a.warehouseName || '-'}</td>
                <td class="p-3">${its.map(i => `<span class="badge ${i.delta > 0 ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-100 text-rose-700'} mr-1">${i.productName}: ${i.delta > 0 ? '+' : ''}${i.delta}</span>`).join('')}</td>
                <td class="p-3 text-slate-600">${a.reason || '-'}</td>
              </tr>`;
          }).join('');
      Utils.enableTableSort?.(panel);
    };

    document.getElementById('btn-new-adj').onclick = openAdjModal;
    document.getElementById('btn-exp-adj').onclick = () => ExcelTool.exportJSON(adjustments, `Stock_Adjustments_${Utils.today()}.xlsx`, 'Adjustments');
    document.getElementById('adj-search').oninput = Utils.debounce(drawAdjustments, 200);
    drawAdjustments();
  }
}

export const renderStockList = (c) => renderInventory(c, 'products');
export const renderProducts = (c) => renderInventory(c, 'products');
export const renderTransfers = (c) => renderInventory(c, 'transfers');
export const renderStockTransfers = (c) => renderInventory(c, 'transfers');
export const renderAdjustments = (c) => renderInventory(c, 'adjustments');
export const renderStockAdjustments = (c) => renderInventory(c, 'adjustments');
// === END OF inventory.js ===
