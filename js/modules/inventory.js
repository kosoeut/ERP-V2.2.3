import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { StockControl } from '../core/stock-control.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { BarcodeTool } from '../core/barcode.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;

function extractDriveFileId(rawUrl) {
  const u = String(rawUrl || '').trim();
  const m1 = u.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/);
  if (m1?.[1]) return m1[1];
  const m2 = u.match(/drive\.google\.com\/(?:open|uc|thumbnail)\?.*[?&]id=([a-zA-Z0-9_-]+)/);
  if (m2?.[1]) return m2[1];
  return '';
}

function normalizeImageUrl(rawUrl) {
  const u = String(rawUrl || '').trim();
  if (!u) return '';
  const driveId = extractDriveFileId(u);
  if (driveId) return `https://drive.google.com/thumbnail?id=${driveId}&sz=w1000`;
  return u;
}

function buildImgTag(rawUrl, cls, extraAttrs = '') {
  const src = normalizeImageUrl(rawUrl);
  if (!src) return '';
  const driveId = extractDriveFileId(rawUrl);
  const fallbackAttr = driveId
    ? `onerror="if(!this.dataset.fb){this.dataset.fb='1';this.src='https://lh3.googleusercontent.com/d/${driveId}';}else{this.style.display='none';}"`
    : `onerror="this.style.display='none'"`;
  return `<img src="${src.replace(/"/g, '&quot;')}" class="${cls}" ${fallbackAttr} ${extraAttrs} />`;
}

function normalizeItemType(rawType) {
  const t = String(rawType || '').trim().toLowerCase();
  if (t === 'bom') return 'bom';
  if (t === 'part' || t === 'raw') return 'part';
  return 'standard';
}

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

function getTransferItems(t) {
  if (Array.isArray(t.items) && t.items.length) return t.items;
  if (t.productId) return [{ productId: t.productId, productName: t.productName || '', qty: Number(t.qty || 0), fifoCost: t.fifoCost || 0, fifoBreakdown: t.fifoBreakdown || [] }];
  return [];
}

function getAdjustmentItems(a) {
  if (Array.isArray(a.items) && a.items.length) return a.items;
  if (a.productId) return [{ productId: a.productId, productName: a.productName || '', warehouseId: a.warehouseId, warehouseName: a.warehouseName || '', delta: Number(a.delta || 0), fifoBreakdown: a.fifoBreakdown || [] }];
  return [];
}

/* =========================================================
   360° PRODUCT INSPECTOR (WITH ON-HAND / RESERVED / ATP / INCOMING)
   ========================================================= */
async function openProductInspector(prodId) {
  const [products, warehouses, tiers, layers, sales, purchases] = await Promise.all([
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('customerTiers'),
    DB.getAll('fifoLayers'), DB.getAll('sales'), DB.getAll('purchases')
  ]);
  const p = products.find(x => x.id === prodId);
  if (!p) return;

  const matrix = StockControl.buildInventoryMatrix(products, sales, purchases, warehouses);
  const ctrl = matrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0, projected: 0, canMake: 0, byWarehouse: {} };

  const pLayers = layers.filter(l => l.productId === p.id && Number(l.remQty) > 0)
    .sort((a, b) => (a.date || '').localeCompare(b.date || ''));
  const fifoVal = pLayers.reduce((s, l) => s + (Number(l.remQty) * Number(l.unitCost)), 0);
  const recentSales = sales.filter(s => (s.items || []).some(i => i.productId === p.id)).slice(-5).reverse();
  const recentPOs = purchases.filter(po => (po.items || []).some(i => i.productId === p.id)).slice(-5).reverse();
  const prodImgRaw = p.image || p.imageUrl || '';
  const descText = p.description || p.note || '';

  Utils.openModal(`360° Product & Stock Control — ${p.sku}`, `
    <div class="space-y-4">
      <div class="flex flex-wrap gap-4 items-center p-4 bg-slate-50 rounded-xl border">
        ${prodImgRaw
          ? buildImgTag(prodImgRaw, 'w-20 h-20 rounded-xl object-cover border bg-white')
          : `<div class="w-20 h-20 rounded-xl bg-white border flex items-center justify-center text-slate-300 text-2xl"><i class="fa-solid fa-box"></i></div>`}
        <div class="flex-1 min-w-[200px]">
          <div class="flex flex-wrap items-center gap-2">
            <span class="font-mono text-xs font-bold text-blue-700">${p.sku}</span>
            <span class="badge bg-slate-200 text-slate-700"><i class="fa-solid fa-barcode mr-1"></i>${p.barcode || '-'}</span>
            ${p.type === 'bom' ? `<span class="badge bg-purple-100 text-purple-700">BOM Product</span>` : p.type === 'part' ? `<span class="badge bg-amber-100 text-amber-800">Part / Raw</span>` : `<span class="badge bg-blue-100 text-blue-700">Product</span>`}
            ${p.active === false ? `<span class="badge bg-rose-100 text-rose-700 font-bold">INACTIVE</span>` : `<span class="badge bg-emerald-100 text-emerald-700">Active</span>`}
          </div>
          <h3 class="text-lg font-extrabold text-slate-900 mt-0.5">${p.name}</h3>
          <div class="text-xs text-slate-500 mt-0.5">${p.category || 'Uncategorized'} • Unit: ${p.unit} • Min Alert: ${p.minStock}</div>
          ${descText ? `<div class="text-xs text-slate-600 mt-1 italic">${Utils.nl2br(descText)}</div>` : ''}
        </div>
        <div class="text-right">
          <div class="text-xs text-slate-500">Base Selling Price</div>
          <div class="text-xl font-extrabold text-blue-600">${Utils.formatMoney(p.price)}</div>
          ${canCost() ? `<div class="text-xs text-slate-500">Latest Cost: <strong>${Utils.formatMoney(p.cost)}</strong></div>` : ''}
        </div>
      </div>

      <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
        <div class="p-3 rounded-xl bg-slate-50 border">
          <div class="text-[11px] font-semibold text-slate-500">${p.type === 'bom' ? 'Produced On-Hand' : 'On-Hand (Physical)'}</div>
          <div class="text-lg font-extrabold text-slate-900">${ctrl.onHand} ${p.unit}</div>
          ${p.type === 'bom' ? `<div class="text-[10px] text-purple-700 font-bold mt-0.5">Can Make from Parts: ${ctrl.canMake} ${p.unit}</div>` : ''}
        </div>
        <div class="p-3 rounded-xl bg-amber-50 border border-amber-200">
          <div class="text-[11px] font-semibold text-amber-800">Reserved (Open SO)</div>
          <div class="text-lg font-extrabold text-amber-700">${ctrl.reserved} ${p.unit}</div>
        </div>
        <div class="p-3 rounded-xl bg-emerald-50 border border-emerald-200">
          <div class="text-[11px] font-semibold text-emerald-800">Available (ATP)</div>
          <div class="text-lg font-extrabold ${ctrl.available <= Number(p.minStock || 5) ? 'text-rose-600' : 'text-emerald-700'}">${ctrl.available} ${p.unit}</div>
        </div>
        <div class="p-3 rounded-xl bg-indigo-50 border border-indigo-200">
          <div class="text-[11px] font-semibold text-indigo-800">Incoming (Open PO)</div>
          <div class="text-lg font-extrabold text-indigo-700">+${ctrl.incoming} ${p.unit}</div>
        </div>
      </div>

      <div class="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-2.5 text-xs">
        ${warehouses.map(w => {
          const ws = ctrl.byWarehouse[w.id] || { onHand: Number(p.stock?.[w.id] || 0), reserved: 0, available: Number(p.stock?.[w.id] || 0), incoming: 0, canMake: 0 };
          return `
            <div class="p-3 rounded-xl bg-white border">
              <div class="font-bold text-slate-700 truncate">${w.name}</div>
              <div class="flex justify-between items-baseline mt-1">
                <span class="text-base font-extrabold ${ws.available <= 0 ? 'text-rose-500' : 'text-emerald-700'}">${ws.available} <span class="text-[10px] font-normal text-slate-400">ATP</span></span>
                <span class="text-[11px] text-slate-500">OH: <strong>${ws.onHand}</strong></span>
              </div>
              <div class="flex justify-between text-[10px] mt-1 pt-1 border-t text-slate-500">
                <span class="${ws.reserved > 0 ? 'text-amber-700 font-semibold' : ''}">Res: ${ws.reserved}</span>
                ${p.type === 'bom' ? `<span class="text-purple-700 font-semibold">Make: ${ws.canMake}</span>` : `<span class="${ws.incoming > 0 ? 'text-indigo-700 font-semibold' : ''}">In: +${ws.incoming}</span>`}
              </div>
            </div>`;
        }).join('')}
      </div>

      <div class="p-3 rounded-xl bg-indigo-50/50 border border-indigo-200 text-xs">
        <div class="font-bold text-indigo-900 mb-1.5">Customer Tier Pricing</div>
        <div class="flex flex-wrap gap-2">
          ${tiers.map(t => {
            const custom = Number(p.tierPrices?.[t.id]);
            const eff = custom > 0 ? custom : Math.round(p.price * (1 - t.discountPct / 100));
            return `<span class="badge bg-white border border-indigo-200 text-indigo-800">${t.name}: <strong class="ml-1">${Utils.formatMoney(eff)}</strong> ${custom > 0 ? '(Fixed)' : `(-${t.discountPct}%)`}</span>`;
          }).join('')}
        </div>
      </div>

      ${canCost() ? `
        <div class="card p-3">
          <div class="flex justify-between items-center mb-2">
            <span class="text-xs font-bold text-slate-700"><i class="fa-solid fa-layer-group text-emerald-600 mr-1"></i> Active FIFO Batches (${pLayers.length})</span>
            <span class="text-xs font-bold text-emerald-700">FIFO Value: ${Utils.formatMoney(fifoVal)}</span>
          </div>
          ${!pLayers.length ? `<p class="text-xs text-slate-400">No active FIFO layers recorded yet.</p>` : `
            <table class="w-full text-[11px] text-left">
              <thead class="bg-slate-50 border-b"><tr><th class="p-1.5">Date</th><th class="p-1.5">Ref / Source</th><th class="p-1.5">Warehouse</th><th class="p-1.5">Rem Qty</th><th class="p-1.5 text-right">Unit Cost</th><th class="p-1.5 text-right">Value</th></tr></thead>
              <tbody class="divide-y">
                ${pLayers.map(l => {
                  const wh = warehouses.find(w => w.id === l.warehouseId);
                  return `<tr><td class="p-1.5">${l.date}</td><td class="p-1.5 font-mono">${l.refNo} (${l.source})</td><td class="p-1.5">${wh?.name || l.warehouseId}</td><td class="p-1.5 font-bold">${l.remQty} / ${l.origQty}</td><td class="p-1.5 text-right">${Utils.formatMoney(l.unitCost)}</td><td class="p-1.5 text-right font-bold">${Utils.formatMoney(l.remQty * l.unitCost)}</td></tr>`;
                }).join('')}
              </tbody>
            </table>`}
        </div>` : ''}

      <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
        <div class="card p-3">
          <div class="font-bold mb-1.5 text-blue-700">Recent Sales (${recentSales.length})</div>
          ${!recentSales.length ? `<p class="text-slate-400">No sales yet.</p>` : recentSales.map(s => `<div class="py-1 border-b last:border-0 flex justify-between"><span><strong>${s.invoiceNo}</strong> • ${s.customerName}</span><span>${s.date}</span></div>`).join('')}
        </div>
        <div class="card p-3">
          <div class="font-bold mb-1.5 text-emerald-700">Recent Purchases (${recentPOs.length})</div>
          ${!recentPOs.length ? `<p class="text-slate-400">No purchases yet.</p>` : recentPOs.map(po => `<div class="py-1 border-b last:border-0 flex justify-between"><span><strong>${po.poNo}</strong> • ${po.supplierName}</span><span>${po.date}</span></div>`).join('')}
        </div>
      </div>
    </div>
  `, 'lg');
}

/* =========================================================
1. PRODUCTS SETUP (PRODUCT / BOM / PART + INACTIVE ON-DEMAND)
   ========================================================= */
export async function renderProducts(container) {
  const [products, warehouses, tiers, categories, sales, purchases, settingsList] = await Promise.all([
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('customerTiers'),
    DB.getAll('productCategories'), DB.getAll('sales'), DB.getAll('purchases'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const companyName = settings.companyName || 'SmartBiz ERP';
  const l1Cats = categories.filter(c => c.level === 1);
  const matrix = StockControl.buildInventoryMatrix(products, sales, purchases, warehouses);

  const activeProducts = products.filter(p => p.active !== false);
  const inactiveProducts = products.filter(p => p.active === false);

  let statusMode = 'active'; // 'active' (default) | 'inactive' | 'all'
  let typeFilter = '';    // '' | 'standard' | 'bom' | 'part'
  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-add-prod" class="btn-primary"><i class="fa-solid fa-plus"></i> Add Product / Part</button>
        <button id="btn-exp-prod" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer">
          <i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}
          <input type="file" id="inp-imp-prod" accept=".xlsx,.xls,.csv" class="hidden" />
        </label>
        ${inactiveProducts.length > 0 ? `
          <button type="button" id="btn-toggle-inactive" class="btn-secondary text-xs text-slate-600">
            <i class="fa-solid fa-box-archive text-amber-600"></i> Load Inactive (${inactiveProducts.length})
          </button>` : ''}
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="prod-type-flt" class="input-field w-36 text-xs font-semibold">
          <option value="">All Types</option>
          <option value="standard">Product / Standard</option>
          <option value="bom">BOM Product</option>
          <option value="part">Part / Raw</option>
        </select>
        <select id="prod-status-flt" class="input-field w-36 text-xs font-semibold">
          <option value="active" selected>Active (${activeProducts.length})</option>
          <option value="inactive">Inactive (${inactiveProducts.length})</option>
          <option value="all">All (${products.length})</option>
        </select>
        <select id="prod-page-size" class="input-field w-24 text-xs" title="Rows per page">
          <option value="25">25 / pg</option>
          <option value="50" selected>50 / pg</option>
          <option value="100">100 / pg</option>
          <option value="99999">All</option>
        </select>
        <select id="prod-cat-flt" class="input-field w-40 text-xs">
          <option value="">All Layer-1 Categories</option>
          ${l1Cats.map(c => `<option value="${c.id}">${c.name}</option>`).join('')}
        </select>
        <div class="flex gap-1">
          <input id="prod-search" class="input-field w-44 sm:w-52 text-xs" placeholder="Search SKU, Barcode, Name..." />
          <button type="button" id="btn-scan-prod-search" class="btn-secondary px-2.5 text-xs text-blue-700 border-blue-200 bg-blue-50/70" title="Scan Barcode / QR"><i class="fa-solid fa-barcode"></i></button>
        </div>
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">Product / Part</th>
              <th class="p-3">SKU / Barcode</th>
              <th class="p-3">3-Layer Category</th>
              ${canCost() ? `<th class="p-3">Cost</th>` : ''}
              <th class="p-3">Base Price</th>
              <th class="p-3">Stock Control (ATP / OH)</th>
              <th class="p-3 text-right">Actions</th>
            </tr>
          </thead>
          <tbody id="prod-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="prod-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const renderProductRow = (p) => {
    const ctrl = matrix.byProduct[p.id] || { onHand: Object.values(p.stock || {}).reduce((a, b) => a + Number(b || 0), 0), reserved: 0, available: 0, incoming: 0, canMake: 0 };
    const isLow = ctrl.available <= Number(p.minStock || 5);
    const isInactive = p.active === false;
    const prodImgRaw = p.image || p.imageUrl || '';
    const typeLabel = p.type === 'bom'
      ? '• <span class="text-purple-600 font-semibold">BOM</span>'
      : p.type === 'part'
        ? '• <span class="text-amber-700 font-semibold">Part / Raw</span>'
        : '• <span class="text-blue-700 font-semibold">Product</span>';

    return `
      <tr class="clickable-row ${isInactive ? 'bg-slate-50/80 opacity-75' : ''}" data-inspect-p="${p.id}">
        <td class="p-3">
          <div class="flex items-center gap-2.5">
            ${prodImgRaw
              ? buildImgTag(prodImgRaw, 'prod-thumb shrink-0', 'loading="lazy"')
              : `<div class="prod-thumb shrink-0 flex items-center justify-center text-slate-300"><i class="fa-solid fa-box"></i></div>`}
            <div>
              <div class="font-bold text-slate-800 flex items-center gap-1.5">
                <span>${p.name}</span>
                ${isInactive ? `<span class="badge bg-slate-200 text-slate-700 text-[10px]">Inactive</span>` : ''}
              </div>
              <div class="text-[11px] text-slate-400">Unit: ${p.unit} ${typeLabel}</div>
            </div>
          </div>
        </td>
        <td class="p-3 font-mono"><div class="font-semibold">${p.sku}</div><div class="text-slate-400 text-[11px]">${p.barcode || '-'}</div></td>
        <td class="p-3 text-slate-600 max-w-[200px]">${p.category || '-'}</td>
        ${canCost() ? `<td class="p-3" data-sort="${p.cost || 0}">${Utils.formatMoney(p.cost)}</td>` : ''}
        <td class="p-3 font-bold text-blue-600" data-sort="${p.price || 0}">${Utils.formatMoney(p.price)}</td>
        <td class="p-3" data-sort="${ctrl.available}">
          <span class="badge ${isLow ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'}">${ctrl.available} ${p.unit} ATP</span>
          <div class="text-[10px] text-slate-500 mt-0.5">
            OH: <strong>${ctrl.onHand}</strong>${p.type === 'bom' ? ` • <span class="text-purple-700 font-bold">Make: ${ctrl.canMake}</span>` : ''}${ctrl.reserved > 0 ? ` • <span class="text-amber-700 font-semibold">Res: ${ctrl.reserved}</span>` : ''}${ctrl.incoming > 0 ? ` • <span class="text-indigo-700 font-semibold">In: +${ctrl.incoming}</span>` : ''}
          </div>
        </td>
        <td class="p-3 text-right whitespace-nowrap space-x-1">
          <button data-lbl="${p.id}" class="px-2 py-1 bg-slate-800 text-white rounded" title="Barcode Sticker"><i class="fa-solid fa-barcode"></i></button>
          ${canMod() ? `
            <button data-tog-act="${p.id}" class="text-xs font-semibold px-1 ${isInactive ? 'text-emerald-600' : 'text-amber-600'}" title="${isInactive ? 'Activate Product' : 'Set Inactive'}">${isInactive ? 'Activate' : 'Inactive'}</button>
            <button data-ed="${p.id}" class="text-blue-600 font-semibold px-1">${i18n.t('edit')}</button>
            <button data-dl="${p.id}" class="text-rose-600 px-1">${i18n.t('delete')}</button>
          ` : ''}
        </td>
      </tr>`;
  };

  const drawRows = () => {
    const q = document.getElementById('prod-search').value.trim().toLowerCase();
    const l1 = document.getElementById('prod-cat-flt').value;

    const sourcePool = statusMode === 'inactive'
      ? inactiveProducts
      : statusMode === 'all'
        ? products
        : activeProducts;

    const filtered = sourcePool.filter(p =>
      (!typeFilter || normalizeItemType(p.type) === typeFilter) &&
      (!l1 || p.catL1 === l1) &&
      (!q || `${p.sku} ${p.barcode || ''} ${p.name} ${p.category || ''} ${p.description || p.note || ''}`.toLowerCase().includes(q))
    );

    const tbody = document.getElementById('prod-tbody');
    const pager = document.getElementById('prod-pager');
    const res = Utils.paginateTable({
      rows: filtered,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderProductRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No products found in ${statusMode} list.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawRows(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-inspect-p]').forEach(tr => {
      tr.onclick = (e) => { if (!e.target.closest('button, a, input, select')) openProductInspector(tr.dataset.inspectP); };
    });
    tbody.querySelectorAll('[data-lbl]').forEach(b => b.onclick = () => openLabelModal(products.find(x => x.id === b.dataset.lbl), companyName, settings.barcodeConfig));
    tbody.querySelectorAll('[data-tog-act]').forEach(b => b.onclick = async () => {
      const p = products.find(x => x.id === b.dataset.togAct);
      if (!p) return;
      const nextActive = p.active === false;
      await DB.save('products', { ...p, active: nextActive });
      await Audit.log(nextActive ? 'PRODUCT_ACTIVATED' : 'PRODUCT_DEACTIVATED', 'inventory', `${p.sku} - ${p.name}`);
      Utils.toast(`${p.name} marked as ${nextActive ? 'Active' : 'Inactive'}`);
      renderProducts(container);
    });
    tbody.querySelectorAll('[data-ed]').forEach(b => b.onclick = () => openProductModal(products.find(x => x.id === b.dataset.ed), warehouses, tiers, categories, container));
    tbody.querySelectorAll('[data-dl]').forEach(b => b.onclick = async () => {
      const p = products.find(x => x.id === b.dataset.dl);
      if (p && confirm(`Delete product "${p.name}"?`)) {
        await DB.remove('products', p.id);
        await Audit.log('PRODUCT_DELETED', 'inventory', `Deleted ${p.sku} - ${p.name}`);
        renderProducts(container);
      }
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('prod-type-flt').onchange = (e) => {
    typeFilter = e.target.value;
    curPage = 1;
    drawRows();
  };
  document.getElementById('prod-status-flt').onchange = (e) => {
    statusMode = e.target.value;
    curPage = 1;
    drawRows();
  };
  const toggleInactBtn = document.getElementById('btn-toggle-inactive');
  if (toggleInactBtn) {
    toggleInactBtn.onclick = () => {
      statusMode = statusMode === 'inactive' ? 'active' : 'inactive';
      document.getElementById('prod-status-flt').value = statusMode;
      toggleInactBtn.innerHTML = statusMode === 'inactive'
        ? `<i class="fa-solid fa-eye text-blue-600"></i> Back to Active (${activeProducts.length})`
        : `<i class="fa-solid fa-box-archive text-amber-600"></i> Load Inactive (${inactiveProducts.length})`;
      curPage = 1;
      drawRows();
    };
  }
  document.getElementById('prod-search').oninput = Utils.debounce(() => { curPage = 1; drawRows(); }, 220);
  document.getElementById('prod-cat-flt').onchange = () => { curPage = 1; drawRows(); };
  document.getElementById('prod-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawRows(); };
  document.getElementById('btn-scan-prod-search').onclick = () => launchScanInto((code) => {
    const inp = document.getElementById('prod-search');
    inp.value = String(code || '').trim();
    curPage = 1;
    drawRows();
  });
  document.getElementById('btn-add-prod').onclick = () => openProductModal(null, warehouses, tiers, categories, container);

  const buildProductExcelHeaders = () => {
    const cols = ['SKU', 'Barcode', 'Name', 'CategoryPath', 'Type', 'Status', 'Unit', 'MinStock'];
    if (canCost()) cols.push('Cost');
    cols.push('Price', 'Description', 'ImageURL');
    tiers.forEach(t => cols.push(`Tier_${t.name}`));
    warehouses.forEach(w => cols.push(`WH_${w.code || w.id}`));
    return cols;
  };

  document.getElementById('btn-exp-prod').onclick = () => {
    const filename = `Products_Catalog_${Utils.today()}.xlsx`;
    const exportSource = statusMode === 'inactive'
      ? inactiveProducts
      : statusMode === 'all'
        ? products
        : activeProducts;

    if (!exportSource.length) {
      const headers = buildProductExcelHeaders();
      if (window.XLSX && window.XLSX.utils) {
        const ws = window.XLSX.utils.aoa_to_sheet([headers]);
        ws['!cols'] = headers.map(h => ({ wch: Math.max(15, h.length + 4) }));
        const wb = window.XLSX.utils.book_new();
        window.XLSX.utils.book_append_sheet(wb, ws, 'Products');
        window.XLSX.writeFile(wb, filename);
        return Utils.toast(`ဒေတာမရှိသေး၍ Products Column Template (${filename}) ထုတ်ပေးလိုက်ပါပြီ။`, 'info');
      }
      return ExcelTool.exportTemplate('products', filename);
    }

    const rows = exportSource.map(p => {
      const ctrl = matrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0 };
      const rawImg = p.image || p.imageUrl || '';
      const row = {
        SKU: p.sku,
        Barcode: p.barcode || '',
        Name: p.name,
        CategoryPath: p.category || '',
        Type: p.type || 'standard',
        Status: p.active === false ? 'Inactive' : 'Active',
        Unit: p.unit || 'pcs',
        MinStock: p.minStock ?? 5,
        ...(canCost() ? { Cost: p.cost || 0 } : {}),
        Price: p.price || 0,
        Description: p.description || p.note || '',
        ImageURL: rawImg.startsWith('data:') ? '' : rawImg,
        OnHand: ctrl.onHand,
        Reserved_SO: ctrl.reserved,
        Available_ATP: ctrl.available,
        Incoming_PO: ctrl.incoming
      };
      tiers.forEach(t => { row[`Tier_${t.name}`] = p.tierPrices?.[t.id] || ''; });
      warehouses.forEach(w => { row[`WH_${w.code || w.id}`] = Number(p.stock?.[w.id] || 0); });
      return row;
    });
    ExcelTool.exportJSON(rows, filename, 'Products');
  };

  document.getElementById('inp-imp-prod').onchange = (e) => {
    ExcelTool.importFile(e.target.files[0], async (rows) => {
      for (const r of rows) {
        const prodName = String(r.Name || r.ProductName || '').trim();
        if (!prodName) continue;
        const tierPrices = {};
        tiers.forEach(t => { if (Number(r[`Tier_${t.name}`]) > 0) tierPrices[t.id] = Number(r[`Tier_${t.name}`]); });
        const stock = {};
        warehouses.forEach(w => { stock[w.id] = Number(r[`WH_${w.code || w.id}`] ?? r[w.name] ?? 0); });
        const fallbackStock = Number(r.TotalStock ?? r.Stock ?? r.Qty ?? 0);
        if (fallbackStock > 0 && warehouses[0] && !Object.values(stock).some(v => v > 0)) {
          const targetWh = warehouses.find(w => w.name === r.Warehouse || w.code === r.Warehouse) || warehouses[0];
          stock[targetWh.id] = fallbackStock;
        }
        const normImg = normalizeImageUrl(r.ImageURL || r.ImageUrl || r.Image || '');
        const desc = String(r.Description || r.Note || '').trim();
        const isActive = String(r.Status || '').trim().toLowerCase() !== 'inactive';
        const saved = await DB.save('products', {
          sku: String(r.SKU || `SKU-${Math.floor(1000 + Math.random() * 9000)}`).trim(),
          barcode: String(r.Barcode || BarcodeTool.generateCode()).trim(),
          name: prodName,
          category: String(r.CategoryPath || r.Category || '').trim(),
          catL1: '', catL2: '', catL3: '',
          type: normalizeItemType(r.Type),
          active: isActive,
          unit: r.Unit || 'pcs',
          minStock: Number(r.MinStock ?? r.ReorderLevel ?? 5) || 5,
          cost: Number(r.Cost) || 0,
          price: Number(r.Price) || 0,
          image: normImg,
          imageUrl: normImg,
          description: desc,
          note: desc,
          tierPrices, stock, bom: [], laborCost: 0
        });
        for (const w of warehouses) {
          if (stock[w.id] > 0) await FIFO.addLayer({ productId: saved.id, warehouseId: w.id, qty: stock[w.id], unitCost: saved.cost, refNo: 'IMPORT', source: 'IMPORT' });
        }
      }
      renderProducts(container);
    }, { preset: 'products', targetFields: buildProductExcelHeaders() });
  };

  drawRows();
}

function openProductModal(existing, warehouses, tiers, categories, container) {
  const isEdit = !!existing;
  const p = existing || {
    sku: '', barcode: '', name: '', catL1: '', catL2: '', catL3: '', category: '',
    type: 'standard', active: true, unit: 'pcs', minStock: 5, cost: 0, price: 0, image: '', imageUrl: '', description: '', note: '',
    tierPrices: {}, stock: {}, bom: [], laborCost: 0
  };
  const curType = normalizeItemType(p.type);
  let imageData = normalizeImageUrl(p.image || p.imageUrl || '');
  const initDesc = p.description || p.note || '';

  Utils.openModal(isEdit ? `Edit Item: ${p.name}` : 'Add Product / Part (3-Layer Category)', `
    <form id="f-prod" class="space-y-3" novalidate>
      <div class="flex flex-wrap items-center gap-4 p-3 bg-slate-50 rounded-xl border">
        <div id="p-img-prev" class="w-20 h-20 rounded-lg bg-white border flex items-center justify-center overflow-hidden shrink-0">
          ${imageData ? buildImgTag(imageData, 'w-full h-full object-cover') : `<i class="fa-solid fa-camera text-slate-300 text-2xl"></i>`}
        </div>
        <div class="flex-1 min-w-[200px] space-y-2">
          <label class="text-xs font-semibold block">Product Image (Upload or Image / Google Drive URL)</label>
          <div class="flex flex-wrap gap-2">
            <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-upload"></i> Upload Photo<input type="file" id="p-img-file" accept="image/*" class="hidden" /></label>
            <button type="button" id="p-img-clear" class="btn-secondary text-xs text-rose-600">Remove</button>
          </div>
          <input id="p-img-url" class="input-field text-xs" value="${imageData.startsWith('data:') ? '' : imageData.replace(/"/g, '&quot;')}" placeholder="Paste Image URL or Google Drive Share Link (Anyone with link)" />
        </div>
      </div>

      <div class="grid grid-cols-2 md:grid-cols-4 gap-3">
        <div><label class="text-xs font-semibold">SKU *</label><input id="p-sku" class="input-field" value="${p.sku}"></div>
        <div>
          <label class="text-xs font-semibold">Barcode</label>
          <div class="flex gap-1">
            <input id="p-bc" class="input-field flex-1" value="${p.barcode || ''}">
            <button type="button" id="btn-scan-bc" class="btn-secondary px-2 shrink-0 text-blue-700 border-blue-200 bg-blue-50/70" title="Scan Barcode"><i class="fa-solid fa-barcode"></i></button>
            <button type="button" id="btn-gen-bc" class="btn-secondary px-2 shrink-0" title="Auto Generate"><i class="fa-solid fa-wand-magic-sparkles"></i></button>
          </div>
        </div>
        <div><label class="text-xs font-semibold">Item Type</label>
          <select id="p-type" class="input-field font-semibold">
            <option value="standard" ${curType === 'standard' ? 'selected' : ''}>Product / Standard</option>
            <option value="bom" ${curType === 'bom' ? 'selected' : ''}>BOM Finished</option>
            <option value="part" ${curType === 'part' ? 'selected' : ''}>Part / Raw</option>
          </select>
        </div>
        <div><label class="text-xs font-semibold">Status</label>
          <select id="p-active" class="input-field font-semibold ${p.active === false ? 'text-rose-600' : 'text-emerald-700'}">
            <option value="true" ${p.active !== false ? 'selected' : ''}>Active</option>
            <option value="false" ${p.active === false ? 'selected' : ''}>Inactive (Hidden)</option>
          </select>
        </div>
      </div>

      <div><label class="text-xs font-semibold">Product / Part Name *</label><input id="p-name" class="input-field" value="${(p.name || '').replace(/"/g, '&quot;')}"></div>

      <div class="p-3 bg-blue-50/60 rounded-xl border border-blue-200">
        <div class="text-xs font-bold text-blue-900 mb-2"><i class="fa-solid fa-sitemap mr-1"></i> 3-Layer Category</div>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-2">
          <div><label class="text-[11px] font-semibold">Layer 1 (Main)</label><select id="p-c1" class="input-field text-xs"></select></div>
          <div><label class="text-[11px] font-semibold">Layer 2 (Sub)</label><select id="p-c2" class="input-field text-xs"></select></div>
          <div><label class="text-[11px] font-semibold">Layer 3 (Child)</label><select id="p-c3" class="input-field text-xs"></select></div>
        </div>
      </div>

      <div class="grid grid-cols-2 md:grid-cols-4 gap-3">
        <div><label class="text-xs font-semibold">Unit</label><input id="p-unit" class="input-field" value="${p.unit || 'pcs'}"></div>
        <div><label class="text-xs font-semibold">Min Stock Alert</label><input id="p-min" type="number" min="0" class="input-field" value="${p.minStock ?? 5}"></div>
        <div class="${canCost() ? '' : 'hidden'}"><label class="text-xs font-semibold">Unit Cost (FIFO Base)</label><input id="p-cost" type="number" min="0" step="any" class="input-field" value="${p.cost || 0}"></div>
        <div><label class="text-xs font-semibold">Base Selling Price</label><input id="p-price" type="number" min="0" step="any" class="input-field" value="${p.price || 0}"></div>
      </div>

      <div class="p-3 bg-indigo-50/70 rounded-xl border border-indigo-200">
        <div class="text-xs font-bold text-indigo-800 mb-2">Custom Tier Price List (Optional)</div>
        <div class="grid grid-cols-2 md:grid-cols-4 gap-2">
          ${tiers.map(t => `<div><label class="text-[11px] font-semibold text-slate-600">${t.name} (-${t.discountPct}%)</label><input type="number" min="0" step="any" data-tp="${t.id}" class="input-field text-xs py-1" value="${p.tierPrices?.[t.id] || ''}" placeholder="Auto"></div>`).join('')}
        </div>
      </div>

      ${!isEdit ? `
        <div class="p-3 bg-slate-50 rounded-xl border">
          <div class="text-xs font-bold text-slate-700 mb-2">Initial Opening Stock (Creates Opening FIFO Layers)</div>
          <div class="grid grid-cols-2 md:grid-cols-3 gap-2">
            ${warehouses.map(w => `<div><label class="text-[11px] font-semibold text-slate-500">${w.name}</label><input type="number" min="0" data-open-wh="${w.id}" class="input-field text-xs py-1" value="0"></div>`).join('')}
          </div>
        </div>` : ''}

      <div><label class="text-xs font-semibold">Description / Specifications (Matches Excel Description)</label><textarea id="p-note" rows="2" class="input-field" placeholder="Product description, specifications, remarks...">${initDesc}</textarea></div>

      <div class="flex justify-end gap-2 pt-2 border-t">
        <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
        <button type="submit" class="btn-primary">Save Item</button>
      </div>
    </form>
  `);

  const c1El = document.getElementById('p-c1');
  const c2El = document.getElementById('p-c2');
  const c3El = document.getElementById('p-c3');
  c1El.innerHTML = `<option value="">-- Select L1 --</option>` + categories.filter(c => c.level === 1).map(c => `<option value="${c.id}" ${c.id === p.catL1 ? 'selected' : ''}>${c.name}</option>`).join('');
  const syncL2 = (keepL2 = '') => {
    const l2s = categories.filter(c => c.level === 2 && c.parentId === c1El.value);
    c2El.innerHTML = `<option value="">-- Select L2 --</option>` + l2s.map(c => `<option value="${c.id}" ${c.id === keepL2 ? 'selected' : ''}>${c.name}</option>`).join('');
    syncL3(keepL2 ? p.catL3 : '');
  };
  const syncL3 = (keepL3 = '') => {
    const l3s = categories.filter(c => c.level === 3 && c.parentId === c2El.value);
    c3El.innerHTML = `<option value="">-- Select L3 --</option>` + l3s.map(c => `<option value="${c.id}" ${c.id === keepL3 ? 'selected' : ''}>${c.name}</option>`).join('');
  };
  c1El.onchange = () => syncL2('');
  c2El.onchange = () => syncL3('');
  syncL2(p.catL2);

  const renderUrlPreview = (rawVal) => {
    const prevEl = document.getElementById('p-img-prev');
    const urlInput = document.getElementById('p-img-url');
    const clean = normalizeImageUrl(rawVal);
    if (!clean) {
      imageData = '';
      prevEl.innerHTML = `<i class="fa-solid fa-camera text-slate-300 text-2xl"></i>`;
      return;
    }
    imageData = clean;
    if (!clean.startsWith('data:') && urlInput.value.trim() !== clean) {
      urlInput.value = clean;
    }
    const driveId = extractDriveFileId(rawVal);
    prevEl.innerHTML = `<img id="p-live-img" src="${clean.replace(/"/g, '&quot;')}" class="w-full h-full object-cover" />`;
    const liveImg = document.getElementById('p-live-img');
    if (liveImg) {
      liveImg.onerror = () => {
        if (driveId && !liveImg.dataset.fb) {
          liveImg.dataset.fb = '1';
          liveImg.src = `https://lh3.googleusercontent.com/d/${driveId}`;
          imageData = liveImg.src;
          return;
        }
        prevEl.innerHTML = `<div class="text-[9px] text-rose-600 text-center font-semibold px-1 leading-tight"><i class="fa-solid fa-lock block text-xs mb-0.5"></i>Set Drive Share: Anyone</div>`;
      };
    }
  };

  document.getElementById('p-img-file').onchange = async (e) => {
    if (!e.target.files?.[0]) return;
    imageData = await Utils.compressImage(e.target.files[0], 320, 0.78);
    document.getElementById('p-img-url').value = '';
    document.getElementById('p-img-prev').innerHTML = `<img src="${imageData}" class="w-full h-full object-cover" />`;
  };
  document.getElementById('p-img-url').oninput = Utils.debounce((e) => renderUrlPreview(e.target.value), 250);
  document.getElementById('p-img-url').onchange = (e) => renderUrlPreview(e.target.value);
  document.getElementById('p-img-clear').onclick = () => { imageData = ''; document.getElementById('p-img-url').value = ''; document.getElementById('p-img-prev').innerHTML = `<i class="fa-solid fa-camera text-slate-300 text-2xl"></i>`; };
  document.getElementById('btn-gen-bc').onclick = () => { document.getElementById('p-bc').value = BarcodeTool.generateCode(); };
  document.getElementById('btn-scan-bc').onclick = () => launchScanInto((code) => {
    const clean = String(code || '').trim();
    if (!clean) return;
    document.getElementById('p-bc').value = clean;
    if (!document.getElementById('p-sku').value.trim()) {
      document.getElementById('p-sku').value = clean;
    }
    Utils.toast(`Scanned barcode: ${clean}`);
  });

  document.getElementById('f-prod').onsubmit = async (e) => {
    e.preventDefault();
    try {
      const sku = document.getElementById('p-sku').value.trim();
      const name = document.getElementById('p-name').value.trim();
      if (!sku || !name) return Utils.toast('SKU and Product Name are required', 'error');

      const tierPrices = {};
      document.querySelectorAll('[data-tp]').forEach(el => { if (Number(el.value) > 0) tierPrices[el.dataset.tp] = Number(el.value); });
      const stock = isEdit ? { ...(p.stock || {}) } : {};
      if (!isEdit) document.querySelectorAll('[data-open-wh]').forEach(el => { stock[el.dataset.openWh] = Number(el.value) || 0; });

      const pathNames = [c1El.value, c2El.value, c3El.value].map(id => categories.find(x => x.id === id)?.name).filter(Boolean);
      const unitCost = canCost() ? (Number(document.getElementById('p-cost').value) || 0) : Number(p.cost || 0);
      const finalImage = normalizeImageUrl(imageData || document.getElementById('p-img-url').value);
      const descVal = document.getElementById('p-note').value.trim();
      const isActive = document.getElementById('p-active').value !== 'false';
      const itemType = normalizeItemType(document.getElementById('p-type').value);

      const saved = await DB.save('products', {
        ...p, sku, name,
        barcode: document.getElementById('p-bc').value.trim() || BarcodeTool.generateCode(),
        catL1: c1El.value, catL2: c2El.value, catL3: c3El.value,
        category: pathNames.join(' > ') || (isEdit ? p.category : '') || '',
        type: itemType,
        active: isActive,
        unit: document.getElementById('p-unit').value.trim() || 'pcs',
        minStock: Number(document.getElementById('p-min').value) || 0,
        cost: unitCost, price: Number(document.getElementById('p-price').value) || 0,
        image: finalImage,
        imageUrl: finalImage,
        description: descVal,
        note: descVal,
        tierPrices, stock
      });

      if (!isEdit) {
        for (const w of warehouses) {
          if (stock[w.id] > 0) await FIFO.addLayer({ productId: saved.id, warehouseId: w.id, qty: stock[w.id], unitCost, refNo: 'OPENING', source: 'OPENING' });
        }
      }
      await Audit.log(isEdit ? 'PRODUCT_UPDATED' : 'PRODUCT_CREATED', 'inventory', `${saved.sku} - ${saved.name}`);
      Utils.closeModal(); Utils.toast('Product saved!'); renderProducts(container);
    } catch (err) {
      Utils.toast(`Save failed: ${err.message}`, 'error');
    }
  };
}

function openLabelModal(product, companyName, savedCfg = {}) {
  if (!product) return;
  const cfg = BarcodeTool.defaultConfig(savedCfg);
  Utils.openModal(`Print Barcode Stickers: ${product.name}`, `
    <div class="space-y-3">
      <div class="text-center p-4 bg-slate-50 rounded-xl border">
        <div id="preview-bc-box" class="flex justify-center"></div>
      </div>

      <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5 text-xs">
        <div>
          <label class="font-semibold">Code Format</label>
          <select id="lbl-fmt" class="input-field">
            <option value="QR" ${cfg.barcodeFormat === 'QR' ? 'selected' : ''}>QR Code (Phone Scan)</option>
            <option value="CODE128" ${cfg.barcodeFormat !== 'QR' ? 'selected' : ''}>1D Barcode (CODE128)</option>
          </select>
        </div>
        <div><label class="font-semibold">Sticker Qty</label><input id="lbl-qty" type="number" min="1" max="300" value="6" class="input-field" /></div>
        <div><label class="font-semibold">Paper W (mm)</label><input id="lbl-pw" type="number" step="0.5" value="${cfg.paperWidthMm}" class="input-field" /></div>
        <div><label class="font-semibold">Paper H (mm)</label><input id="lbl-ph" type="number" step="0.5" value="${cfg.paperHeightMm}" class="input-field" /></div>
        <div><label class="font-semibold">Columns</label><input id="lbl-cols" type="number" min="1" max="8" value="${cfg.columns}" class="input-field" /></div>
        <div><label class="font-semibold">Sticker W (mm)</label><input id="lbl-w" type="number" step="0.5" value="${cfg.labelWidthMm}" class="input-field" /></div>
        <div><label class="font-semibold">Sticker H (mm)</label><input id="lbl-h" type="number" step="0.5" value="${cfg.labelHeightMm}" class="input-field" /></div>
        <div><label class="font-semibold">Gap X / Y (mm)</label><div class="flex gap-1"><input id="lbl-gx" type="number" step="0.5" value="${cfg.gapXMm}" class="input-field" /><input id="lbl-gy" type="number" step="0.5" value="${cfg.gapYMm}" class="input-field" /></div></div>
      </div>

      <div class="flex flex-wrap gap-4 text-xs font-semibold pt-1">
        <label class="flex items-center gap-1.5"><input id="lbl-co" type="checkbox" ${cfg.showCompany ? 'checked' : ''} /> Company</label>
        <label class="flex items-center gap-1.5"><input id="lbl-sku" type="checkbox" ${cfg.showSku ? 'checked' : ''} /> SKU / Code</label>
        <label class="flex items-center gap-1.5"><input id="lbl-price" type="checkbox" ${cfg.showPrice ? 'checked' : ''} /> Price</label>
      </div>

      <div class="flex justify-end gap-2 pt-2 border-t">
        <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
        <button id="btn-do-lbl" class="btn-primary"><i class="fa-solid fa-print"></i> Print Stickers</button>
      </div>
    </div>`, 'md');

  const getModalCfg = () => ({
    ...cfg,
    barcodeFormat: document.getElementById('lbl-fmt').value,
    paperWidthMm: Number(document.getElementById('lbl-pw').value) || cfg.paperWidthMm,
    paperHeightMm: Number(document.getElementById('lbl-ph').value) || cfg.paperHeightMm,
    labelWidthMm: Number(document.getElementById('lbl-w').value) || cfg.labelWidthMm,
    labelHeightMm: Number(document.getElementById('lbl-h').value) || cfg.labelHeightMm,
    columns: Number(document.getElementById('lbl-cols').value) || cfg.columns,
    gapXMm: Number(document.getElementById('lbl-gx').value) || 0,
    gapYMm: Number(document.getElementById('lbl-gy').value) || 0,
    showCompany: document.getElementById('lbl-co').checked,
    showSku: document.getElementById('lbl-sku').checked,
    showPrice: document.getElementById('lbl-price').checked
  });

  const refreshPreview = () => {
    const host = document.getElementById('preview-bc-box');
    if (typeof BarcodeTool.renderPreview === 'function') {
      BarcodeTool.renderPreview(host, product, companyName, getModalCfg());
    }
  };

  refreshPreview();
  ['lbl-fmt', 'lbl-co', 'lbl-sku', 'lbl-price'].forEach(id => {
    document.getElementById(id)?.addEventListener('change', refreshPreview);
  });

  document.getElementById('btn-do-lbl').onclick = () => {
    BarcodeTool.printLabels(product, document.getElementById('lbl-qty').value, companyName, getModalCfg());
  };
}

/* =========================================================
2. FULL INVENTORY CONTROL (PRODUCTS + BOM ONLY; NEVER SHOWS PART/RAW)
   ========================================================= */
export async function renderStockList(container) {
  const [products, warehouses, tiers, sales, purchases, valRep, settingsList] = await Promise.all([
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('customerTiers'),
    DB.getAll('sales'), DB.getAll('purchases'), FIFO.getValuationReport(), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const matrix = StockControl.buildInventoryMatrix(products, sales, purchases, warehouses);

  // Inventory Stock Control shows Products (Standard + BOM) only; Part / Raw items are strictly excluded
  const productCatalog = products.filter(p => p.type !== 'part');
  const activeProducts = productCatalog.filter(p => p.active !== false);
  const inactiveProducts = productCatalog.filter(p => p.active === false);

  const totalRetailVal = valRep.byProduct
    .filter(x => productCatalog.some(p => p.id === x.productId))
    .reduce((s, p) => s + Number(p.retailValue || 0), 0);
  const totalReserved = activeProducts.reduce((a, p) => a + Number(matrix.byProduct[p.id]?.reserved || 0), 0);
  const totalIncoming = activeProducts.reduce((a, p) => a + Number(matrix.byProduct[p.id]?.incoming || 0), 0);
  const lowCount = activeProducts.filter(p => (matrix.byProduct[p.id]?.available ?? 0) <= Number(p.minStock || 5)).length;

  let includeInactive = false;
  let curPage = 1;
  let pageSize = 50;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-5 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Active Products / BOMs</p><p class="text-xl font-bold text-slate-800">${activeProducts.length} <span class="text-xs text-slate-400">(${valRep.activeLayers.length})</span></p></div>
      ${canCost()
        ? `<div class="kpi-card"><p class="text-xs text-slate-500">Total FIFO Value</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(valRep.grandFifoValue)}</p></div>`
        : `<div class="kpi-card"><p class="text-xs text-slate-500">Total Retail Value</p><p class="text-xl font-bold text-emerald-600">${Utils.formatMoney(totalRetailVal)}</p></div>`}
      <div class="kpi-card"><p class="text-xs text-slate-500">Reserved (Open SO)</p><p class="text-xl font-bold text-amber-600">${totalReserved}</p><p class="text-[10px] text-slate-400">Allocated to orders</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Incoming (Open PO)</p><p class="text-xl font-bold text-indigo-600">+${totalIncoming}</p><p class="text-[10px] text-slate-400">Pending GRN</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Low ATP Alerts</p><p class="text-xl font-bold text-rose-600">${lowCount}</p><p class="text-[10px] text-slate-400">Available ≤ Min Stock</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2 items-center">
        <button id="btn-pr-fifo" class="btn-primary text-xs bg-slate-800"><i class="fa-solid fa-print"></i> Print Stock &amp; FIFO</button>
        <button id="btn-exp-stk" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Stock Control</button>
        <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import Stock<input type="file" id="inp-imp-stk" accept=".xlsx,.csv" class="hidden" /></label>
        <label class="flex items-center gap-1.5 text-xs font-semibold px-2"><input id="chk-low-only" type="checkbox" /> Low ATP Only</label>
        ${inactiveProducts.length > 0 ? `<label class="flex items-center gap-1.5 text-xs font-semibold px-2 text-slate-600"><input id="chk-inc-inact" type="checkbox" /> Load Inactive (${inactiveProducts.length})</label>` : ''}
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <select id="stk-page-size" class="input-field w-24 text-xs" title="Rows per page">
          <option value="25">25 / pg</option>
          <option value="50" selected>50 / pg</option>
          <option value="100">100 / pg</option>
          <option value="99999">All</option>
        </select>
        <div class="flex gap-1">
          <input id="stk-search" class="input-field w-44 sm:w-52 text-xs" placeholder="Search SKU, Barcode, Product..." />
          <button type="button" id="btn-scan-stk-search" class="btn-secondary px-2.5 text-xs text-blue-700 border-blue-200 bg-blue-50/70" title="Scan Barcode / QR"><i class="fa-solid fa-barcode"></i></button>
        </div>
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">Product (Click for 360° Control)</th>
              ${canCost() ? `<th class="p-3 text-right">FIFO Cost</th>` : ''}
              <th class="p-3 text-right">Price</th>
              ${warehouses.map(w => `<th class="p-3 text-center">${w.code || w.name}</th>`).join('')}
              <th class="p-3 text-right">On-Hand</th>
              <th class="p-3 text-right text-amber-700">Reserved</th>
              <th class="p-3 text-right text-emerald-700">Available</th>
              <th class="p-3 text-right text-indigo-700">Incoming</th>
              ${canCost() ? `<th class="p-3 text-right">FIFO Value</th>` : ''}
            </tr>
          </thead>
          <tbody id="stk-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="stk-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const renderStockRow = (p) => {
    const ctrl = matrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0, canMake: 0, byWarehouse: {} };
    const vp = valRep.byProduct.find(x => x.productId === p.id) || { fifoAvgCost: p.cost, fifoValue: ctrl.onHand * p.cost, layerCount: 0 };
    const isLow = ctrl.available <= Number(p.minStock || 5);
    const isInactive = p.active === false;
    const isBom = p.type === 'bom';
    const prodImgRaw = p.image || p.imageUrl || '';

    return `
      <tr class="clickable-row ${isInactive ? 'bg-slate-50/80 opacity-75' : ''}" data-insp-s="${p.id}">
        <td class="p-3">
          <div class="flex items-center gap-2">
            ${prodImgRaw ? buildImgTag(prodImgRaw, 'prod-thumb', 'loading="lazy"') : `<div class="prod-thumb flex items-center justify-center text-slate-300"><i class="fa-solid fa-box"></i></div>`}
            <div>
              <strong>${p.name}</strong>
              ${isBom ? `<span class="badge bg-purple-100 text-purple-700 text-[9px] ml-1">BOM • Make: ${ctrl.canMake}</span>` : ''}
              ${isInactive ? `<span class="badge bg-slate-200 text-slate-700 text-[9px] ml-1">Inactive</span>` : ''}
              <div class="font-mono text-[10px] text-slate-400">${p.sku} • ${vp.layerCount} FIFO batch(es)</div>
            </div>
          </div>
        </td>
        ${canCost() ? `<td class="p-3 text-right" data-sort="${vp.fifoAvgCost}">${Utils.formatMoney(vp.fifoAvgCost)}</td>` : ''}
        <td class="p-3 text-right font-semibold text-blue-600" data-sort="${p.price}">${Utils.formatMoney(p.price)}</td>
        ${warehouses.map(w => {
          const ws = ctrl.byWarehouse[w.id] || { onHand: Number(p.stock?.[w.id] || 0), reserved: 0, available: Number(p.stock?.[w.id] || 0), incoming: 0, canMake: 0 };
          return `<td class="p-3 text-center" data-sort="${ws.available}" title="ATP: ${ws.available} | OH: ${ws.onHand} | Res: ${ws.reserved}${isBom ? ` | Make: ${ws.canMake}` : ` | In: +${ws.incoming}`}">
            <div class="font-semibold ${ws.available <= 0 ? 'text-rose-500' : 'text-slate-800'}">${ws.available}</div>
            <div class="text-[9px] text-slate-400">${isBom ? `OH:${ws.onHand} • Make:${ws.canMake}` : `OH:${ws.onHand}${ws.reserved > 0 ? ` -${ws.reserved}` : ''}`}</div>
          </td>`;
        }).join('')}
        <td class="p-3 text-right font-bold text-slate-800" data-sort="${ctrl.onHand}">${ctrl.onHand}</td>
        <td class="p-3 text-right font-bold ${ctrl.reserved > 0 ? 'text-amber-600' : 'text-slate-300'}" data-sort="${ctrl.reserved}">${ctrl.reserved}</td>
        <td class="p-3 text-right font-extrabold ${isLow ? 'text-rose-600' : 'text-emerald-700'}" data-sort="${ctrl.available}">${ctrl.available} ${p.unit}</td>
        <td class="p-3 text-right font-bold ${ctrl.incoming > 0 ? 'text-indigo-600' : 'text-slate-300'}" data-sort="${ctrl.incoming}">${ctrl.incoming > 0 ? '+' + ctrl.incoming : '0'}</td>
        ${canCost() ? `<td class="p-3 text-right font-bold" data-sort="${vp.fifoValue}">${Utils.formatMoney(vp.fifoValue)}</td>` : ''}
      </tr>`;
  };

  const drawStock = () => {
    const q = document.getElementById('stk-search').value.trim().toLowerCase();
    const lowOnly = document.getElementById('chk-low-only').checked;
    const pool = includeInactive ? productCatalog : activeProducts;
    const list = pool.filter(p => {
      const ctrl = matrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0 };
      if (lowOnly && ctrl.available > Number(p.minStock || 5)) return false;
      return !q || `${p.sku} ${p.barcode || ''} ${p.name} ${p.category || ''}`.toLowerCase().includes(q);
    });

    const tbody = document.getElementById('stk-tbody');
    const pager = document.getElementById('stk-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderStockRow,
      emptyHtml: `<tr><td colspan="${7 + warehouses.length + (canCost() ? 2 : 0)}" class="p-8 text-center text-slate-400">No matching products found.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawStock(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-s]').forEach(tr => tr.onclick = () => openProductInspector(tr.dataset.inspS));
    Utils.enableTableSort?.(container);
  };

  document.getElementById('stk-search').oninput = Utils.debounce(() => { curPage = 1; drawStock(); }, 220);
  document.getElementById('chk-low-only').onchange = () => { curPage = 1; drawStock(); };
  document.getElementById('chk-inc-inact')?.addEventListener('change', (e) => {
    includeInactive = e.target.checked;
    curPage = 1;
    drawStock();
  });
  document.getElementById('stk-page-size').onchange = (e) => { pageSize = Number(e.target.value) || 50; curPage = 1; drawStock(); };
  document.getElementById('btn-scan-stk-search').onclick = () => launchScanInto((code) => {
    const inp = document.getElementById('stk-search');
    inp.value = String(code || '').trim();
    curPage = 1;
    drawStock();
  });
  document.getElementById('btn-pr-fifo').onclick = () => {
    const prodValRows = valRep.byProduct.filter(x => productCatalog.some(p => p.id === x.productId));
    const bodyHTML = `<table><thead><tr><th>SKU</th><th>Product</th><th style="text-align:right;">On-Hand</th><th style="text-align:right;">Reserved</th><th style="text-align:right;">Available</th><th style="text-align:right;">Incoming</th>${canCost() ? `<th style="text-align:right;">FIFO Cost</th><th style="text-align:right;">FIFO Value</th>` : `<th style="text-align:right;">Retail Value</th>`}</tr></thead><tbody>
      ${prodValRows.map(p => {
        const c = matrix.byProduct[p.productId] || { onHand: p.qty, reserved: 0, available: p.qty, incoming: 0 };
        return `<tr><td>${p.sku}</td><td>${p.name}</td><td style="text-align:right;">${c.onHand}</td><td style="text-align:right;">${c.reserved}</td><td style="text-align:right;font-weight:700;">${c.available}</td><td style="text-align:right;">+${c.incoming}</td>${canCost() ? `<td style="text-align:right;">${Utils.formatMoney(p.fifoAvgCost)}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney(p.fifoValue)}</td>` : `<td style="text-align:right;">${Utils.formatMoney(p.retailValue)}</td>`}</tr>`;
      }).join('')}
    </tbody></table>`;
    Utils.printDocument({
      title: 'INVENTORY CONTROL & FIFO VALUATION REPORT', docNo: `FIFO-${Utils.today()}`, date: Utils.today(),
      partyTitle: 'Inventory Summary', partyName: `${activeProducts.length} Active Products across ${warehouses.length} Locations (Reserved: ${totalReserved} | Incoming: +${totalIncoming})`,
      bodyHTML,
      totalsHTML: canCost() ? `<div style="font-size:15px;font-weight:800;">TOTAL FIFO VALUE: ${Utils.formatMoney(valRep.grandFifoValue)}</div>` : `<div>Total Retail Value: ${Utils.formatMoney(totalRetailVal)}</div>`,
      settings, forceA4: true
    });
  };
  document.getElementById('btn-exp-stk').onclick = () => {
    const pool = includeInactive ? productCatalog : activeProducts;
    const rows = pool.map(p => {
      const vp = valRep.byProduct.find(x => x.productId === p.id) || {};
      const c = matrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0, canMake: 0 };
      const row = {
        SKU: p.sku, Name: p.name, Type: p.type === 'bom' ? 'BOM' : 'Product', Category: p.category || '', Status: p.active === false ? 'Inactive' : 'Active',
        ...(canCost() ? { FIFO_AvgCost: Math.round(vp.fifoAvgCost || p.cost), FIFO_Value: Math.round(vp.fifoValue || 0) } : {}),
        BasePrice: p.price,
        OnHand: c.onHand, Reserved_SO: c.reserved, Available_ATP: c.available, ...(p.type === 'bom' ? { CanMake_FromParts: c.canMake } : {}), Incoming_PO: c.incoming
      };
      tiers.forEach(t => { row[`Tier_${t.name}`] = p.tierPrices?.[t.id] || Math.round(p.price * (1 - t.discountPct / 100)); });
      warehouses.forEach(w => { row[w.name] = Number(p.stock?.[w.id] || 0); });
      return row;
    });
    ExcelTool.exportJSON(rows, `Inventory_Control_FIFO_${Utils.today()}.xlsx`, 'StockControl');
  };
  document.getElementById('inp-imp-stk').onchange = (e) => {
    ExcelTool.importFile(e.target.files[0], async (rows) => {
      for (const r of rows) {
        const prod = products.find(p => p.sku === String(r.SKU || '').trim());
        if (!prod) continue;
        if (r.BasePrice !== undefined) prod.price = Number(r.BasePrice) || prod.price;
        for (const w of warehouses) {
          if (r[w.name] !== undefined) {
            const newQ = Number(r[w.name]) || 0, oldQ = Number(prod.stock?.[w.id] || 0);
            prod.stock = prod.stock || {}; prod.stock[w.id] = newQ;
            if (newQ > oldQ) await FIFO.addLayer({ productId: prod.id, warehouseId: w.id, qty: newQ - oldQ, unitCost: prod.cost, refNo: 'STK-IMP', source: 'IMPORT' });
            else if (newQ < oldQ) await FIFO.consume({ productId: prod.id, warehouseId: w.id, qty: oldQ - newQ, fallbackCost: prod.cost });
          }
        }
        await DB.save('products', prod);
      }
      renderStockList(container);
    });
  };
  drawStock();
}

/* =========================================================
3. MULTI-ITEM STOCK TRANSFERS (BLANK KEYWORD PICKER + BOTTOM SCAN/ADD)
   ========================================================= */
export async function renderTransfers(container) {
  const [products, transfers, warehouses, sales, settingsList] = await Promise.all([
    DB.getAll('products'), DB.getAll('transfers'), DB.getAll('warehouses'), DB.getAll('sales'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  let curPage = 1;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-tr" class="btn-primary"><i class="fa-solid fa-right-left"></i> New Multi-Item Transfer</button>
        <button id="btn-exp-tr" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-tr" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <input id="tr-search" class="input-field w-52 text-xs" placeholder="Search Ref, Product, WH..." />
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">Ref No (Click for Details)</th><th class="p-3">Date</th>
              <th class="p-3">Items Summary</th><th class="p-3">Route (From → To)</th>
              <th class="p-3 text-right">Total Qty</th><th class="p-3">Remarks</th><th class="p-3 text-right">Actions</th>
            </tr>
          </thead>
          <tbody id="tr-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="tr-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const applyStockDelta = async (prodId, fromId, toId, qty) => {
    const allProds = await DB.getAll('products');
    const p = allProds.find(x => x.id === prodId);
    if (!p) return;
    p.stock = p.stock || {};
    p.stock[fromId] = Number(p.stock[fromId] || 0) - Number(qty);
    p.stock[toId] = Number(p.stock[toId] || 0) + Number(qty);
    await DB.save('products', p);
  };

  const reverseTransfer = async (tr) => {
    const items = getTransferItems(tr);
    for (const it of items) {
      await applyStockDelta(it.productId, tr.toId, tr.fromId, Number(it.qty));
      await FIFO.reverseConsumption(it.fifoBreakdown || []);
    }
    await FIFO.removeByRef(tr.transferNo);
  };

  const openTrModal = (existing = null) => {
    if (!products.length || warehouses.length < 2) {
      return Utils.toast('Need at least 1 product and 2 warehouses for transfer', 'error');
    }
    const defFrom = warehouses[0].id;
    const defTo = warehouses[1].id;
    const t = existing || {
      date: Utils.today(), fromId: defFrom, toId: defTo, note: '',
      items: [{ productId: '', qty: 1 }]
    };
    const lines = JSON.parse(JSON.stringify(getTransferItems(t).map(i => ({ productId: i.productId || '', qty: Number(i.qty || 1) }))));
    let trPickers = [];

    Utils.openModal(existing ? `Edit Stock Transfer: ${t.transferNo}` : 'New Multi-Item Stock Transfer', `
      <form id="f-tr" class="space-y-3" novalidate>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div><label class="text-xs font-semibold">Transfer Date</label><input id="tr-date" type="date" class="input-field" value="${t.date}"></div>
          <div><label class="text-xs font-semibold">From Warehouse *</label><select id="tr-from" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === t.fromId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">To Warehouse *</label><select id="tr-to" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === t.toId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>

        <div id="tr-alert" class="hidden p-2.5 rounded-lg bg-rose-50 border border-rose-300 text-rose-700 text-xs font-semibold"></div>

        <div class="border rounded-xl overflow-hidden bg-white">
          <div class="overflow-x-auto max-h-60">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr><th class="p-2 min-w-[240px]">Product (Type keyword to shortlist)</th><th class="p-2 text-center">Source OH / ATP</th><th class="p-2 w-24 text-center">Transfer Qty</th><th class="p-2 w-10"></th></tr>
              </thead>
              <tbody id="tr-lines-body" class="divide-y"></tbody>
            </table>
          </div>
          <div class="px-2.5 py-1.5 bg-slate-50 border-t flex flex-wrap justify-between items-center gap-2">
            <div class="flex gap-2">
              <button type="button" id="tr-add-ln" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Item</button>
              <button type="button" id="tr-scan-btn" class="btn-secondary text-xs py-1 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan Product</button>
            </div>
            <span class="text-[10px] text-slate-400">Type SKU or Product Name to filter shortlist</span>
          </div>
        </div>

        <div><label class="text-xs font-semibold">Transfer Remarks / Driver Instructions (Paragraph)</label><textarea id="tr-note" rows="2" class="input-field">${t.note || ''}</textarea></div>

        <div class="flex justify-between items-center pt-2 border-t">
          <div id="tr-sum" class="text-xs font-bold text-blue-700"></div>
          <div class="flex gap-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary"><i class="fa-solid fa-check"></i> Confirm Transfer</button>
          </div>
        </div>
      </form>
    `, 'lg');

    const getSourceInfo = (prodId, fromId) => {
      if (!prodId) return { onHand: 0, reserved: 0, available: 0 };
      const p = products.find(x => x.id === prodId);
      const st = StockControl.getAvailableForSale(p, fromId, sales);
      let onHand = st.onHand;
      if (existing && existing.fromId === fromId) {
        onHand += getTransferItems(existing).filter(i => i.productId === prodId).reduce((a, b) => a + Number(b.qty || 0), 0);
      }
      return { onHand, reserved: st.reserved, available: Math.max(0, onHand - st.reserved) };
    };

    const updateValidation = () => {
      const fromId = document.getElementById('tr-from').value;
      const usage = {};
      const errs = [];
      let totalQty = 0;
      lines.forEach((l, idx) => {
        const avCell = document.getElementById(`tr-av-${idx}`);
        if (!l.productId) {
          if (avCell) { avCell.textContent = '-'; avCell.className = 'p-2 text-center font-bold text-slate-400'; }
          return;
        }
        const info = getSourceInfo(l.productId, fromId);
        usage[l.productId] = (usage[l.productId] || 0) + Number(l.qty || 0);
        totalQty += Number(l.qty || 0);
        if (avCell) {
          avCell.innerHTML = `<span>${info.onHand}</span>${info.reserved > 0 ? `<div class="text-[10px] text-amber-700">ATP: ${info.available} (Res: ${info.reserved})</div>` : ''}`;
          avCell.className = `p-2 text-center font-bold ${usage[l.productId] > info.onHand ? 'text-rose-600' : 'text-emerald-700'}`;
        }
        if (usage[l.productId] > info.onHand) {
          const p = products.find(x => x.id === l.productId);
          errs.push(`"${p?.name}" exceeds On-Hand stock (Need ${usage[l.productId]}, Have ${info.onHand})`);
        }
      });
      const alertEl = document.getElementById('tr-alert');
      if (errs.length) { alertEl.classList.remove('hidden'); alertEl.innerHTML = errs.map(e => `• ${e}`).join('<br/>'); }
      else alertEl.classList.add('hidden');
      const activeCount = lines.filter(l => l.productId).length;
      document.getElementById('tr-sum').textContent = `${activeCount} item(s) • Total Transfer Qty: ${totalQty}`;
      return errs;
    };

    const renderLines = () => {
      trPickers.forEach(pk => pk?.destroy?.());
      trPickers = [];
      const fromId = document.getElementById('tr-from').value;
      const tbody = document.getElementById('tr-lines-body');
      tbody.innerHTML = lines.map((l, idx) => `
        <tr>
          <td class="p-1.5"><div id="tr-pp-${idx}"></div></td>
          <td id="tr-av-${idx}" class="p-2 text-center font-bold">-</td>
          <td class="p-1.5"><input type="number" min="1" data-trq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto" value="${l.qty}"></td>
          <td class="p-1.5 text-center"><button type="button" data-trrm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
        </tr>`).join('');

      lines.forEach((l, idx) => {
        const pk = Utils.mountProductPicker(document.getElementById(`tr-pp-${idx}`), {
          products,
          selectedId: l.productId || '',
          placeholder: 'Type SKU, Name, Barcode...',
          metaFn: (p) => `${p.sku || '-'} • Source OH: ${Number(p.stock?.[fromId] || 0)}`,
          onSelect: (p) => {
            lines[idx].productId = p?.id || '';
            updateValidation();
          }
        });
        trPickers.push(pk);
      });

      tbody.querySelectorAll('[data-trq]').forEach(el => el.oninput = () => { lines[el.dataset.trq].qty = Math.max(0, Number(el.value) || 0); updateValidation(); });
      tbody.querySelectorAll('[data-trrm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.trrm, 1); renderLines(); });
      updateValidation();
    };

    renderLines();
    document.getElementById('tr-from').onchange = renderLines;
    document.getElementById('tr-add-ln').onclick = () => {
      lines.push({ productId: '', qty: 1 });
      renderLines();
      trPickers[trPickers.length - 1]?.focus?.();
    };
    document.getElementById('tr-scan-btn').onclick = () => launchScanInto((code) => {
      const hit = findProductByCode(products, code);
      if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');
      const existingLine = lines.find(l => l.productId === hit.id);
      if (existingLine) {
        existingLine.qty = Number(existingLine.qty || 0) + 1;
        Utils.toast(`+1 Qty: ${hit.name} (Total: ${existingLine.qty})`);
      } else {
        const blankIdx = lines.findIndex(l => !l.productId);
        if (blankIdx >= 0) lines[blankIdx] = { productId: hit.id, qty: 1 };
        else lines.push({ productId: hit.id, qty: 1 });
        Utils.toast(`Added: ${hit.name}`);
      }
      renderLines();
    });

    document.getElementById('f-tr').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const fromId = document.getElementById('tr-from').value;
        const toId = document.getElementById('tr-to').value;
        if (fromId === toId) return Utils.toast('Source and destination warehouses must be different', 'error');
        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Add at least one item with qty > 0', 'error');
        const errs = updateValidation();
        if (errs.length) return Utils.toast(errs[0], 'error');

        if (existing) await reverseTransfer(existing);

        const transferNo = existing?.transferNo || Utils.genDocNo('TRF');
        const enriched = [];
        let totalQty = 0, totalFifoCost = 0;

        for (const l of validLines) {
          const prod = products.find(p => p.id === l.productId);
          await applyStockDelta(l.productId, fromId, toId, Number(l.qty));
          const fRes = await FIFO.transfer({ productId: l.productId, fromId, toId, qty: Number(l.qty), refNo: transferNo, fallbackCost: prod?.cost || 0 });
          enriched.push({ productId: l.productId, productName: prod?.name || '', sku: prod?.sku || '', qty: Number(l.qty), fifoCost: fRes.totalCost, fifoBreakdown: fRes.breakdown });
          totalQty += Number(l.qty);
          totalFifoCost += fRes.totalCost;
        }

        const fromW = warehouses.find(w => w.id === fromId);
        const toW = warehouses.find(w => w.id === toId);
        await DB.save('transfers', {
          ...(existing || {}),
          transferNo, date: document.getElementById('tr-date').value || Utils.today(),
          fromId, fromName: fromW?.name || fromId,
          toId, toName: toW?.name || toId,
          items: enriched,
          productName: enriched.length === 1 ? enriched[0].productName : `${enriched[0].productName} (+${enriched.length - 1} more)`,
          qty: totalQty, fifoCost: totalFifoCost,
          note: document.getElementById('tr-note').value.trim()
        });
        await Audit.log(existing ? 'TRANSFER_EDITED' : 'TRANSFER_CREATED', 'inventory', `${transferNo}: ${enriched.length} items (${totalQty} units)`);
        trPickers.forEach(pk => pk?.destroy?.());
        Utils.closeModal(); Utils.toast(`Transfer ${transferNo} saved!`); renderTransfers(container);
      } catch (err) {
        Utils.toast(`Transfer failed: ${err.message}`, 'error');
      }
    };
  };

  const renderTransferRow = (t) => {
    const items = getTransferItems(t);
    const totQty = items.reduce((a, i) => a + Number(i.qty || 0), 0);
    return `
      <tr class="clickable-row" data-insp-tr="${t.id}">
        <td class="p-3 font-mono font-bold">${t.transferNo || t.id}</td>
        <td class="p-3">${t.date}</td>
        <td class="p-3"><div class="font-semibold">${items.map(i => `${i.productName} (×${i.qty})`).slice(0, 2).join(', ')}</div>${items.length > 2 ? `<span class="text-[10px] text-blue-600">+${items.length - 2} more items</span>` : ''}</td>
        <td class="p-3"><span class="badge bg-slate-100 text-slate-700">${t.fromName}</span> → <span class="badge bg-blue-50 text-blue-700">${t.toName}</span></td>
        <td class="p-3 text-right font-bold text-blue-600" data-sort="${totQty}">${totQty}</td>
        <td class="p-3 text-slate-500 max-w-[160px] truncate">${t.note || '-'}</td>
        <td class="p-3 text-right whitespace-nowrap space-x-1">
          <button data-pr-tr="${t.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
          ${canMod() ? `<button data-ed-tr="${t.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-tr="${t.id}" class="text-rose-600 px-1">Delete</button>` : ''}
        </td>
      </tr>`;
  };

  const drawList = () => {
    const q = document.getElementById('tr-search').value.trim().toLowerCase();
    const list = transfers.filter(t => !q || `${t.transferNo || ''} ${t.productName || ''} ${t.fromName} ${t.toName}`.toLowerCase().includes(q)).slice().reverse();
    const tbody = document.getElementById('tr-tbody');
    const pager = document.getElementById('tr-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize: 50,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderTransferRow,
      emptyHtml: `<tr><td colspan="7" class="p-8 text-center text-slate-400">No stock transfers recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawList(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-tr]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      const t = transfers.find(x => x.id === tr.dataset.inspTr);
      const items = getTransferItems(t);
      Utils.openModal(`Transfer Status — ${t.transferNo}`, `
        <div class="space-y-3 text-xs">
          <div class="p-3 bg-emerald-50 border border-emerald-200 rounded-xl flex justify-between">
            <span class="font-bold text-emerald-800"><i class="fa-solid fa-circle-check mr-1"></i> Completed (${t.fromName} → ${t.toName})</span>
            <span class="font-mono">${t.date}</span>
          </div>
          <table class="w-full text-xs border rounded-xl overflow-hidden"><thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2 text-right">Transferred Qty</th>${canCost() ? `<th class="p-2 text-right">FIFO Value</th>` : ''}</tr></thead>
            <tbody class="divide-y">${items.map(i => `<tr><td class="p-2 font-semibold">${i.productName}</td><td class="p-2 text-right font-bold">${i.qty}</td>${canCost() ? `<td class="p-2 text-right">${Utils.formatMoney(i.fifoCost || 0)}</td>` : ''}</tr>`).join('')}</tbody>
          </table>
          ${t.note ? `<div class="p-3 bg-slate-50 rounded-xl border"><strong>Remarks:</strong><br/>${Utils.nl2br(t.note)}</div>` : ''}
        </div>`, 'lg');
    });
    tbody.querySelectorAll('[data-ed-tr]').forEach(b => b.onclick = () => openTrModal(transfers.find(x => x.id === b.dataset.edTr)));
    tbody.querySelectorAll('[data-dl-tr]').forEach(b => b.onclick = async () => {
      const tr = transfers.find(x => x.id === b.dataset.dlTr);
      if (!tr || !confirm(`Delete transfer ${tr.transferNo} and reverse stock & FIFO?`)) return;
      await reverseTransfer(tr);
      await DB.remove('transfers', tr.id);
      Utils.toast('Transfer deleted & reversed!'); renderTransfers(container);
    });
    tbody.querySelectorAll('[data-pr-tr]').forEach(b => b.onclick = () => {
      const tr = transfers.find(x => x.id === b.dataset.prTr);
      const items = getTransferItems(tr);
      Utils.printDocument({
        title: 'STOCK TRANSFER NOTE', docNo: tr.transferNo || tr.id, date: tr.date, statusBadge: 'COMPLETED',
        partyTitle: 'Transfer Route', partyName: `${tr.fromName}  →  ${tr.toName}`, partyMeta: Utils.nl2br(tr.note || ''),
        bodyHTML: `<table><thead><tr><th>#</th><th>Product</th><th style="text-align:right;">Transfer Qty</th></tr></thead><tbody>${items.map((i, idx) => `<tr><td>${idx + 1}</td><td><strong>${i.productName}</strong></td><td style="text-align:right;font-weight:700;">${i.qty}</td></tr>`).join('')}</tbody></table>`,
        totalsHTML: `<div style="font-weight:800;">Total Items: ${items.length} | Total Qty: ${items.reduce((a, i) => a + Number(i.qty), 0)}</div>`,
        settings, forceA4: true
      });
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('tr-search').oninput = Utils.debounce(() => { curPage = 1; drawList(); }, 220);
  document.getElementById('btn-new-tr').onclick = () => openTrModal();
  document.getElementById('btn-exp-tr').onclick = () => {
    const flat = [];
    transfers.forEach(t => getTransferItems(t).forEach(i => flat.push({ RefNo: t.transferNo, Date: t.date, From: t.fromName, To: t.toName, Product: i.productName, Qty: i.qty, Note: t.note || '' })));
    ExcelTool.exportJSON(flat, `Stock_Transfers_${Utils.today()}.xlsx`, 'Transfers');
  };
  document.getElementById('inp-imp-tr').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const p = products.find(x => x.sku === r.SKU || x.name === r.Product || x.name === r.ProductName);
      const fw = warehouses.find(w => w.name === r.From || w.name === r.FromWarehouse || w.code === r.FromWarehouse);
      const tw = warehouses.find(w => w.name === r.To || w.name === r.ToWarehouse || w.code === r.ToWarehouse);
      const qty = Number(r.Qty) || 0;
      if (p && fw && tw && qty > 0 && fw.id !== tw.id) {
        const transferNo = Utils.genDocNo('TRF');
        await applyStockDelta(p.id, fw.id, tw.id, qty);
        const fRes = await FIFO.transfer({ productId: p.id, fromId: fw.id, toId: tw.id, qty, refNo: transferNo, fallbackCost: p.cost });
        await DB.save('transfers', { transferNo, date: r.Date || Utils.today(), fromId: fw.id, fromName: fw.name, toId: tw.id, toName: tw.name, items: [{ productId: p.id, productName: p.name, qty, fifoCost: fRes.totalCost, fifoBreakdown: fRes.breakdown }], productName: p.name, qty, note: r.Note || 'Excel Import' });
      }
    }
    renderTransfers(container);
  });
  drawList();
}

/* =========================================================
4. MULTI-ITEM, MULTI-LOCATION STOCK ADJUSTMENTS (BLANK KEYWORD PICKER + BOTTOM SCAN/ADD)
   ========================================================= */
export async function renderAdjustments(container) {
  const [adjustments, products, warehouses, settingsList] = await Promise.all([
    DB.getAll('adjustments'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  let curPage = 1;

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-adj" class="btn-primary"><i class="fa-solid fa-sliders"></i> New Multi-Item Adjustment</button>
        <button id="btn-exp-adj" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-adj" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <input id="adj-search" class="input-field w-52 text-xs" placeholder="Search Ref, Reason..." />
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">Ref No (Click for Details)</th><th class="p-3">Date</th>
              <th class="p-3">Locations &amp; Items Adjusted</th><th class="p-3 text-right">Net Qty</th>
              <th class="p-3">Reason / Remarks</th><th class="p-3 text-right">Actions</th>
            </tr>
          </thead>
          <tbody id="adj-tbody" class="divide-y"></tbody>
        </table>
      </div>
      <div id="adj-pager" class="px-3.5 py-2.5 bg-slate-50 border-t"></div>
    </div>
  `;

  const applyAdjStock = async (prodId, whId, delta) => {
    const allProds = await DB.getAll('products');
    const p = allProds.find(x => x.id === prodId);
    if (!p) return;
    p.stock = p.stock || {};
    p.stock[whId] = Number(p.stock[whId] || 0) + Number(delta);
    await DB.save('products', p);
  };

  const reverseAdjustment = async (adj) => {
    const items = getAdjustmentItems(adj);
    for (const it of items) {
      await applyAdjStock(it.productId, it.warehouseId, -Number(it.delta || 0));
      if (Number(it.delta) < 0) await FIFO.reverseConsumption(it.fifoBreakdown || []);
    }
    await FIFO.removeByRef(adj.adjNo);
  };

  const openAdjModal = (existing = null) => {
    if (!products.length || !warehouses.length) return Utils.toast('Add products and warehouses first', 'error');
    const a = existing || {
      date: Utils.today(), reason: '',
      items: [{ productId: '', warehouseId: warehouses[0].id, type: 'ADD', qty: 1 }]
    };
    const lines = JSON.parse(JSON.stringify(getAdjustmentItems(a).map(i => ({
      productId: i.productId || '',
      warehouseId: i.warehouseId || warehouses[0].id,
      type: Number(i.delta ?? 1) < 0 ? 'SUB' : 'ADD',
      qty: Math.abs(Number(i.delta ?? i.qty ?? 1)) || 1
    }))));
    let adjPickers = [];

    Utils.openModal(existing ? `Edit Adjustment: ${a.adjNo}` : 'New Multi-Item, Multi-Location Stock Adjustment', `
      <form id="f-adj" class="space-y-3" novalidate>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div><label class="text-xs font-semibold">Adjustment Date</label><input id="adj-date" type="date" class="input-field" value="${a.date}"></div>
          <div class="md:col-span-2"><label class="text-xs font-semibold">Reason / Audit Remarks (Paragraph) *</label><textarea id="adj-reason" rows="2" class="input-field" placeholder="Physical cycle count, damage, expired stock...">${a.reason || ''}</textarea></div>
        </div>

        <div class="border rounded-xl overflow-hidden bg-white">
          <div class="overflow-x-auto max-h-64">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr>
                  <th class="p-2 min-w-[210px]">Product (Type keyword to shortlist)</th>
                  <th class="p-2 min-w-[165px]">Warehouse / Location</th>
                  <th class="p-2 min-w-[130px]">Action</th>
                  <th class="p-2 w-24 text-center">Qty</th>
                  <th class="p-2 w-10"></th>
                </tr>
              </thead>
              <tbody id="adj-lines-body" class="divide-y"></tbody>
            </table>
          </div>
          <div class="px-2.5 py-1.5 bg-slate-50 border-t flex flex-wrap justify-between items-center gap-2">
            <div class="flex gap-2">
              <button type="button" id="adj-add-ln" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Line</button>
              <button type="button" id="adj-scan-btn" class="btn-secondary text-xs py-1 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan Product</button>
            </div>
            <span class="text-[10px] text-slate-400">Type SKU or Product Name to filter shortlist</span>
          </div>
        </div>

        <div class="flex justify-between items-center pt-2 border-t">
          <div id="adj-sum" class="text-xs font-bold text-slate-600"></div>
          <div class="flex gap-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary"><i class="fa-solid fa-check"></i> Save Adjustment</button>
          </div>
        </div>
      </form>
    `, 'xl');

    const updateSummary = () => {
      const active = lines.filter(l => l.productId);
      const adds = active.filter(l => l.type === 'ADD').reduce((a, b) => a + Number(b.qty || 0), 0);
      const subs = active.filter(l => l.type === 'SUB').reduce((a, b) => a + Number(b.qty || 0), 0);
      document.getElementById('adj-sum').innerHTML = `${active.length} line(s) • <span class="text-emerald-600">+${adds} Added</span> / <span class="text-rose-600">-${subs} Deducted</span>`;
    };

    const renderLines = () => {
      adjPickers.forEach(pk => pk?.destroy?.());
      adjPickers = [];
      const tbody = document.getElementById('adj-lines-body');
      tbody.innerHTML = lines.map((l, idx) => `
        <tr>
          <td class="p-1.5"><div id="adj-pp-${idx}"></div></td>
          <td class="p-1.5">
            <select data-aw="${idx}" class="input-field line-wh-select text-xs py-1">
              ${warehouses.map(w => {
                const cur = l.productId ? Number(products.find(p => p.id === l.productId)?.stock?.[w.id] || 0) : null;
                return `<option value="${w.id}" ${w.id === l.warehouseId ? 'selected' : ''}>${w.code || w.name}${cur !== null ? ` (Now: ${cur})` : ''}</option>`;
              }).join('')}
            </select>
          </td>
          <td class="p-1.5">
            <select data-at="${idx}" class="input-field text-xs py-1 font-semibold ${l.type === 'SUB' ? 'text-rose-600' : 'text-emerald-700'}">
              <option value="ADD" ${l.type === 'ADD' ? 'selected' : ''}>Add (+)</option>
              <option value="SUB" ${l.type === 'SUB' ? 'selected' : ''}>Deduct (-)</option>
            </select>
          </td>
          <td class="p-1.5"><input type="number" min="1" data-aq="${idx}" class="input-field line-qty-input text-xs py-1 mx-auto" value="${l.qty}"></td>
          <td class="p-1.5 text-center"><button type="button" data-arm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
        </tr>`).join('');

      lines.forEach((l, idx) => {
        const pk = Utils.mountProductPicker(document.getElementById(`adj-pp-${idx}`), {
          products,
          selectedId: l.productId || '',
          placeholder: 'Type SKU, Name, Barcode...',
          metaFn: (p) => `${p.sku || '-'} • Current OH: ${Number(p.stock?.[l.warehouseId] || 0)}`,
          onSelect: (p) => {
            lines[idx].productId = p?.id || '';
            renderLines();
          }
        });
        adjPickers.push(pk);
      });

      tbody.querySelectorAll('[data-aw]').forEach(el => el.onchange = () => { lines[el.dataset.aw].warehouseId = el.value; });
      tbody.querySelectorAll('[data-at]').forEach(el => el.onchange = () => { lines[el.dataset.at].type = el.value; el.className = `input-field text-xs py-1 font-semibold ${el.value === 'SUB' ? 'text-rose-600' : 'text-emerald-700'}`; updateSummary(); });
      tbody.querySelectorAll('[data-aq]').forEach(el => el.oninput = () => { lines[el.dataset.aq].qty = Math.max(0, Number(el.value) || 0); updateSummary(); });
      tbody.querySelectorAll('[data-arm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.arm, 1); renderLines(); });
      updateSummary();
    };

    renderLines();
    document.getElementById('adj-add-ln').onclick = () => {
      lines.push({ productId: '', warehouseId: warehouses[0].id, type: 'ADD', qty: 1 });
      renderLines();
      adjPickers[adjPickers.length - 1]?.focus?.();
    };
    document.getElementById('adj-scan-btn').onclick = () => launchScanInto((code) => {
      const hit = findProductByCode(products, code);
      if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');
      const existingLine = lines.find(l => l.productId === hit.id);
      if (existingLine) {
        existingLine.qty = Number(existingLine.qty || 0) + 1;
        Utils.toast(`+1 Qty: ${hit.name} (Total: ${existingLine.qty})`);
      } else {
        const blankIdx = lines.findIndex(l => !l.productId);
        const nl = { productId: hit.id, warehouseId: warehouses[0].id, type: 'ADD', qty: 1 };
        if (blankIdx >= 0) lines[blankIdx] = nl;
        else lines.push(nl);
        Utils.toast(`Added: ${hit.name}`);
      }
      renderLines();
    });

    document.getElementById('f-adj').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const reason = document.getElementById('adj-reason').value.trim();
        if (!reason) return Utils.toast('Please enter a reason for adjustment', 'error');
        const validLines = lines.filter(l => l.productId && l.warehouseId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Add at least one line with qty > 0', 'error');

        if (existing) await reverseAdjustment(existing);

        const date = document.getElementById('adj-date').value || Utils.today();
        const adjNo = existing?.adjNo || Utils.genDocNo('ADJ');
        const enriched = [];
        let netDelta = 0;

        for (const l of validLines) {
          const prod = products.find(p => p.id === l.productId);
          const wh = warehouses.find(w => w.id === l.warehouseId);
          const delta = (l.type === 'SUB' ? -1 : 1) * Math.abs(Number(l.qty));
          netDelta += delta;

          await applyAdjStock(l.productId, l.warehouseId, delta);
          let fifoBreakdown = [];
          if (delta > 0) {
            await FIFO.addLayer({ productId: l.productId, warehouseId: l.warehouseId, qty: delta, unitCost: prod?.cost || 0, date, refNo: adjNo, source: 'ADJUSTMENT' });
          } else {
            const fRes = await FIFO.consume({ productId: l.productId, warehouseId: l.warehouseId, qty: Math.abs(delta), fallbackCost: prod?.cost || 0 });
            fifoBreakdown = fRes.breakdown;
          }
          enriched.push({ productId: l.productId, productName: prod?.name || '', warehouseId: l.warehouseId, warehouseName: wh?.name || '', delta, fifoBreakdown });
        }

        await DB.save('adjustments', {
          ...(existing || {}), adjNo, date, reason, items: enriched,
          productName: enriched.length === 1 ? enriched[0].productName : `${enriched[0].productName} (+${enriched.length - 1} more)`,
          warehouseName: [...new Set(enriched.map(i => i.warehouseName))].join(', '),
          delta: netDelta
        });
        await Audit.log(existing ? 'ADJ_EDITED' : 'ADJ_CREATED', 'inventory', `${adjNo}: ${enriched.length} lines (Net ${netDelta})`);
        adjPickers.forEach(pk => pk?.destroy?.());
        Utils.closeModal(); Utils.toast(`Adjustment ${adjNo} saved!`); renderAdjustments(container);
      } catch (err) {
        Utils.toast(`Adjustment failed: ${err.message}`, 'error');
      }
    };
  };

  const renderAdjRow = (a) => {
    const items = getAdjustmentItems(a);
    const net = items.reduce((s, i) => s + Number(i.delta || 0), 0);
    return `
      <tr class="clickable-row" data-insp-adj="${a.id}">
        <td class="p-3 font-mono font-bold">${a.adjNo}</td>
        <td class="p-3">${a.date}</td>
        <td class="p-3"><div class="font-semibold">${items.map(i => `${i.productName} [${i.warehouseName}] (${i.delta >= 0 ? '+' : ''}${i.delta})`).slice(0, 2).join(', ')}</div>${items.length > 2 ? `<span class="text-[10px] text-blue-600">+${items.length - 2} more lines</span>` : ''}</td>
        <td class="p-3 text-right font-bold ${net >= 0 ? 'text-emerald-600' : 'text-rose-600'}" data-sort="${net}">${net >= 0 ? '+' : ''}${net}</td>
        <td class="p-3 text-slate-500 max-w-[180px] truncate">${a.reason || '-'}</td>
        <td class="p-3 text-right whitespace-nowrap space-x-1">
          <button data-pr-adj="${a.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
          ${canMod() ? `<button data-ed-adj="${a.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-adj="${a.id}" class="text-rose-600 px-1">Delete</button>` : ''}
        </td>
      </tr>`;
  };

  const drawList = () => {
    const q = document.getElementById('adj-search').value.trim().toLowerCase();
    const list = adjustments.filter(a => !q || `${a.adjNo} ${a.reason || ''} ${a.productName || ''} ${a.warehouseName || ''}`.toLowerCase().includes(q)).slice().reverse();
    const tbody = document.getElementById('adj-tbody');
    const pager = document.getElementById('adj-pager');
    const res = Utils.paginateTable({
      rows: list,
      page: curPage,
      pageSize: 50,
      tbodyEl: tbody,
      pagerEl: pager,
      renderRow: renderAdjRow,
      emptyHtml: `<tr><td colspan="6" class="p-8 text-center text-slate-400">No stock adjustments recorded.</td></tr>`,
      onPageChange: (nextPg) => { curPage = nextPg; drawList(); }
    });
    curPage = res.page;

    tbody.querySelectorAll('[data-insp-adj]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      const a = adjustments.find(x => x.id === tr.dataset.inspAdj);
      const items = getAdjustmentItems(a);
      Utils.openModal(`Adjustment Details — ${a.adjNo}`, `
        <div class="space-y-3 text-xs">
          <div class="p-3 bg-slate-50 rounded-xl border flex justify-between"><strong>Date: ${a.date}</strong><span class="badge bg-blue-100 text-blue-700">${items.length} Line(s)</span></div>
          <table class="w-full text-xs border rounded-xl overflow-hidden"><thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2">Warehouse</th><th class="p-2 text-right">Delta Qty</th></tr></thead>
            <tbody class="divide-y">${items.map(i => `<tr><td class="p-2 font-semibold">${i.productName}</td><td class="p-2">${i.warehouseName}</td><td class="p-2 text-right font-bold ${i.delta >= 0 ? 'text-emerald-600' : 'text-rose-600'}">${i.delta >= 0 ? '+' : ''}${i.delta}</td></tr>`).join('')}</tbody>
          </table>
          <div class="p-3 bg-slate-50 rounded-xl border"><strong>Reason:</strong><br/>${Utils.nl2br(a.reason)}</div>
        </div>`, 'lg');
    });
    tbody.querySelectorAll('[data-ed-adj]').forEach(b => b.onclick = () => openAdjModal(adjustments.find(x => x.id === b.dataset.edAdj)));
    tbody.querySelectorAll('[data-dl-adj]').forEach(b => b.onclick = async () => {
      const a = adjustments.find(x => x.id === b.dataset.dlAdj);
      if (!a || !confirm(`Delete adjustment ${a.adjNo} and reverse stock & FIFO?`)) return;
      await reverseAdjustment(a);
      await DB.remove('adjustments', a.id);
      Utils.toast('Adjustment deleted & reversed!'); renderAdjustments(container);
    });
    tbody.querySelectorAll('[data-pr-adj]').forEach(b => b.onclick = () => {
      const a = adjustments.find(x => x.id === b.dataset.prAdj);
      const items = getAdjustmentItems(a);
      Utils.printDocument({
        title: 'STOCK ADJUSTMENT VOUCHER', docNo: a.adjNo, date: a.date, statusBadge: 'POSTED',
        partyTitle: 'Audit Reason', partyName: a.reason || 'Stock Adjustment',
        bodyHTML: `<table><thead><tr><th>Product</th><th>Warehouse</th><th style="text-align:right;">Adjusted Qty</th></tr></thead><tbody>${items.map(i => `<tr><td><strong>${i.productName}</strong></td><td>${i.warehouseName}</td><td style="text-align:right;font-weight:700;">${i.delta >= 0 ? '+' : ''}${i.delta}</td></tr>`).join('')}</tbody></table>`,
        settings, forceA4: true
      });
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('adj-search').oninput = Utils.debounce(() => { curPage = 1; drawList(); }, 220);
  document.getElementById('btn-new-adj').onclick = () => openAdjModal();
  document.getElementById('btn-exp-adj').onclick = () => {
    const flat = [];
    adjustments.forEach(a => getAdjustmentItems(a).forEach(i => flat.push({ RefNo: a.adjNo, Date: a.date, Product: i.productName, Warehouse: i.warehouseName, DeltaQty: i.delta, Reason: a.reason })));
    ExcelTool.exportJSON(flat, `Stock_Adjustments_${Utils.today()}.xlsx`, 'Adjustments');
  };
  document.getElementById('inp-imp-adj').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const p = products.find(x => x.sku === r.SKU || x.name === r.Product || x.name === r.ProductName);
      const w = warehouses.find(x => x.name === r.Warehouse || x.code === r.Warehouse);
      const delta = Number(r.DeltaQty) || 0;
      if (p && w && delta !== 0) {
        const adjNo = Utils.genDocNo('ADJ');
        await applyAdjStock(p.id, w.id, delta);
        let fifoBreakdown = [];
        if (delta > 0) await FIFO.addLayer({ productId: p.id, warehouseId: w.id, qty: delta, unitCost: p.cost || 0, refNo: adjNo, source: 'ADJUSTMENT' });
        else { const fr = await FIFO.consume({ productId: p.id, warehouseId: w.id, qty: Math.abs(delta), fallbackCost: p.cost || 0 }); fifoBreakdown = fr.breakdown; }
        await DB.save('adjustments', { adjNo, date: r.Date || Utils.today(), reason: r.Reason || 'Excel Import', items: [{ productId: p.id, productName: p.name, warehouseId: w.id, warehouseName: w.name, delta, fifoBreakdown }], productName: p.name, warehouseName: w.name, delta });
      }
    }
    renderAdjustments(container);
  });
  drawList();
}
// === END OF inventory.js ===
