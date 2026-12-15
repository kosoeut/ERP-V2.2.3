import { DB } from '../core/db.js';
import { Utils } from '../core/utils.js';
import { BranchGuard } from '../core/branch-guard.js';
import { CashbookEngine } from '../core/cashbook-engine.js';
import { SerialEngine } from '../core/serial-engine.js';
import { StockControl } from '../core/stock-control.js';
import { LoyaltyEngine } from '../core/loyalty-engine.js';
import { ExcelTool } from '../core/excel.js';

const canPnL = () => window.ERP?.canViewPnL ? window.ERP.canViewPnL() : false;
const canMargin = () => window.ERP?.canViewMargin ? window.ERP.canViewMargin() : false;

let biCharts = {};
function destroyCharts() {
  Object.values(biCharts).forEach(ch => { try { ch?.destroy(); } catch (_) {} });
  biCharts = {};
}

function getFiscalRange(fyStartYear, quarter) {
  const y = Number(fyStartYear);
  const ranges = {
    ALL: [`${y}-04-01`, `${y + 1}-03-31`],
    Q1: [`${y}-04-01`, `${y}-06-30`],
    Q2: [`${y}-07-01`, `${y}-09-30`],
    Q3: [`${y}-10-01`, `${y}-12-31`],
    Q4: [`${y + 1}-01-01`, `${y + 1}-03-31`]
  };
  return ranges[quarter] || ranges.ALL;
}

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export async function renderDashboard(container) {
  destroyCharts();
  const [
    rawSales, rawPurchases, products, rawWarehouses, categories, employees,
    deliveries, expenses, returns, consignments, picklists, customers, suppliers,
    settingsList, cashData, serialAlerts
  ] = await Promise.all([
    DB.getAll('sales'), DB.getAll('purchases'), DB.getAll('products'), DB.getAll('warehouses'),
    DB.getAll('productCategories'), DB.getAll('employees'), DB.getAll('deliveries'),
    DB.getAll('expenses'), DB.getAll('returns'), DB.getAll('consignments'),
    DB.getAll('picklists').catch(() => []), DB.getAll('customers').catch(() => []),
    DB.getAll('suppliers').catch(() => []), DB.getAll('settings').catch(() => []),
    CashbookEngine.loadLedger().catch(() => ({ summary: { grandBalance: 0 } })),
    SerialEngine.getAlerts(30).catch(() => ({ expiredStock: [], expiringStock: [] }))
  ]);

  const warehouses = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(rawWarehouses) : rawWarehouses;
  const sales = (BranchGuard.filterRecords ? BranchGuard.filterRecords(rawSales) : rawSales)
    .filter(s => s.orderStage !== 'Cancelled');
  const purchases = BranchGuard.filterRecords ? BranchGuard.filterRecords(rawPurchases) : rawPurchases;
  const loyaltyCfg = LoyaltyEngine.getConfig(settingsList[0] || {});
  const invMatrix = StockControl.buildInventoryMatrix(products, sales, purchases, warehouses);

  const cashBalance = Number(cashData?.summary?.grandBalance || 0);
  const expiryAlertCount = (serialAlerts?.expiredStock?.length || 0) + (serialAlerts?.expiringStock?.length || 0);
  const openPicklists = picklists.filter(p => p.status !== 'Dispatched' && p.status !== 'Picked').length;
  const totalLoyaltyPts = customers.reduce((s, c) => s + Number(c.pointsBalance || 0), 0);

  const prodMap = new Map(products.map(p => [p.id, p]));
  const catMap = new Map(categories.map(c => [c.id, c]));
  const custMap = new Map(customers.map(c => [c.id, c]));
  const supMap = new Map(suppliers.map(s => [s.id, s]));
  const l1Cats = categories.filter(c => c.level === 1);
  const l1ByName = new Map(l1Cats.map(c => [String(c.name || '').trim().toLowerCase(), c]));

  // Resolve real product category (catL1 ID or product.category text — never fakes "General")
  const resolveCategory = (prod, itemFallback = null) => {
    if (prod?.catL1 && catMap.has(prod.catL1)) {
      return { key: prod.catL1, name: catMap.get(prod.catL1).name };
    }
    const raw = String(prod?.category || itemFallback?.category || '').trim();
    if (raw && raw.toLowerCase() !== 'general') {
      const topName = raw.split('>')[0].trim();
      const matchedL1 = l1ByName.get(topName.toLowerCase());
      if (matchedL1) return { key: matchedL1.id, name: matchedL1.name };
      return { key: `CAT:${topName}`, name: topName };
    }
    return { key: '__UNCAT__', name: 'Uncategorized' };
  };

  const getCategoryNameByKey = (key) => {
    if (!key) return '';
    if (key === '__UNCAT__') return 'Uncategorized';
    if (key.startsWith('CAT:')) return key.slice(4);
    return catMap.get(key)?.name || key;
  };

  const extraProductCatNames = [...new Set(
    products
      .map(p => String(p.category || '').split('>')[0].trim())
      .filter(n => n && n.toLowerCase() !== 'general' && !l1ByName.has(n.toLowerCase()))
  )].sort();

  const getProdAtp = (prodId, whId = '') => {
    const pObj = prodMap.get(prodId);
    const m = invMatrix.byProduct[prodId];
    if (whId) {
      return m?.byWarehouse?.[whId]?.available ?? Number(pObj?.stock?.[whId] || 0);
    }
    if (typeof m?.available === 'number') return m.available;
    return warehouses.reduce((s, w) => s + (m?.byWarehouse?.[w.id]?.available ?? Number(pObj?.stock?.[w.id] || 0)), 0);
  };

  const now = new Date();
  const defaultFY = now.getMonth() >= 3 ? now.getFullYear() : now.getFullYear() - 1;

  // Unified BI Cross-Filter & Explorer State
  const biState = {
    period: 'ALL',
    start: `${now.getFullYear()}-01-01`,
    end: Utils.today(),
    warehouseId: '',
    catL1: '',
    employeeId: '',
    paymentMethod: '',
    month: '',
    payStatus: '',
    productId: '',
    customerId: '',
    supplierId: '',
    scatterMode: 'products', // 'products' | 'customers'
    payChartMode: 'doughnut', // 'doughnut' | 'pie'
    activeTab: 'products',   // 'products' | 'customers' | 'vouchers' | 'suppliers' | 'categories'
    topN: 10,                // 5, 10, 20, 50, 100, 99999
    tableSearch: '',
    tableStatus: '',
    sortBy: 'rev',
    sortDir: 'desc'
  };

  let latestTableExport = [];

  container.innerHTML = `
    <!-- Executive BI Hero Command Center -->
    <div class="rounded-2xl bg-gradient-to-r from-slate-900 via-blue-950 to-indigo-950 text-white p-4 md:p-5 mb-4 shadow-lg border border-slate-800">
      <div class="flex flex-wrap items-center justify-between gap-3 mb-3.5">
        <div>
          <div class="flex flex-wrap items-center gap-2">
            <span class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[10px] font-bold bg-emerald-500/20 text-emerald-300 border border-emerald-400/30">
              <span class="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse"></span> LIVE EXECUTIVE BI
            </span>
            <span class="text-[11px] text-slate-300 font-mono">${Utils.activeCurrency?.code || 'MMK'} • ${Utils.today()}</span>
            <span id="bi-hero-pulse" class="inline-flex flex-wrap items-center gap-1.5 text-[10px]"></span>
          </div>
          <h2 class="text-lg md:text-xl font-extrabold tracking-tight mt-1">SmartBiz Analytics &amp; Operations Intelligence</h2>
        </div>

        <div class="flex flex-wrap gap-1.5">
          <button id="bi-reset" type="button" class="px-3 py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-white text-xs font-semibold border border-white/15 transition">
            <i class="fa-solid fa-rotate-left mr-1"></i>Reset BI
          </button>
          <button type="button" onclick="window.ERP.navigate('sales')" class="px-3 py-1.5 rounded-xl bg-blue-500 hover:bg-blue-400 text-white text-xs font-bold shadow-sm transition">
            <i class="fa-solid fa-plus mr-1"></i>New Sales
          </button>
          <button type="button" onclick="window.ERP.navigate('picklists')" class="px-3 py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-white text-xs font-semibold border border-white/15 transition">
            <i class="fa-solid fa-clipboard-list text-purple-300 mr-1"></i>Picklists (${openPicklists})
          </button>
          <button type="button" onclick="window.ERP.navigate('cashbook')" class="px-3 py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-white text-xs font-semibold border border-white/15 transition">
            <i class="fa-solid fa-book-open text-emerald-300 mr-1"></i>Cashbook
          </button>
          <a href="stock-check.html" target="_blank" class="px-3 py-1.5 rounded-xl bg-white/10 hover:bg-white/20 text-white text-xs font-semibold border border-white/15 transition">
            <i class="fa-solid fa-qrcode text-amber-300 mr-1"></i>Stock Check
          </a>
        </div>
      </div>

      <!-- BI Global Slicer Bar -->
      <div class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2 bg-white/10 backdrop-blur-sm p-2.5 rounded-xl border border-white/15">
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">Period</label>
          <select id="bi-per" class="w-full rounded-lg bg-white text-slate-800 text-xs px-2.5 py-1.5 font-semibold focus:outline-none">
            <option value="ALL">All Time</option>
            <option value="TODAY">Today</option>
            <option value="7">Last 7 Days</option>
            <option value="30">Last 30 Days</option>
            <option value="MONTH">This Month</option>
            <option value="90">Last 90 Days</option>
            <option value="FY_${defaultFY}">FY ${defaultFY}-${defaultFY + 1}</option>
            <option value="CUSTOM">Custom Range</option>
          </select>
        </div>
        <div id="bi-cust-dates" class="hidden col-span-2 grid grid-cols-2 gap-1.5">
          <div><label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">Start</label><input id="bi-st" type="date" class="w-full rounded-lg bg-white text-slate-800 text-xs px-2 py-1.5" value="${biState.start}"></div>
          <div><label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">End</label><input id="bi-en" type="date" class="w-full rounded-lg bg-white text-slate-800 text-xs px-2 py-1.5" value="${biState.end}"></div>
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">Branch / Warehouse</label>
          <select id="bi-wh" class="w-full rounded-lg bg-white text-slate-800 text-xs px-2.5 py-1.5 font-semibold">
            <option value="">All Branches</option>
            ${warehouses.map(w => `<option value="${w.id}">${esc(w.name)}</option>`).join('')}
          </select>
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">Category</label>
          <select id="bi-cat" class="w-full rounded-lg bg-white text-slate-800 text-xs px-2.5 py-1.5 font-semibold">
            <option value="">All Categories</option>
            ${l1Cats.map(c => `<option value="${c.id}">${esc(c.name)}</option>`).join('')}
            ${extraProductCatNames.map(n => `<option value="CAT:${esc(n)}">${esc(n)}</option>`).join('')}
            <option value="__UNCAT__">Uncategorized</option>
          </select>
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">Staff / Sales Rep</label>
          <select id="bi-emp" class="w-full rounded-lg bg-white text-slate-800 text-xs px-2.5 py-1.5 font-semibold">
            <option value="">All Staff</option>
            ${employees.map(e => `<option value="${e.id}">${esc(e.name)}</option>`).join('')}
          </select>
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-300 block mb-0.5">Supplier (PO)</label>
          <select id="bi-sup" class="w-full rounded-lg bg-white text-slate-800 text-xs px-2.5 py-1.5 font-semibold">
            <option value="">All Suppliers</option>
            ${suppliers.map(s => `<option value="${s.id}">${esc(s.name)}</option>`).join('')}
          </select>
        </div>
      </div>

      <!-- Active Cross-Filter Chips -->
      <div id="bi-chips" class="flex flex-wrap gap-1.5 items-center text-[11px] mt-2.5"></div>
    </div>

    <!-- Executive KPI Grid -->
    <div id="bi-kpis" class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-2.5 mb-4"></div>

    <!-- Row 1 Charts: Column+Line Combo (8 cols) + Pie/Doughnut (4 cols) -->
    <div class="grid grid-cols-1 lg:grid-cols-12 gap-4 mb-4">
      <div class="card p-4 lg:col-span-8">
        <div class="flex flex-wrap justify-between items-center gap-2 mb-2">
          <div>
            <h3 class="font-extrabold text-sm text-slate-800"><i class="fa-solid fa-chart-column text-blue-600 mr-1.5"></i>Revenue, Profit &amp; Trend (Column + Line)</h3>
            <p class="text-[11px] text-slate-400">Click any monthly column to cross-filter the entire dashboard</p>
          </div>
          <span class="badge bg-blue-50 text-blue-700 border border-blue-200">${Utils.activeCurrency?.code || 'MMK'}</span>
        </div>
        <div class="h-64"><canvas id="bi-ch-combo"></canvas></div>
      </div>

      <div class="card p-4 lg:col-span-4">
        <div class="flex justify-between items-center gap-2 mb-2">
          <div>
            <h3 class="font-extrabold text-sm text-slate-800"><i class="fa-solid fa-chart-pie text-indigo-600 mr-1.5"></i>Payment Mix</h3>
            <p class="text-[11px] text-slate-400">Click slice to filter</p>
          </div>
          <div class="flex gap-1 bg-slate-100 p-0.5 rounded-lg text-[10px]">
            <button type="button" id="bi-pie-doughnut" class="px-2 py-0.5 rounded font-bold bg-white shadow-xs text-blue-700">Donut</button>
            <button type="button" id="bi-pie-solid" class="px-2 py-0.5 rounded font-semibold text-slate-500">Pie</button>
          </div>
        </div>
        <div class="h-64"><canvas id="bi-ch-pay"></canvas></div>
      </div>
    </div>

    <!-- Row 2 Charts: Scatter Matrix + Horizontal Bar (Category) + Column Bar (Branch) -->
    <div class="grid grid-cols-1 lg:grid-cols-12 gap-4 mb-4">
      <div class="card p-4 lg:col-span-5">
        <div class="flex flex-wrap justify-between items-center gap-2 mb-2">
          <div>
            <h3 class="font-extrabold text-sm text-slate-800"><i class="fa-solid fa-braille text-purple-600 mr-1.5"></i>Performance Scatter Matrix</h3>
            <p id="bi-scatter-sub" class="text-[11px] text-slate-400">Qty Sold (X) vs Revenue (Y) • Click dot to cross-filter</p>
          </div>
          <div class="flex gap-1 bg-slate-100 p-0.5 rounded-lg text-[10px]">
            <button type="button" id="bi-sc-prod" class="px-2 py-0.5 rounded font-bold bg-white shadow-xs text-purple-700">Products</button>
            <button type="button" id="bi-sc-cust" class="px-2 py-0.5 rounded font-semibold text-slate-500">Customers</button>
          </div>
        </div>
        <div class="h-60"><canvas id="bi-ch-scatter"></canvas></div>
      </div>

      <div class="card p-4 lg:col-span-4">
        <div class="flex justify-between items-start mb-2">
          <div>
            <h3 class="font-extrabold text-sm text-slate-800"><i class="fa-solid fa-bars-staggered text-emerald-600 mr-1.5"></i>Sales by Category (Bar)</h3>
            <p class="text-[11px] text-slate-400">Click bar to filter category</p>
          </div>
          <span id="bi-cat-active-tag" class="hidden badge bg-emerald-100 text-emerald-800 font-bold text-[10px]"></span>
        </div>
        <div class="h-60"><canvas id="bi-ch-cat"></canvas></div>
      </div>

      <div class="card p-4 lg:col-span-3">
        <div class="flex justify-between items-start mb-2">
          <div>
            <h3 class="font-extrabold text-sm text-slate-800"><i class="fa-solid fa-warehouse text-sky-600 mr-1.5"></i>Branch Sales (Col)</h3>
            <p class="text-[11px] text-slate-400">Click bar to filter branch</p>
          </div>
          <span id="bi-wh-active-tag" class="hidden badge bg-sky-100 text-sky-800 font-bold text-[10px]"></span>
        </div>
        <div class="h-60"><canvas id="bi-ch-wh"></canvas></div>
      </div>
    </div>

    <!-- Interactive BI Data Explorer & Leaderboards (Top 5 to Top 100 + Sort & Filter) -->
    <div class="card overflow-hidden">
      <div class="p-3.5 bg-slate-50 border-b flex flex-wrap items-center justify-between gap-3">
        <div class="flex flex-wrap gap-1.5" id="bi-tabs">
          <button type="button" data-bi-tab="products" class="tab-btn active"><i class="fa-solid fa-box-open mr-1"></i>Top Products</button>
          <button type="button" data-bi-tab="customers" class="tab-btn"><i class="fa-solid fa-crown mr-1"></i>Top Customers</button>
          <button type="button" data-bi-tab="vouchers" class="tab-btn"><i class="fa-solid fa-file-invoice-dollar mr-1"></i>Top Vouchers (Net / Profit / Basket)</button>
          <button type="button" data-bi-tab="suppliers" class="tab-btn"><i class="fa-solid fa-industry mr-1"></i>Top Suppliers</button>
          <button type="button" data-bi-tab="categories" class="tab-btn"><i class="fa-solid fa-layer-group mr-1"></i>Categories</button>
        </div>

        <div class="flex flex-wrap items-center gap-2">
          <div class="flex items-center gap-1.5">
            <label class="text-[11px] font-bold text-slate-500">Show:</label>
            <select id="bi-top-n" class="input-field text-xs py-1 w-24 font-bold text-blue-700">
              <option value="5">Top 5</option>
              <option value="10" selected>Top 10</option>
              <option value="20">Top 20</option>
              <option value="50">Top 50</option>
              <option value="100">Top 100</option>
              <option value="99999">All</option>
            </select>
          </div>
          <select id="bi-tbl-status" class="input-field text-xs py-1 w-32">
            <option value="">All Status</option>
          </select>
          <input id="bi-tbl-search" class="input-field text-xs py-1 w-44 sm:w-52" placeholder="Filter table rows..." />
          <button type="button" id="bi-tbl-export" class="btn-secondary text-xs py-1 px-2.5">
            <i class="fa-solid fa-file-excel text-emerald-600"></i> Export
          </button>
        </div>
      </div>

      <div id="bi-tbl-meta" class="px-4 py-2 bg-white border-b text-[11px] text-slate-500 flex flex-wrap justify-between items-center gap-2"></div>

      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead id="bi-tbl-head" class="bg-slate-50/90 border-b text-slate-600"></thead>
          <tbody id="bi-tbl-body" class="divide-y"></tbody>
        </table>
      </div>
    </div>
  `;

  const syncSlicerInputs = () => {
    const whEl = document.getElementById('bi-wh');
    const catEl = document.getElementById('bi-cat');
    const empEl = document.getElementById('bi-emp');
    const supEl = document.getElementById('bi-sup');
    if (whEl) whEl.value = biState.warehouseId;
    if (catEl) catEl.value = biState.catL1;
    if (empEl) empEl.value = biState.employeeId;
    if (supEl) supEl.value = biState.supplierId;
  };

  const toggleCross = (key, val) => {
    biState[key] = biState[key] === val ? '' : val;
    syncSlicerInputs();
    renderBI();
  };

  const openVoucherQuickModal = (saleId) => {
    const s = sales.find(x => x.id === saleId);
    if (!s) return;
    Utils.openModal(`Voucher Quick View — ${s.invoiceNo || s.id}`, `
      <div class="space-y-3 text-xs">
        <div class="grid grid-cols-2 sm:grid-cols-4 gap-2 p-3 rounded-xl bg-slate-50 border">
          <div><span class="text-slate-400 block">Date</span><strong>${esc(s.date || '-')}</strong></div>
          <div><span class="text-slate-400 block">Customer</span><strong>${esc(s.customerName || 'Walk-in')}</strong></div>
          <div><span class="text-slate-400 block">Payment</span><strong>${esc(s.paymentMethod || 'Cash')} (${esc(s.paymentStatus || 'Paid')})</strong></div>
          <div><span class="text-slate-400 block">Stage</span><strong>${esc(s.orderStage || s.deliveryStatus || 'Delivered')}</strong></div>
        </div>
        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr><th class="p-2">Item</th><th class="p-2">Category</th><th class="p-2 text-right">Qty</th><th class="p-2 text-right">Price</th><th class="p-2 text-right">Net</th></tr>
            </thead>
            <tbody class="divide-y">
              ${(s.items || []).map(it => {
                const cat = resolveCategory(prodMap.get(it.productId), it).name;
                const net = Math.max(0, (Number(it.qty || 0) * Number(it.price || 0)) - Number(it.discAmt || 0));
                return `<tr><td class="p-2 font-semibold">${esc(it.name)}</td><td class="p-2"><span class="badge bg-emerald-50 text-emerald-700">${esc(cat)}</span></td><td class="p-2 text-right font-bold">${it.qty}</td><td class="p-2 text-right">${Utils.formatMoney(it.price)}</td><td class="p-2 text-right font-bold">${Utils.formatMoney(net)}</td></tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>
        <div class="flex justify-between items-center pt-2 border-t">
          <div class="text-sm font-extrabold text-blue-700">Grand Total: ${Utils.formatMoney(s.grandTotal || 0)} ${Number(s.dueAmount) > 0 ? `<span class="text-rose-600 text-xs ml-2">(Due: ${Utils.formatMoney(s.dueAmount)})</span>` : ''}</div>
          <div class="flex gap-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Close</button>
            <button type="button" onclick="window.ERP.closeModal(); window.ERP.navigate('sales');" class="btn-primary">Open Sales Module</button>
          </div>
        </div>
      </div>`, 'lg');
  };

  const getDateBounds = () => {
    const todayStr = Utils.today();
    if (biState.period === 'TODAY') return [todayStr, todayStr];
    if (biState.period === 'MONTH') return [`${todayStr.slice(0, 7)}-01`, todayStr];
    if (biState.period === '7' || biState.period === '30' || biState.period === '90') {
      return [Utils.addDays(todayStr, -Number(biState.period)), todayStr];
    }
    if (biState.period.startsWith('FY_')) {
      return getFiscalRange(biState.period.slice(3), 'ALL');
    }
    if (biState.period === 'CUSTOM') {
      return [biState.start, biState.end];
    }
    return ['', ''];
  };

  const sortRows = (rows, key, dir) => {
    const mult = dir === 'asc' ? 1 : -1;
    return rows.slice().sort((a, b) => {
      const va = a[key];
      const vb = b[key];
      if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * mult;
      return String(va ?? '').localeCompare(String(vb ?? '')) * mult;
    });
  };

  const renderBI = () => {
    const [start, end] = getDateBounds();
    const hasItemScope = Boolean(biState.warehouseId || biState.catL1 || biState.productId);

    const itemMatchesScope = (s, i) => {
      if (biState.warehouseId && (i.warehouseId || s.warehouseId) !== biState.warehouseId) return false;
      if (biState.productId && i.productId !== biState.productId) return false;
      if (biState.catL1 && resolveCategory(prodMap.get(i.productId), i).key !== biState.catL1) return false;
      return true;
    };

    const fSales = sales.filter(s => {
      if (start && (s.date < start || s.date > end)) return false;
      if (biState.month && !(s.date || '').startsWith(biState.month)) return false;
      if (biState.employeeId && s.employeeId !== biState.employeeId) return false;
      if (biState.paymentMethod && s.paymentMethod !== biState.paymentMethod) return false;
      if (biState.payStatus === 'DUE' && Number(s.dueAmount || 0) <= 0) return false;
      if (biState.payStatus === 'PAID' && Number(s.dueAmount || 0) > 0) return false;
      if (biState.customerId && s.customerId !== biState.customerId && s.customerName !== biState.customerId) return false;
      if (hasItemScope && !(s.items || []).some(i => itemMatchesScope(s, i))) return false;
      return true;
    });

    const fPurchases = purchases.filter(p => {
      if (start && (p.date < start || p.date > end)) return false;
      if (biState.month && !(p.date || '').startsWith(biState.month)) return false;
      if (biState.warehouseId && p.warehouseId !== biState.warehouseId) return false;
      if (biState.supplierId && p.supplierId !== biState.supplierId && p.supplierName !== biState.supplierId) return false;
      if (biState.productId && !(p.items || []).some(i => i.productId === biState.productId)) return false;
      if (biState.catL1 && !(p.items || []).some(i => resolveCategory(prodMap.get(i.productId), i).key === biState.catL1)) return false;
      return true;
    });

    const fExp = expenses.filter(e => (!start || (e.date >= start && e.date <= end)) && (!biState.month || (e.date || '').startsWith(biState.month)));
    const fRet = returns.filter(r => r.type === 'SALE_RETURN' && (!start || (r.date >= start && r.date <= end)) && (!biState.month || (r.date || '').startsWith(biState.month)));

    // Active Cross-Filter Chips
    const chips = [];
    if (biState.month) chips.push({ k: 'month', lbl: `Month: ${biState.month}` });
    if (biState.paymentMethod) chips.push({ k: 'paymentMethod', lbl: `Payment: ${biState.paymentMethod}` });
    if (biState.payStatus) chips.push({ k: 'payStatus', lbl: `Status: ${biState.payStatus}` });
    if (biState.productId) chips.push({ k: 'productId', lbl: `Product: ${prodMap.get(biState.productId)?.name || biState.productId}` });
    if (biState.customerId) chips.push({ k: 'customerId', lbl: `Customer: ${custMap.get(biState.customerId)?.name || biState.customerId}` });
    if (biState.supplierId) chips.push({ k: 'supplierId', lbl: `Supplier: ${supMap.get(biState.supplierId)?.name || biState.supplierId}` });
    if (biState.catL1) chips.push({ k: 'catL1', lbl: `Category: ${getCategoryNameByKey(biState.catL1)}` });
    if (biState.warehouseId) chips.push({ k: 'warehouseId', lbl: `Branch: ${warehouses.find(w => w.id === biState.warehouseId)?.name || ''}` });

    document.getElementById('bi-chips').innerHTML = chips.length
      ? `<span class="text-slate-300 font-semibold">Active Cross-Filters:</span>` +
        chips.map(c => `<button type="button" data-rm-chip="${c.k}" class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-blue-500 hover:bg-blue-400 text-white font-bold text-[11px] shadow-xs">${esc(c.lbl)} <i class="fa-solid fa-xmark"></i></button>`).join('')
      : `<span class="text-slate-300"><i class="fa-solid fa-wand-magic-sparkles text-amber-300 mr-1"></i>Interactive BI Mode: Click any KPI card, chart bar/slice/scatter dot, or table row below to cross-filter instantly.</span>`;

    document.querySelectorAll('[data-rm-chip]').forEach(b => b.onclick = () => {
      biState[b.dataset.rmChip] = '';
      syncSlicerInputs();
      renderBI();
    });

    // Update small active filter tags on Category & Branch cards
    const catTag = document.getElementById('bi-cat-active-tag');
    if (catTag) {
      if (biState.catL1) { catTag.textContent = getCategoryNameByKey(biState.catL1); catTag.classList.remove('hidden'); }
      else catTag.classList.add('hidden');
    }
    const whTag = document.getElementById('bi-wh-active-tag');
    if (whTag) {
      if (biState.warehouseId) { whTag.textContent = warehouses.find(w => w.id === biState.warehouseId)?.name || 'Filtered'; whTag.classList.remove('hidden'); }
      else whTag.classList.add('hidden');
    }

    // Aggregate Products, Customers, Vouchers, Suppliers & Categories (Scoped to active cross-filters)
    const prodAggMap = {};
    const custAggMap = {};
    const catAggMap = {};
    const voucherRows = [];
    const supAggMap = {};
    const scopedSaleMap = new Map();

    let grossRev = 0;
    let fifoCogs = 0;
    let totalUnits = 0;
    let arDue = 0;

    fSales.forEach(s => {
      const allItems = s.items || [];
      const matchedItems = hasItemScope ? allItems.filter(i => itemMatchesScope(s, i)) : allItems;
      const allNetSum = allItems.reduce((a, i) => a + Math.max(0, (Number(i.qty || 0) * Number(i.price || 0)) - Number(i.discAmt || 0)), 0);
      const matchedNetSum = matchedItems.reduce((a, i) => a + Math.max(0, (Number(i.qty || 0) * Number(i.price || 0)) - Number(i.discAmt || 0)), 0);
      const ratio = !hasItemScope ? 1 : (allNetSum > 0 ? matchedNetSum / allNetSum : (allItems.length ? matchedItems.length / allItems.length : 1));

      const qtySum = matchedItems.reduce((a, i) => a + Number(i.qty || 0), 0);
      const rev = hasItemScope ? Math.round(Number(s.grandTotal || 0) * ratio) : Number(s.grandTotal || 0);
      const cogs = matchedItems.reduce((x, i) => x + Number(i.fifoLineCost ?? (Number(i.cost || 0) * Number(i.qty || 0))), 0);
      const profit = rev - Math.round((Number(s.tax || 0) + Number(s.deliveryFee || 0)) * ratio) - cogs;
      const gm = rev > 0 ? +((profit / rev) * 100).toFixed(1) : 0;
      const due = hasItemScope ? Math.round(Number(s.dueAmount || 0) * ratio) : Number(s.dueAmount || 0);

      scopedSaleMap.set(s.id, { matchedItems, rev, profit, cogs });
      grossRev += rev;
      fifoCogs += cogs;
      totalUnits += qtySum;
      arDue += due;

      voucherRows.push({
        id: s.id,
        invoiceNo: s.invoiceNo || s.id,
        date: s.date || '',
        customerName: s.customerName || 'Walk-in',
        paymentMethod: s.paymentMethod || 'Cash',
        paymentStatus: s.paymentStatus || 'Paid',
        stage: s.orderStage || s.deliveryStatus || 'Delivered',
        basketQty: qtySum,
        lineCount: matchedItems.length,
        rev,
        profit,
        gm,
        due
      });

      const ck = s.customerId || s.customerName || 'Walk-in';
      if (!custAggMap[ck]) {
        const cObj = custMap.get(s.customerId);
        custAggMap[ck] = {
          id: s.customerId || ck,
          name: s.customerName || 'Walk-in',
          tier: cObj?.memberTier || cObj?.priceTier || 'Regular',
          points: Number(cObj?.pointsBalance || 0),
          orders: 0,
          qty: 0,
          rev: 0,
          profit: 0,
          due: 0
        };
      }
      custAggMap[ck].orders += 1;
      custAggMap[ck].qty += qtySum;
      custAggMap[ck].rev += rev;
      custAggMap[ck].profit += profit;
      custAggMap[ck].due += due;

      matchedItems.forEach(i => {
        const pk = i.productId || i.name;
        const pObj = prodMap.get(i.productId);
        const catInfo = resolveCategory(pObj, i);
        const lRev = Math.max(0, (Number(i.qty || 0) * Number(i.price || 0)) - Number(i.discAmt || 0));
        const lCogs = Number(i.fifoLineCost ?? (Number(i.cost || 0) * Number(i.qty || 0)));

        if (!prodAggMap[pk]) {
          prodAggMap[pk] = {
            id: i.productId || pk,
            sku: pObj?.sku || '-',
            name: i.name || pObj?.name || pk,
            category: catInfo.name,
            qty: 0,
            orders: 0,
            rev: 0,
            cogs: 0,
            profit: 0,
            gm: 0,
            atp: getProdAtp(i.productId, biState.warehouseId)
          };
        }
        prodAggMap[pk].qty += Number(i.qty || 0);
        prodAggMap[pk].orders += 1;
        prodAggMap[pk].rev += lRev;
        prodAggMap[pk].cogs += lCogs;
        prodAggMap[pk].profit = prodAggMap[pk].rev - prodAggMap[pk].cogs;
        prodAggMap[pk].gm = prodAggMap[pk].rev > 0 ? +((prodAggMap[pk].profit / prodAggMap[pk].rev) * 100).toFixed(1) : 0;

        if (!catAggMap[catInfo.key]) {
          catAggMap[catInfo.key] = {
            id: catInfo.key,
            name: catInfo.name,
            qty: 0,
            orders: 0,
            rev: 0,
            cogs: 0,
            profit: 0,
            gm: 0
          };
        }
        catAggMap[catInfo.key].qty += Number(i.qty || 0);
        catAggMap[catInfo.key].orders += 1;
        catAggMap[catInfo.key].rev += lRev;
        catAggMap[catInfo.key].cogs += lCogs;
        catAggMap[catInfo.key].profit = catAggMap[catInfo.key].rev - catAggMap[catInfo.key].cogs;
        catAggMap[catInfo.key].gm = catAggMap[catInfo.key].rev > 0 ? +((catAggMap[catInfo.key].profit / catAggMap[catInfo.key].rev) * 100).toFixed(1) : 0;
      });
    });

    const retVal = fRet.reduce((a, r) => a + Number(r.totalAmount || 0), 0);
    const netRev = Math.max(0, grossRev - (hasItemScope ? 0 : retVal));
    const gp = netRev - fifoCogs;
    const gmPct = netRev > 0 ? ((gp / netRev) * 100).toFixed(1) : '0.0';
    const collectionPct = grossRev > 0 ? Math.max(0, Math.min(100, Math.round(((grossRev - arDue) / grossRev) * 100))) : 100;
    const opExp = fExp.reduce((a, e) => a + Number(e.amount || 0), 0);
    const netProfit = gp - opExp;
    const avgBasketVal = fSales.length ? Math.round(grossRev / fSales.length) : 0;
    const avgBasketQty = fSales.length ? (totalUnits / fSales.length).toFixed(1) : '0.0';
    const apDue = fPurchases.reduce((a, p) => a + Number(p.dueAmount || 0), 0);
    const openDels = deliveries.filter(d => d.status !== 'Delivered' && d.status !== 'Failed').length;
    const lowStockCnt = products.filter(p => getProdAtp(p.id, biState.warehouseId) <= Number(p.reorderLevel ?? p.minStock ?? 5)).length;
    const scopedStockVal = products.reduce((sum, p) => {
      if (biState.catL1 && resolveCategory(p).key !== biState.catL1) return sum;
      if (biState.productId && p.id !== biState.productId) return sum;
      const qty = biState.warehouseId
        ? Number(p.stock?.[biState.warehouseId] || 0)
        : warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
      return sum + (qty * Number(p.cost || 0));
    }, 0);

    // Update Hero Live Pulse Badges
    const pulseEl = document.getElementById('bi-hero-pulse');
    if (pulseEl) {
      pulseEl.innerHTML = `
        <span class="px-2 py-0.5 rounded-full bg-white/10 text-blue-200 border border-white/15">Collected: <strong>${collectionPct}%</strong></span>
        ${canMargin() ? `<span class="px-2 py-0.5 rounded-full bg-emerald-500/20 text-emerald-200 border border-emerald-400/30">GM: <strong>${gmPct}%</strong></span>` : ''}
        ${canPnL() ? `<span class="px-2 py-0.5 rounded-full bg-indigo-500/25 text-indigo-200 border border-indigo-400/30">Stock Val: <strong>${Utils.formatMoney(scopedStockVal)}</strong></span>` : ''}
      `;
    }

    document.getElementById('bi-kpis').innerHTML = `
      <div id="kpi-paid" class="kpi-card interactive border-l-4 border-l-blue-600 ${biState.payStatus === 'PAID' ? 'active-filter' : ''}">
        <div class="flex justify-between items-start"><p class="text-[11px] text-slate-500 font-bold">Net Revenue</p><i class="fa-solid fa-sack-dollar text-blue-500"></i></div>
        <p class="text-lg font-extrabold text-slate-900 mt-1">${Utils.formatMoney(netRev)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">${fSales.length} vouchers • Click Paid</p>
      </div>
      <div class="kpi-card border-l-4 border-l-indigo-600">
        <div class="flex justify-between items-start"><p class="text-[11px] text-slate-500 font-bold">Avg Basket Size</p><i class="fa-solid fa-basket-shopping text-indigo-500"></i></div>
        <p class="text-lg font-extrabold text-indigo-700 mt-1">${Utils.formatMoney(avgBasketVal)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">${avgBasketQty} units / voucher</p>
      </div>
      ${canPnL() ? `
        <div class="kpi-card border-l-4 border-l-emerald-600">
          <div class="flex justify-between items-start"><p class="text-[11px] text-slate-500 font-bold">FIFO Net Profit</p><i class="fa-solid fa-arrow-trend-up text-emerald-500"></i></div>
          <p class="text-lg font-extrabold ${netProfit >= 0 ? 'text-emerald-600' : 'text-rose-600'} mt-1">${Utils.formatMoney(netProfit)}</p>
          <p class="text-[10px] text-slate-400 mt-0.5">GP: ${Utils.formatMoney(gp)} (${gmPct}%)</p>
        </div>` : `
        <div class="kpi-card border-l-4 border-l-emerald-600">
          <div class="flex justify-between items-start"><p class="text-[11px] text-slate-500 font-bold">Total Units Sold</p><i class="fa-solid fa-cubes text-emerald-500"></i></div>
          <p class="text-lg font-extrabold text-emerald-600 mt-1">${totalUnits.toLocaleString()}</p>
          <p class="text-[10px] text-slate-400 mt-0.5">Across ${fSales.length} orders</p>
        </div>`}
      <div onclick="window.ERP.navigate('cashbook')" class="kpi-card interactive border-l-4 border-l-teal-600">
        <div class="flex justify-between items-start"><p class="text-[11px] text-slate-500 font-bold">Cash &amp; Bank</p><i class="fa-solid fa-wallet text-teal-500"></i></div>
        <p class="text-lg font-extrabold ${cashBalance >= 0 ? 'text-teal-700' : 'text-rose-600'} mt-1">${Utils.formatMoney(cashBalance)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">Open Cashbook →</p>
      </div>
      <div id="kpi-due" class="kpi-card interactive border-l-4 border-l-amber-500 ${biState.payStatus === 'DUE' ? 'active-filter' : ''}">
        <div class="flex justify-between items-start"><p class="text-[11px] text-slate-500 font-bold">A/R Receivable</p><i class="fa-solid fa-hand-holding-dollar text-amber-500"></i></div>
        <p class="text-lg font-extrabold text-amber-600 mt-1">${Utils.formatMoney(arDue)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">Click to filter Due</p>
      </div>
      <div onclick="window.ERP.navigate('purchases')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-bold">A/P Payable Due</p>
        <p class="text-base font-extrabold text-rose-600 mt-0.5">${Utils.formatMoney(apDue)}</p>
        <p class="text-[10px] text-slate-400">${fPurchases.length} POs in period →</p>
      </div>
      <div onclick="window.ERP.navigate('customers')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-bold">Member Loyalty Pts</p>
        <p class="text-base font-extrabold text-purple-700 mt-0.5">${totalLoyaltyPts.toLocaleString()} pts</p>
        <p class="text-[10px] text-slate-400">Val: ${Utils.formatMoney(totalLoyaltyPts * loyaltyCfg.pointValue)} →</p>
      </div>
      <div onclick="window.ERP.navigate('picklists')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-bold">Open Picklists</p>
        <p class="text-base font-extrabold text-indigo-600 mt-0.5">${openPicklists}</p>
        <p class="text-[10px] text-slate-400">Warehouse queue →</p>
      </div>
      <div onclick="window.ERP.navigate('deliveries')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-bold">Active Deliveries</p>
        <p class="text-base font-extrabold text-blue-600 mt-0.5">${openDels}</p>
        <p class="text-[10px] text-slate-400">In transit / pending →</p>
      </div>
      <div onclick="window.ERP.navigate('stock-list')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-bold">Low ATP / Expiry</p>
        <p class="text-base font-extrabold ${lowStockCnt + expiryAlertCount > 0 ? 'text-rose-600' : 'text-emerald-600'} mt-0.5">${lowStockCnt} <span class="text-xs text-slate-400">/ ${expiryAlertCount} exp</span></p>
        <p class="text-[10px] text-slate-400">Stock Control →</p>
      </div>
    `;
    document.getElementById('kpi-paid').onclick = () => toggleCross('payStatus', 'PAID');
    document.getElementById('kpi-due').onclick = () => toggleCross('payStatus', 'DUE');

    fPurchases.forEach(po => {
      const sk = po.supplierId || po.supplierName || 'Unknown';
      if (!supAggMap[sk]) {
        supAggMap[sk] = {
          id: po.supplierId || sk,
          name: po.supplierName || 'Unknown',
          orders: 0,
          qty: 0,
          rev: 0,
          paid: 0,
          due: 0,
          avgPo: 0,
          status: 'Settled'
        };
      }
      const poTotal = Number(po.grandTotal ?? po.total ?? 0);
      supAggMap[sk].orders += 1;
      supAggMap[sk].qty += (po.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
      supAggMap[sk].rev += poTotal;
      supAggMap[sk].paid += Number(po.paidAmount || 0);
      supAggMap[sk].due += Number(po.dueAmount || 0);
      supAggMap[sk].avgPo = Math.round(supAggMap[sk].rev / supAggMap[sk].orders);
      supAggMap[sk].status = supAggMap[sk].due > 0 ? 'Payable Due' : 'Settled';
    });

    const prodRows = Object.values(prodAggMap);
    const custRows = Object.values(custAggMap).map(c => ({
      ...c,
      basket: c.orders > 0 ? Math.round(c.rev / c.orders) : 0,
      status: c.due > 0 ? 'Has Due' : 'Clear'
    }));
    const supRows = Object.values(supAggMap);
    const catRows = Object.values(catAggMap);

    // ==================== CHARTS (COLUMN, LINE, PIE/DONUT, SCATTER, BAR) ====================
    if (window.Chart) {
      const rate = Number(Utils.activeCurrency?.rate) || 1;
      destroyCharts();

      const pointerHover = (e, els) => {
        if (e?.native?.target) e.native.target.style.cursor = els.length ? 'pointer' : 'default';
      };

      // 1. Combo Column + Line Chart (Monthly Revenue, Profit & Order Count Line)
      const mMap = {};
      fSales.forEach(s => {
        const m = (s.date || '').slice(0, 7) || 'N/A';
        mMap[m] = mMap[m] || { rev: 0, gp: 0, cnt: 0 };
        const sc = scopedSaleMap.get(s.id) || { rev: Number(s.grandTotal || 0), profit: 0 };
        mMap[m].rev += sc.rev;
        mMap[m].gp += sc.profit;
        mMap[m].cnt += 1;
      });
      const mLabels = Object.keys(mMap).sort();
      const comboDatasets = [
        {
          type: 'bar',
          label: 'Revenue',
          data: mLabels.map(l => +(mMap[l].rev / rate).toFixed(2)),
          backgroundColor: mLabels.map(l => l === biState.month ? '#1d4ed8' : 'rgba(37, 99, 235, 0.85)'),
          borderRadius: 6,
          yAxisID: 'y'
        }
      ];
      if (canMargin()) {
        comboDatasets.push({
          type: 'bar',
          label: 'Gross Profit',
          data: mLabels.map(l => +(mMap[l].gp / rate).toFixed(2)),
          backgroundColor: 'rgba(16, 185, 129, 0.85)',
          borderRadius: 6,
          yAxisID: 'y'
        });
      }
      comboDatasets.push({
        type: 'line',
        label: 'Orders (Line)',
        data: mLabels.map(l => mMap[l].cnt),
        borderColor: '#f59e0b',
        backgroundColor: '#f59e0b',
        borderWidth: 2.5,
        pointRadius: 4,
        tension: 0.35,
        yAxisID: 'y1'
      });

      biCharts.combo = new Chart(document.getElementById('bi-ch-combo'), {
        type: 'bar',
        data: { labels: mLabels.length ? mLabels : ['No Data'], datasets: comboDatasets },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          interaction: { mode: 'index', axis: 'x', intersect: false },
          onHover: pointerHover,
          scales: {
            y: { beginAtZero: true, grid: { color: '#f1f5f9' } },
            y1: { beginAtZero: true, position: 'right', grid: { drawOnChartArea: false }, title: { display: true, text: 'Orders', font: { size: 10 } } }
          },
          onClick: (_, els) => { if (els.length && mLabels[els[0].index]) toggleCross('month', mLabels[els[0].index]); }
        }
      });

      // 2. Payment Mix Pie / Doughnut Chart (with % share tooltip)
      const pMap = {};
      fSales.forEach(s => {
        const k = s.paymentMethod || 'Other';
        const sc = scopedSaleMap.get(s.id) || { rev: Number(s.grandTotal || 0) };
        pMap[k] = (pMap[k] || 0) + sc.rev;
      });
      const pLabels = Object.keys(pMap);
      const pTotal = Object.values(pMap).reduce((a, b) => a + b, 0);
      biCharts.pay = new Chart(document.getElementById('bi-ch-pay'), {
        type: biState.payChartMode,
        data: {
          labels: pLabels.length ? pLabels : ['No Data'],
          datasets: [{
            data: pLabels.length ? pLabels.map(l => +(pMap[l] / rate).toFixed(2)) : [1],
            backgroundColor: ['#2563eb', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899', '#06b6d4'],
            borderWidth: 2,
            borderColor: '#ffffff'
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          onHover: pointerHover,
          plugins: {
            legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 11 } } },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  if (!pLabels.length) return 'No Data';
                  const rawBase = pMap[pLabels[ctx.dataIndex]] || 0;
                  const pct = pTotal > 0 ? ((rawBase / pTotal) * 100).toFixed(1) : '0.0';
                  return `${ctx.label}: ${Utils.formatMoney(rawBase)} (${pct}%)`;
                }
              }
            }
          },
          onClick: (_, els) => { if (els.length && pLabels[els[0].index]) toggleCross('paymentMethod', pLabels[els[0].index]); }
        }
      });

      // 3. Interactive Scatter Chart (Products or Customers Matrix)
      const isProdSc = biState.scatterMode === 'products';
      const scSource = (isProdSc ? prodRows : custRows).slice().sort((a, b) => b.rev - a.rev).slice(0, 40);
      const scPoints = scSource.map(item => ({
        x: isProdSc ? item.qty : item.orders,
        y: +(item.rev / rate).toFixed(2),
        id: item.id,
        label: item.name,
        extra: isProdSc ? `GM: ${item.gm}%` : `Basket: ${Utils.formatMoney(item.basket)}`
      }));

      document.getElementById('bi-scatter-sub').textContent = isProdSc
        ? 'Qty Sold (X) vs Revenue (Y) • Click dot to filter product'
        : 'Order Count (X) vs Total Spend (Y) • Click dot to filter customer';

      biCharts.scatter = new Chart(document.getElementById('bi-ch-scatter'), {
        type: 'scatter',
        data: {
          datasets: [{
            label: isProdSc ? 'Products' : 'Customers',
            data: scPoints,
            backgroundColor: scPoints.map(pt =>
              (isProdSc ? biState.productId === pt.id : biState.customerId === pt.id)
                ? '#e11d48'
                : 'rgba(124, 58, 237, 0.72)'
            ),
            pointRadius: 6,
            pointHoverRadius: 9
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          onHover: pointerHover,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  const d = ctx.raw;
                  return `${d.label}: ${isProdSc ? 'Qty ' + d.x : d.x + ' orders'} • Rev ${d.y.toLocaleString()} (${d.extra})`;
                }
              }
            }
          },
          scales: {
            x: { beginAtZero: true, title: { display: true, text: isProdSc ? 'Units Sold' : 'Orders', font: { size: 10 } }, grid: { color: '#f1f5f9' } },
            y: { beginAtZero: true, title: { display: true, text: `Revenue (${Utils.activeCurrency?.code || 'MMK'})`, font: { size: 10 } }, grid: { color: '#f1f5f9' } }
          },
          onClick: (_, els) => {
            if (!els.length) return;
            const pt = scPoints[els[0].index];
            if (pt?.id) toggleCross(isProdSc ? 'productId' : 'customerId', pt.id);
          }
        }
      });

      // 4. Horizontal Bar Chart (Sales by Category — Real Categories + Easy Full-Row Click Cross-Filter)
      const cSorted = catRows.slice().sort((a, b) => b.rev - a.rev).slice(0, 8);
      const cKeys = cSorted.map(c => c.id);
      const cTotalRev = cSorted.reduce((a, c) => a + c.rev, 0);
      biCharts.cat = new Chart(document.getElementById('bi-ch-cat'), {
        type: 'bar',
        data: {
          labels: cSorted.length ? cSorted.map(c => c.name) : ['No Data'],
          datasets: [{
            label: 'Category Sales',
            data: cSorted.length ? cSorted.map(c => +(c.rev / rate).toFixed(2)) : [0],
            backgroundColor: cSorted.map(c => c.id === biState.catL1 ? '#047857' : '#10b981'),
            borderRadius: 6
          }]
        },
        options: {
          indexAxis: 'y',
          responsive: true,
          maintainAspectRatio: false,
          interaction: { mode: 'index', axis: 'y', intersect: false },
          onHover: pointerHover,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  const item = cSorted[ctx.dataIndex];
                  if (!item) return 'No Data';
                  const pct = cTotalRev > 0 ? ((item.rev / cTotalRev) * 100).toFixed(1) : '0.0';
                  return `${item.name}: ${Utils.formatMoney(item.rev)} (${pct}% • ${item.qty} pcs)`;
                }
              }
            }
          },
          onClick: (_, els) => {
            if (els.length && cKeys[els[0].index]) {
              toggleCross('catL1', cKeys[els[0].index]);
            }
          }
        }
      });

      // 5. Column Bar Chart (Sales by Branch / Warehouse — Full-Column Click Cross-Filter)
      const wMap = {};
      warehouses.forEach(w => { wMap[w.id] = 0; });
      fSales.forEach(s => {
        const sc = scopedSaleMap.get(s.id);
        (sc?.matchedItems || s.items || []).forEach(i => {
          const wid = i.warehouseId || s.warehouseId;
          if (wid) wMap[wid] = (wMap[wid] || 0) + Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
        });
      });
      const wKeys = Object.keys(wMap);
      const wTotalRev = Object.values(wMap).reduce((a, b) => a + b, 0);
      biCharts.wh = new Chart(document.getElementById('bi-ch-wh'), {
        type: 'bar',
        data: {
          labels: wKeys.map(k => warehouses.find(w => w.id === k)?.code || warehouses.find(w => w.id === k)?.name || k),
          datasets: [{
            label: 'Branch Sales',
            data: wKeys.map(k => +(wMap[k] / rate).toFixed(2)),
            backgroundColor: wKeys.map(k => k === biState.warehouseId ? '#0284c7' : '#38bdf8'),
            borderRadius: 6
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          interaction: { mode: 'index', axis: 'x', intersect: false },
          onHover: pointerHover,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  const wid = wKeys[ctx.dataIndex];
                  const val = wMap[wid] || 0;
                  const pct = wTotalRev > 0 ? ((val / wTotalRev) * 100).toFixed(1) : '0.0';
                  const fullName = warehouses.find(w => w.id === wid)?.name || ctx.label;
                  return `${fullName}: ${Utils.formatMoney(val)} (${pct}%)`;
                }
              }
            }
          },
          onClick: (_, els) => {
            if (els.length && wKeys[els[0].index]) {
              toggleCross('warehouseId', wKeys[els[0].index]);
            }
          }
        }
      });
    }

    // ==================== INTERACTIVE LEADERBOARD & DETAIL TABLES ====================
    const renderExplorerTable = () => {
      document.querySelectorAll('[data-bi-tab]').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.biTab === biState.activeTab);
      });

      const statusSel = document.getElementById('bi-tbl-status');
      const prevSt = biState.tableStatus;
      let statusOpts = ['<option value="">All Status</option>'];
      if (biState.activeTab === 'vouchers') {
        statusOpts.push('<option value="Paid">Paid</option><option value="Partial">Partial</option><option value="Unpaid">Unpaid</option>');
      } else if (biState.activeTab === 'customers') {
        statusOpts.push('<option value="Has Due">Has Due (A/R)</option><option value="Clear">Clear</option>');
      } else if (biState.activeTab === 'suppliers') {
        statusOpts.push('<option value="Payable Due">Payable Due (A/P)</option><option value="Settled">Settled</option>');
      } else if (biState.activeTab === 'categories') {
        statusOpts.push('<option value="PROF">Profitable (GM &gt; 0)</option>');
      } else {
        statusOpts.push('<option value="LOW">Low ATP (&le;5)</option><option value="OK">In Stock</option>');
      }
      statusSel.innerHTML = statusOpts.join('');
      statusSel.value = [...statusSel.options].some(o => o.value === prevSt) ? prevSt : '';
      biState.tableStatus = statusSel.value;

      const q = biState.tableSearch.trim().toLowerCase();
      let cols = [];
      let rows = [];
      let crossKey = '';

      if (biState.activeTab === 'products') {
        crossKey = 'productId';
        cols = [
          { key: 'name', label: 'Product / SKU' },
          { key: 'category', label: 'Category' },
          { key: 'qty', label: 'Units Sold', num: true },
          { key: 'orders', label: 'Orders', num: true },
          { key: 'rev', label: 'Net Revenue', num: true },
          ...(canMargin() ? [{ key: 'profit', label: 'FIFO Profit', num: true }, { key: 'gm', label: 'GM %', num: true }] : []),
          { key: 'atp', label: 'ATP Stock', num: true }
        ];
        rows = prodRows.filter(r => {
          if (biState.tableStatus === 'LOW' && r.atp > 5) return false;
          if (biState.tableStatus === 'OK' && r.atp <= 5) return false;
          return !q || `${r.name} ${r.sku} ${r.category}`.toLowerCase().includes(q);
        });
      } else if (biState.activeTab === 'customers') {
        crossKey = 'customerId';
        cols = [
          { key: 'name', label: 'Customer Name' },
          { key: 'tier', label: 'Member Tier' },
          { key: 'orders', label: 'Orders', num: true },
          { key: 'qty', label: 'Units', num: true },
          { key: 'basket', label: 'Avg Basket', num: true },
          { key: 'rev', label: 'Total Spend', num: true },
          ...(canMargin() ? [{ key: 'profit', label: 'FIFO Profit', num: true }] : []),
          { key: 'points', label: 'Points Bal', num: true },
          { key: 'due', label: 'A/R Due', num: true }
        ];
        rows = custRows.filter(r => {
          if (biState.tableStatus && r.status !== biState.tableStatus) return false;
          return !q || `${r.name} ${r.tier}`.toLowerCase().includes(q);
        });
      } else if (biState.activeTab === 'vouchers') {
        cols = [
          { key: 'invoiceNo', label: 'Voucher / Invoice' },
          { key: 'date', label: 'Date' },
          { key: 'customerName', label: 'Customer' },
          { key: 'basketQty', label: 'Basket (Qty)', num: true },
          { key: 'rev', label: 'Net Total', num: true },
          ...(canMargin() ? [{ key: 'profit', label: 'FIFO Profit', num: true }, { key: 'gm', label: 'GM %', num: true }] : []),
          { key: 'paymentStatus', label: 'Payment' },
          { key: 'stage', label: 'Pipeline Stage' }
        ];
        rows = voucherRows.filter(r => {
          if (biState.tableStatus && r.paymentStatus !== biState.tableStatus) return false;
          return !q || `${r.invoiceNo} ${r.customerName} ${r.date} ${r.stage} ${r.paymentMethod}`.toLowerCase().includes(q);
        });
      } else if (biState.activeTab === 'categories') {
        crossKey = 'catL1';
        cols = [
          { key: 'name', label: 'Category Name' },
          { key: 'orders', label: 'Line Hits', num: true },
          { key: 'qty', label: 'Units Sold', num: true },
          { key: 'rev', label: 'Net Revenue', num: true },
          ...(canMargin() ? [{ key: 'profit', label: 'FIFO Profit', num: true }, { key: 'gm', label: 'GM %', num: true }] : [])
        ];
        rows = catRows.filter(r => {
          if (biState.tableStatus === 'PROF' && r.profit <= 0) return false;
          return !q || r.name.toLowerCase().includes(q);
        });
      } else {
        crossKey = 'supplierId';
        cols = [
          { key: 'name', label: 'Supplier Name' },
          { key: 'orders', label: 'PO Count', num: true },
          { key: 'qty', label: 'Units Ordered', num: true },
          { key: 'avgPo', label: 'Avg PO Value', num: true },
          { key: 'rev', label: 'Total Spend', num: true },
          { key: 'paid', label: 'Paid', num: true },
          { key: 'due', label: 'A/P Due', num: true }
        ];
        rows = supRows.filter(r => {
          if (biState.tableStatus && r.status !== biState.tableStatus) return false;
          return !q || r.name.toLowerCase().includes(q);
        });
      }

      if (!cols.some(c => c.key === biState.sortBy)) {
        biState.sortBy = 'rev';
        biState.sortDir = 'desc';
      }

      const sorted = sortRows(rows, biState.sortBy, biState.sortDir);
      const sliced = sorted.slice(0, Number(biState.topN) || 10);
      latestTableExport = sliced;

      document.getElementById('bi-tbl-meta').innerHTML = `
        <span>Showing <strong>${sliced.length}</strong> of <strong>${sorted.length}</strong> matching rows • Sorted by <strong class="text-blue-700">${cols.find(c => c.key === biState.sortBy)?.label || biState.sortBy} (${biState.sortDir.toUpperCase()})</strong></span>
        <span class="text-slate-400">${crossKey ? 'Click any row to cross-filter charts above' : 'Click any voucher row to inspect items'}</span>
      `;

      document.getElementById('bi-tbl-head').innerHTML = `
        <tr>
          <th class="p-2.5 w-10 text-center">#</th>
          ${cols.map(c => {
            const isAct = biState.sortBy === c.key;
            const arrow = isAct ? (biState.sortDir === 'asc' ? ' ↑' : ' ↓') : ' ↕';
            return `<th data-bi-sort="${c.key}" class="p-2.5 cursor-pointer select-none hover:text-blue-700 ${c.num ? 'text-right' : ''} ${isAct ? 'text-blue-700 font-extrabold' : ''}">${c.label}<span class="text-[10px] opacity-70">${arrow}</span></th>`;
          }).join('')}
        </tr>`;

      const tbody = document.getElementById('bi-tbl-body');
      tbody.innerHTML = !sliced.length
        ? `<tr><td colspan="${cols.length + 1}" class="p-8 text-center text-slate-400">No matching records in current filter scope.</td></tr>`
        : sliced.map((r, idx) => {
            const isSelected = crossKey && biState[crossKey] === r.id;
            const rankBadge = idx < 3 ? 'bg-amber-100 text-amber-800' : 'bg-slate-100 text-slate-600';

            const renderCell = (c) => {
              const v = r[c.key];
              if (c.key === 'name' && biState.activeTab === 'products') {
                return `<td class="p-2.5"><div class="font-bold text-slate-800">${esc(r.name)}</div><div class="font-mono text-[10px] text-slate-400">${esc(r.sku)}</div></td>`;
              }
              if (c.key === 'invoiceNo') return `<td class="p-2.5 font-mono font-bold text-blue-700">${esc(v)}</td>`;
              if (c.key === 'tier') return `<td class="p-2.5"><span class="badge bg-indigo-100 text-indigo-700">${esc(v)}</span></td>`;
              if (c.key === 'paymentStatus') {
                const cls = v === 'Paid' ? 'bg-emerald-100 text-emerald-700' : v === 'Partial' ? 'bg-amber-100 text-amber-800' : 'bg-rose-100 text-rose-700';
                return `<td class="p-2.5"><span class="badge ${cls}">${esc(v)}</span></td>`;
              }
              if (c.key === 'stage') return `<td class="p-2.5"><span class="badge bg-blue-50 text-blue-700">${esc(v)}</span></td>`;
              if (c.key === 'rev' || c.key === 'basket' || c.key === 'avgPo' || c.key === 'paid') {
                return `<td class="p-2.5 text-right font-bold text-slate-900">${Utils.formatMoney(v)}</td>`;
              }
              if (c.key === 'profit') {
                return `<td class="p-2.5 text-right font-bold ${v >= 0 ? 'text-emerald-600' : 'text-rose-600'}">${Utils.formatMoney(v)}</td>`;
              }
              if (c.key === 'due') {
                return `<td class="p-2.5 text-right font-bold ${v > 0 ? 'text-rose-600' : 'text-emerald-600'}">${Utils.formatMoney(v)}</td>`;
              }
              if (c.key === 'gm') {
                return `<td class="p-2.5 text-right font-bold ${v >= 20 ? 'text-emerald-700' : 'text-amber-700'}">${v}%</td>`;
              }
              if (c.key === 'points') return `<td class="p-2.5 text-right font-bold text-indigo-700">${Number(v || 0).toLocaleString()}</td>`;
              if (c.key === 'atp') return `<td class="p-2.5 text-right font-bold ${v <= 5 ? 'text-rose-600' : 'text-emerald-700'}">${v}</td>`;
              if (c.num) return `<td class="p-2.5 text-right font-semibold">${Number(v || 0).toLocaleString()}</td>`;
              return `<td class="p-2.5 text-slate-700 font-semibold">${esc(v)}</td>`;
            };

            return `
              <tr data-bi-row="${esc(r.id)}" class="clickable-row ${isSelected ? 'bg-blue-50 ring-1 ring-inset ring-blue-300' : ''}">
                <td class="p-2.5 text-center"><span class="badge ${rankBadge}">${idx + 1}</span></td>
                ${cols.map(renderCell).join('')}
              </tr>`;
          }).join('');

      document.querySelectorAll('[data-bi-sort]').forEach(th => {
        th.onclick = () => {
          const k = th.dataset.biSort;
          if (biState.sortBy === k) biState.sortDir = biState.sortDir === 'asc' ? 'desc' : 'asc';
          else { biState.sortBy = k; biState.sortDir = 'desc'; }
          renderExplorerTable();
        };
      });

      tbody.querySelectorAll('[data-bi-row]').forEach(tr => {
        tr.onclick = () => {
          if (biState.activeTab === 'vouchers') {
            openVoucherQuickModal(tr.dataset.biRow);
          } else if (crossKey) {
            toggleCross(crossKey, tr.dataset.biRow);
          }
        };
      });
    };

    renderExplorerTable();
  };

  // Wire Controls
  document.getElementById('bi-per').onchange = (e) => {
    biState.period = e.target.value;
    document.getElementById('bi-cust-dates').classList.toggle('hidden', biState.period !== 'CUSTOM');
    renderBI();
  };
  document.getElementById('bi-st').onchange = (e) => { biState.start = e.target.value; renderBI(); };
  document.getElementById('bi-en').onchange = (e) => { biState.end = e.target.value; renderBI(); };
  document.getElementById('bi-wh').onchange = (e) => { biState.warehouseId = e.target.value; renderBI(); };
  document.getElementById('bi-cat').onchange = (e) => { biState.catL1 = e.target.value; renderBI(); };
  document.getElementById('bi-emp').onchange = (e) => { biState.employeeId = e.target.value; renderBI(); };
  document.getElementById('bi-sup').onchange = (e) => { biState.supplierId = e.target.value; renderBI(); };

  document.getElementById('bi-sc-prod').onclick = () => {
    biState.scatterMode = 'products';
    document.getElementById('bi-sc-prod').className = 'px-2 py-0.5 rounded font-bold bg-white shadow-xs text-purple-700';
    document.getElementById('bi-sc-cust').className = 'px-2 py-0.5 rounded font-semibold text-slate-500';
    renderBI();
  };
  document.getElementById('bi-sc-cust').onclick = () => {
    biState.scatterMode = 'customers';
    document.getElementById('bi-sc-cust').className = 'px-2 py-0.5 rounded font-bold bg-white shadow-xs text-purple-700';
    document.getElementById('bi-sc-prod').className = 'px-2 py-0.5 rounded font-semibold text-slate-500';
    renderBI();
  };

  document.getElementById('bi-pie-doughnut').onclick = () => {
    biState.payChartMode = 'doughnut';
    document.getElementById('bi-pie-doughnut').className = 'px-2 py-0.5 rounded font-bold bg-white shadow-xs text-blue-700';
    document.getElementById('bi-pie-solid').className = 'px-2 py-0.5 rounded font-semibold text-slate-500';
    renderBI();
  };
  document.getElementById('bi-pie-solid').onclick = () => {
    biState.payChartMode = 'pie';
    document.getElementById('bi-pie-solid').className = 'px-2 py-0.5 rounded font-bold bg-white shadow-xs text-blue-700';
    document.getElementById('bi-pie-doughnut').className = 'px-2 py-0.5 rounded font-semibold text-slate-500';
    renderBI();
  };

  document.querySelectorAll('[data-bi-tab]').forEach(btn => {
    btn.onclick = () => {
      biState.activeTab = btn.dataset.biTab;
      biState.tableStatus = '';
      biState.sortBy = 'rev';
      biState.sortDir = 'desc';
      renderBI();
    };
  });
  document.getElementById('bi-top-n').onchange = (e) => { biState.topN = Number(e.target.value) || 10; renderBI(); };
  document.getElementById('bi-tbl-status').onchange = (e) => { biState.tableStatus = e.target.value; renderBI(); };
  document.getElementById('bi-tbl-search').oninput = (e) => { biState.tableSearch = e.target.value; renderBI(); };
  document.getElementById('bi-tbl-export').onclick = () => {
    ExcelTool.exportJSON(latestTableExport, `BI_Top_${biState.activeTab}_${Utils.today()}.xlsx`, biState.activeTab);
  };

  document.getElementById('bi-reset').onclick = () => {
    Object.assign(biState, {
      period: 'ALL', warehouseId: '', catL1: '', employeeId: '', supplierId: '',
      paymentMethod: '', month: '', payStatus: '', productId: '', customerId: '',
      tableSearch: '', tableStatus: ''
    });
    syncSlicerInputs();
    const searchEl = document.getElementById('bi-tbl-search');
    if (searchEl) searchEl.value = '';
    document.getElementById('bi-per').value = 'ALL';
    document.getElementById('bi-cust-dates').classList.add('hidden');
    renderBI();
  };

  renderBI();
}
// === END OF dashboard.js ===
