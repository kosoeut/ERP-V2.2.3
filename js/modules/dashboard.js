import { DB } from '../core/db.js';
import { BranchGuard } from '../core/branch-guard.js';
import { StockControl } from '../core/stock-control.js';
import { Utils } from '../core/utils.js';
import { i18n } from '../core/i18n.js';

const canMargin = () => window.ERP?.canViewMargin ? window.ERP.canViewMargin() : false;

export async function renderDashboard(container) {
  const [allSales, allPurchases, products, allWarehouses, expenses, customers] = await Promise.all([
    DB.getAll('sales').catch(() => []),
    DB.getAll('purchases').catch(() => []),
    DB.getAll('products').catch(() => []),
    DB.getAll('warehouses').catch(() => []),
    DB.getAll('expenses').catch(() => []),
    DB.getAll('customers').catch(() => [])
  ]);

  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const sales = BranchGuard.filterRecords(allSales).filter(s => s.orderStage !== 'Cancelled');
  const purchases = BranchGuard.filterRecords(allPurchases);

  const prodMap = {};
  products.forEach(p => { prodMap[p.id] = p; });
  const whMap = {};
  allWarehouses.forEach(w => { whMap[w.id] = w.name; });

  // Interactive Cross-Filter State
  const filters = {
    fromDate: '',
    toDate: Utils.today(),
    warehouseId: '',
    category: '',
    productId: '',
    productName: '',
    month: ''
  };

  const charts = {};
  const destroyCharts = () => {
    Object.values(charts).forEach(ch => { try { ch?.destroy?.(); } catch (_) {} });
    for (const k of Object.keys(charts)) delete charts[k];
  };

  container.innerHTML = `
    <!-- Top Filter & Active Cross-Filter Bar -->
    <div class="card p-3.5 mb-4 space-y-2.5">
      <div class="flex flex-wrap items-end justify-between gap-2.5">
        <div class="flex flex-wrap items-end gap-2">
          <div>
            <label class="text-[11px] font-semibold text-slate-500 block mb-0.5">From Date</label>
            <input id="bi-from" type="date" class="input-field text-xs py-1.5 w-36" value="${filters.fromDate}" />
          </div>
          <div>
            <label class="text-[11px] font-semibold text-slate-500 block mb-0.5">To Date</label>
            <input id="bi-to" type="date" class="input-field text-xs py-1.5 w-36" value="${filters.toDate}" />
          </div>
          <div>
            <label class="text-[11px] font-semibold text-slate-500 block mb-0.5">Location / Warehouse</label>
            <select id="bi-wh" class="input-field text-xs py-1.5 w-40">
              <option value="">All Locations</option>
              ${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}
            </select>
          </div>
        </div>
        <button type="button" id="bi-reset-all" class="btn-secondary text-xs py-1.5 px-3">
          <i class="fa-solid fa-rotate-left text-blue-600"></i> Reset All Filters
        </button>
      </div>

      <!-- Active Drill-Down Filter Chips -->
      <div id="bi-active-chips" class="hidden flex-wrap items-center gap-1.5 pt-2 border-t border-slate-100 text-xs"></div>
    </div>

    <!-- Dynamic KPI Strip -->
    <div id="bi-kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <!-- Interactive Charts Grid -->
    <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 mb-4">
      <div class="card p-4">
        <div class="flex justify-between items-start mb-2">
          <div>
            <h3 class="font-bold text-sm text-slate-800"><i class="fa-solid fa-bars-staggered text-emerald-600 mr-1.5"></i>Sales by Category</h3>
            <p class="text-[11px] text-slate-400">Click any bar to cross-filter entire dashboard</p>
          </div>
          <span id="bi-cat-badge" class="hidden badge bg-emerald-100 text-emerald-800 font-bold"></span>
        </div>
        <div class="h-60 relative"><canvas id="ch-bi-cat"></canvas></div>
      </div>

      <div class="card p-4">
        <div class="flex justify-between items-start mb-2">
          <div>
            <h3 class="font-bold text-sm text-slate-800"><i class="fa-solid fa-chart-line text-blue-600 mr-1.5"></i>Monthly Sales Trend</h3>
            <p class="text-[11px] text-slate-400">Click a month bar to drill down</p>
          </div>
          <span id="bi-mon-badge" class="hidden badge bg-blue-100 text-blue-800 font-bold"></span>
        </div>
        <div class="h-60 relative"><canvas id="ch-bi-month"></canvas></div>
      </div>

      <div class="card p-4">
        <div class="flex justify-between items-start mb-2">
          <div>
            <h3 class="font-bold text-sm text-slate-800"><i class="fa-solid fa-trophy text-amber-500 mr-1.5"></i>Top Selling Products</h3>
            <p class="text-[11px] text-slate-400">Click product bar to inspect orders</p>
          </div>
          <span id="bi-prod-badge" class="hidden badge bg-amber-100 text-amber-800 font-bold"></span>
        </div>
        <div class="h-60 relative"><canvas id="ch-bi-prod"></canvas></div>
      </div>

      <div class="card p-4">
        <div class="flex justify-between items-start mb-2">
          <div>
            <h3 class="font-bold text-sm text-slate-800"><i class="fa-solid fa-warehouse text-indigo-600 mr-1.5"></i>Sales by Location / Warehouse</h3>
            <p class="text-[11px] text-slate-400">Click location bar to filter branch</p>
          </div>
          <span id="bi-wh-badge" class="hidden badge bg-indigo-100 text-indigo-800 font-bold"></span>
        </div>
        <div class="h-60 relative"><canvas id="ch-bi-wh"></canvas></div>
      </div>
    </div>

    <!-- Filtered Orders & Item Breakdown Table -->
    <div class="card overflow-hidden">
      <div class="px-4 py-3 bg-slate-50 border-b flex flex-wrap justify-between items-center gap-2">
        <div class="font-bold text-xs text-slate-700" id="bi-tbl-title">Matching Sales Breakdown</div>
        <div class="text-[11px] text-slate-500" id="bi-tbl-count"></div>
      </div>
      <div class="overflow-x-auto max-h-80">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50/80 border-b text-slate-600 sticky top-0">
            <tr>
              <th class="p-2.5">Date / Invoice</th>
              <th class="p-2.5">Customer</th>
              <th class="p-2.5">Matched Items &amp; Category</th>
              <th class="p-2.5">Location</th>
              <th class="p-2.5 text-right">Qty</th>
              <th class="p-2.5 text-right">Net Sales</th>
            </tr>
          </thead>
          <tbody id="bi-tbody" class="divide-y"></tbody>
        </table>
      </div>
    </div>
  `;

  const getItemCategory = (item) => {
    const p = prodMap[item.productId];
    const cat = String(p?.category || item.category || '').trim();
    return cat || 'Uncategorized';
  };

  const renderAll = () => {
    destroyCharts();

    // Build flattened line records enriched with current Product Master category
    const allLines = [];
    sales.forEach(s => {
      if (filters.fromDate && s.date < filters.fromDate) return;
      if (filters.toDate && s.date > filters.toDate) return;
      const monthKey = String(s.date || '').slice(0, 7);
      if (filters.month && monthKey !== filters.month) return;

      const orderSub = Number(s.subtotal || 0);
      const orderNetFactor = orderSub > 0
        ? Math.max(0, (Number(s.grandTotal || 0) - Number(s.tax || 0) - Number(s.deliveryFee || 0)) / orderSub)
        : 1;

      (s.items || []).forEach(it => {
        const whId = String(it.warehouseId || s.warehouseId || '');
        if (filters.warehouseId && whId !== String(filters.warehouseId)) return;

        const cat = getItemCategory(it);
        if (filters.category && cat !== filters.category) return;
        if (filters.productId && it.productId !== filters.productId) return;

        const qty = Number(it.qty || 0);
        const rawNet = Math.max(0, (qty * Number(it.price || 0)) - Number(it.discAmt || 0));
        const netRev = Math.round(rawNet * orderNetFactor);
        const cogs = Number(it.fifoLineCost || (qty * Number(it.cost || prodMap[it.productId]?.cost || 0)));

        allLines.push({
          saleId: s.id,
          invoiceNo: s.invoiceNo,
          date: s.date,
          monthKey,
          customerName: s.customerName || 'Walk-in',
          productId: it.productId,
          productName: prodMap[it.productId]?.name || it.name || 'Item',
          sku: prodMap[it.productId]?.sku || it.sku || '',
          category: cat,
          warehouseId: whId,
          warehouseName: whMap[whId] || it.warehouseName || whId || '-',
          qty,
          netRev,
          cogs
        });
      });
    });

    // Render Active Filter Chips
    const chipWrap = document.getElementById('bi-active-chips');
    const chips = [];
    if (filters.category) chips.push({ key: 'category', label: `Category: ${filters.category}`, cls: 'bg-emerald-100 text-emerald-800 border-emerald-300' });
    if (filters.month) chips.push({ key: 'month', label: `Month: ${filters.month}`, cls: 'bg-blue-100 text-blue-800 border-blue-300' });
    if (filters.productId) chips.push({ key: 'productId', label: `Product: ${filters.productName}`, cls: 'bg-amber-100 text-amber-800 border-amber-300' });
    if (filters.warehouseId) chips.push({ key: 'warehouseId', label: `Location: ${whMap[filters.warehouseId] || filters.warehouseId}`, cls: 'bg-indigo-100 text-indigo-800 border-indigo-300' });

    if (chips.length) {
      chipWrap.classList.remove('hidden');
      chipWrap.classList.add('flex');
      chipWrap.innerHTML = `<span class="font-bold text-slate-500 mr-1"><i class="fa-solid fa-filter text-blue-600 mr-1"></i>Active Filters:</span>` +
        chips.map(c => `
          <button type="button" data-clr-flt="${c.key}" class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full border font-bold text-[11px] ${c.cls}">
            <span>${c.label}</span>
            <i class="fa-solid fa-xmark"></i>
          </button>`).join('');
      chipWrap.querySelectorAll('[data-clr-flt]').forEach(btn => {
        btn.onclick = () => {
          const k = btn.dataset.clrFlt;
          filters[k] = '';
          if (k === 'productId') filters.productName = '';
          if (k === 'warehouseId') document.getElementById('bi-wh').value = '';
          renderAll();
        };
      });
    } else {
      chipWrap.classList.add('hidden');
      chipWrap.classList.remove('flex');
    }

    // Update section filter badges
    const setBadge = (id, text) => {
      const el = document.getElementById(id);
      if (!el) return;
      if (text) { el.textContent = text; el.classList.remove('hidden'); }
      else el.classList.add('hidden');
    };
    setBadge('bi-cat-badge', filters.category ? `Filtered: ${filters.category}` : '');
    setBadge('bi-mon-badge', filters.month ? `Filtered: ${filters.month}` : '');
    setBadge('bi-prod-badge', filters.productId ? `Filtered: ${filters.productName}` : '');
    setBadge('bi-wh-badge', filters.warehouseId ? `Filtered: ${whMap[filters.warehouseId]}` : '');

    // KPIs from filtered dataset
    const totalRev = allLines.reduce((a, x) => a + x.netRev, 0);
    const totalUnits = allLines.reduce((a, x) => a + x.qty, 0);
    const totalCogs = allLines.reduce((a, x) => a + x.cogs, 0);
    const gp = totalRev - totalCogs;
    const gmPct = totalRev > 0 ? ((gp / totalRev) * 100).toFixed(1) : '0.0';
    const orderCount = new Set(allLines.map(x => x.saleId)).size;

    const totalStockVal = products.reduce((sum, p) => {
      if (filters.category && (String(p.category || '').trim() || 'Uncategorized') !== filters.category) return sum;
      if (filters.productId && p.id !== filters.productId) return sum;
      const units = filters.warehouseId
        ? Number(p.stock?.[filters.warehouseId] || 0)
        : warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
      return sum + (units * Number(p.cost || 0));
    }, 0);

    document.getElementById('bi-kpis').innerHTML = `
      <div class="kpi-card border-l-4 border-l-blue-600">
        <p class="text-xs text-slate-500">Filtered Net Sales</p>
        <p class="text-xl font-extrabold text-blue-700 mt-0.5">${Utils.formatMoney(totalRev)}</p>
        <p class="text-[11px] text-slate-400">${orderCount} order(s) • ${totalUnits.toLocaleString()} units</p>
      </div>
      ${canMargin() ? `
        <div class="kpi-card border-l-4 border-l-emerald-600">
          <p class="text-xs text-slate-500">Gross Profit (FIFO)</p>
          <p class="text-xl font-extrabold text-emerald-700 mt-0.5">${Utils.formatMoney(gp)}</p>
          <p class="text-[11px] font-bold text-emerald-600">Margin: ${gmPct}%</p>
        </div>` : `
        <div class="kpi-card border-l-4 border-l-emerald-600">
          <p class="text-xs text-slate-500">Units Sold</p>
          <p class="text-xl font-extrabold text-emerald-700 mt-0.5">${totalUnits.toLocaleString()}</p>
          <p class="text-[11px] text-slate-400">Across ${orderCount} invoice(s)</p>
        </div>`}
      <div class="kpi-card border-l-4 border-l-indigo-600">
        <p class="text-xs text-slate-500">Matching Stock Value</p>
        <p class="text-xl font-extrabold text-indigo-700 mt-0.5">${Utils.formatMoney(totalStockVal)}</p>
        <p class="text-[11px] text-slate-400">${filters.warehouseId ? whMap[filters.warehouseId] : 'All Locations'}</p>
      </div>
      <div class="kpi-card border-l-4 border-l-amber-500">
        <p class="text-xs text-slate-500">Total A/R Due</p>
        <p class="text-xl font-extrabold text-amber-700 mt-0.5">${Utils.formatMoney(sales.reduce((a, s) => a + Number(s.dueAmount || 0), 0))}</p>
        <p class="text-[11px] text-slate-400">${customers.length} customers</p>
      </div>
    `;

    // Aggregations for Charts
    const byCat = {}, byMonth = {}, byProd = {}, byWh = {};
    allLines.forEach(x => {
      byCat[x.category] = (byCat[x.category] || 0) + x.netRev;
      byMonth[x.monthKey] = (byMonth[x.monthKey] || 0) + x.netRev;
      const pKey = `${x.productId}::${x.productName}`;
      byProd[pKey] = (byProd[pKey] || 0) + x.netRev;
      const wKey = `${x.warehouseId}::${x.warehouseName}`;
      byWh[wKey] = (byWh[wKey] || 0) + x.netRev;
    });

    const catEntries = Object.entries(byCat).sort((a, b) => b[1] - a[1]);
    const monEntries = Object.entries(byMonth).sort((a, b) => a[0].localeCompare(b[0]));
    const prodEntries = Object.entries(byProd).sort((a, b) => b[1] - a[1]).slice(0, 8);
    const whEntries = Object.entries(byWh).sort((a, b) => b[1] - a[1]);

    const mountBarChart = (canvasId, chartKey, labels, values, activeLabel, colorHex, onBarClick) => {
      const canvas = document.getElementById(canvasId);
      if (!canvas) return;
      if (!window.Chart) {
        canvas.parentElement.innerHTML = `<div class="p-4 text-center text-xs text-slate-400">Chart.js library not loaded.</div>`;
        return;
      }
      charts[chartKey] = new window.Chart(canvas, {
        type: 'bar',
        data: {
          labels,
          datasets: [{
            data: values,
            backgroundColor: labels.map(lbl => (!activeLabel || activeLabel === lbl) ? colorHex : `${colorHex}40`),
            borderRadius: 6
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          indexAxis: chartKey === 'cat' || chartKey === 'prod' ? 'y' : 'x',
          plugins: {
            legend: { display: false },
            tooltip: { callbacks: { label: (ctx) => Utils.formatMoney(ctx.raw) } }
          },
          onHover: (evt, els) => {
            if (evt?.native?.target) evt.native.target.style.cursor = els.length ? 'pointer' : 'default';
          },
          onClick: (_evt, els) => {
            if (!els.length) return;
            const idx = els[0].index;
            onBarClick(idx, labels[idx]);
          }
        }
      });
    };

    // 1. Sales by Category (Toggle cross-filter on click)
    mountBarChart(
      'ch-bi-cat', 'cat',
      catEntries.map(e => e[0]),
      catEntries.map(e => e[1]),
      filters.category,
      '#10b981',
      (_idx, label) => {
        filters.category = filters.category === label ? '' : label;
        renderAll();
      }
    );

    // 2. Monthly Sales Trend
    mountBarChart(
      'ch-bi-month', 'month',
      monEntries.map(e => e[0]),
      monEntries.map(e => e[1]),
      filters.month,
      '#2563eb',
      (_idx, label) => {
        filters.month = filters.month === label ? '' : label;
        renderAll();
      }
    );

    // 3. Top Selling Products
    mountBarChart(
      'ch-bi-prod', 'prod',
      prodEntries.map(e => e[0].split('::')[1]),
      prodEntries.map(e => e[1]),
      filters.productName,
      '#f59e0b',
      (idx) => {
        const [pId, pName] = prodEntries[idx][0].split('::');
        if (filters.productId === pId) {
          filters.productId = '';
          filters.productName = '';
        } else {
          filters.productId = pId;
          filters.productName = pName;
        }
        renderAll();
      }
    );

    // 4. Sales by Location
    mountBarChart(
      'ch-bi-wh', 'wh',
      whEntries.map(e => e[0].split('::')[1]),
      whEntries.map(e => e[1]),
      filters.warehouseId ? whMap[filters.warehouseId] : '',
      '#6366f1',
      (idx) => {
        const [wId] = whEntries[idx][0].split('::');
        filters.warehouseId = filters.warehouseId === wId ? '' : wId;
        document.getElementById('bi-wh').value = filters.warehouseId;
        renderAll();
      }
    );

    // Filtered Breakdown Table
    document.getElementById('bi-tbl-count').textContent = `${allLines.length} line item(s) • Total: ${Utils.formatMoney(totalRev)}`;
    const tbody = document.getElementById('bi-tbody');
    tbody.innerHTML = !allLines.length
      ? `<tr><td colspan="6" class="p-8 text-center text-slate-400">No sales records match the active BI filters.</td></tr>`
      : allLines.slice().reverse().slice(0, 100).map(x => `
          <tr class="hover:bg-slate-50">
            <td class="p-2.5"><div class="font-mono font-bold text-slate-800">${x.invoiceNo}</div><div class="text-[10px] text-slate-400">${x.date}</div></td>
            <td class="p-2.5 font-semibold">${x.customerName}</td>
            <td class="p-2.5">
              <div class="font-semibold text-slate-800">${x.productName}</div>
              <span class="badge bg-emerald-50 text-emerald-700 text-[10px]">${x.category}</span>
            </td>
            <td class="p-2.5 text-slate-600">${x.warehouseName}</td>
            <td class="p-2.5 text-right font-bold">${x.qty}</td>
            <td class="p-2.5 text-right font-extrabold text-blue-700">${Utils.formatMoney(x.netRev)}</td>
          </tr>`).join('');
  };

  document.getElementById('bi-from').onchange = (e) => { filters.fromDate = e.target.value; renderAll(); };
  document.getElementById('bi-to').onchange = (e) => { filters.toDate = e.target.value; renderAll(); };
  document.getElementById('bi-wh').onchange = (e) => { filters.warehouseId = e.target.value; renderAll(); };
  document.getElementById('bi-reset-all').onclick = () => {
    filters.fromDate = '';
    filters.toDate = Utils.today();
    filters.warehouseId = '';
    filters.category = '';
    filters.productId = '';
    filters.productName = '';
    filters.month = '';
    document.getElementById('bi-from').value = '';
    document.getElementById('bi-to').value = filters.toDate;
    document.getElementById('bi-wh').value = '';
    renderAll();
  };

  renderAll();
}
// === END OF dashboard.js ===
