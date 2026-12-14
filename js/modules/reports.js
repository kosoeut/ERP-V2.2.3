import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { StockControl } from '../core/stock-control.js';
import { LoyaltyEngine } from '../core/loyalty-engine.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';

export { renderDashboard } from './dashboard.js';

const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;
const canPnL = () => window.ERP?.canViewPnL ? window.ERP.canViewPnL() : false;
const canMargin = () => window.ERP?.canViewMargin ? window.ERP.canViewMargin() : false;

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

/* =========================================================
   ENTERPRISE REPORT CENTER (22 REPORTS — LIVE + EXCEL + PRINT/PDF)
   ========================================================= */
export async function renderReports(container) {
  const [
    sales, purchases, products, warehouses, categories, employees,
    returns, expenses, deliveries, payments, consignments, productions,
    pointsLedger, customers, fifoVal, settingsList
  ] = await Promise.all([
    DB.getAll('sales'), DB.getAll('purchases'), DB.getAll('products'), DB.getAll('warehouses'),
    DB.getAll('productCategories'), DB.getAll('employees'), DB.getAll('returns'), DB.getAll('expenses'),
    DB.getAll('deliveries'), DB.getAll('payments'), DB.getAll('consignments'), DB.getAll('productions'),
    DB.getAll('pointsLedger').catch(() => []), DB.getAll('customers').catch(() => []),
    FIFO.getValuationReport(), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const loyaltyCfg = LoyaltyEngine.getConfig(settings);
  const invMatrix = StockControl.buildInventoryMatrix(products, sales, purchases, warehouses);
  const now = new Date();
  const defaultFY = now.getMonth() >= 3 ? now.getFullYear() : now.getFullYear() - 1;
  const defaultStart = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-01`;

  const REPORT_CATALOG = [
    ...(canPnL() ? [{ id: 'PNL', grp: 'Financial', name: '1. Profit & Loss Statement (FIFO COGS)' }] : []),
    { id: 'SALES_REG', grp: 'Sales', name: '2. Detailed Sales Register & Tax Summary' },
    { id: 'SALES_CUST', grp: 'Sales', name: '3. Sales by Customer & Lifetime Value' },
    { id: 'SALES_PROD', grp: 'Sales', name: '4. Sales by Product (Qty, Rev' + (canMargin() ? ', FIFO GP/GM)' : ')') },
    { id: 'SALES_CAT', grp: 'Sales', name: '5. Sales by 3-Layer Category' },
    { id: 'DISCOUNTS', grp: 'Sales', name: '6. Line, Voucher, Promo & Points Discounts' },
    { id: 'PUR_REG', grp: 'Purchasing', name: '7. Purchase Orders & Supplier Spend' },
    { id: 'PUR_SUP', grp: 'Purchasing', name: '8. Purchases Grouped by Supplier' },
    { id: 'FIFO_VAL', grp: 'Inventory', name: '9. Full FIFO Inventory Valuation' },
    { id: 'FIFO_BATCH', grp: 'Inventory', name: '10. Active FIFO Cost Batches / Layers' },
    { id: 'LOW_STOCK', grp: 'Inventory', name: '11. Multi-Warehouse Stock & Reorder Alerts' },
    { id: 'AR_AGING', grp: 'Accounts', name: '12. Accounts Receivable (A/R) Aging' },
    { id: 'AP_AGING', grp: 'Accounts', name: '13. Accounts Payable (A/P) Aging' },
    { id: 'CASHFLOW', grp: 'Accounts', name: '14. Cashbook & Cashflow by Method' },
    { id: 'EXP_CAT', grp: 'Accounts', name: '15. Operating Expenses by Category' },
    { id: 'COMMISSION', grp: 'Operations', name: '16. Employee Sales & Commission Payable' },
    { id: 'DELIVERY', grp: 'Operations', name: '17. Delivery, Waybill & POD Performance' },
    { id: 'RETURNS', grp: 'Operations', name: '18. Sales & Purchase Returns (CN / DN)' },
    { id: 'CONSIGN', grp: 'Operations', name: '19. Consignment In/Out & Settlements' },
    { id: 'BOM_PROD', grp: 'Operations', name: '20. BOM Work Orders & Production Log' },
    { id: 'STOCK_CTRL', grp: 'Inventory', name: '21. Stock Control (On-Hand / Reserved / ATP / Incoming)' },
    { id: 'LOYALTY_PTS', grp: 'Membership', name: '22. Loyalty Points & Member Ledger' }
  ];

  container.innerHTML = `
    <div class="card p-4 mb-4 space-y-3">
      <div class="flex flex-wrap gap-2.5 items-end justify-between">
        <div class="flex flex-wrap gap-2.5 items-end">
          <div><label class="text-[11px] font-semibold block mb-1">Report Type (${REPORT_CATALOG.length} Reports)</label>
            <select id="rc-type" class="input-field text-xs w-72 font-semibold text-blue-800">
              ${REPORT_CATALOG.map(r => `<option value="${r.id}">[${r.grp}] ${r.name}</option>`).join('')}
            </select>
          </div>
          <div><label class="text-[11px] font-semibold block mb-1">Period / Fiscal Year</label>
            <select id="rc-fy" class="input-field text-xs w-40">
              <option value="ALL_TIME">All Time</option>
              <option value="${defaultFY}" selected>FY ${defaultFY}-${defaultFY + 1}</option>
              <option value="${defaultFY - 1}">FY ${defaultFY - 1}-${defaultFY}</option>
              <option value="CUSTOM">Custom Date Range</option>
            </select>
          </div>
          <div id="rc-q-wrap"><label class="text-[11px] font-semibold block mb-1">Quarter</label>
            <select id="rc-q" class="input-field text-xs w-28">
              <option value="ALL">Full Year</option><option value="Q1">Q1</option><option value="Q2">Q2</option><option value="Q3">Q3</option><option value="Q4">Q4</option>
            </select>
          </div>
          <div id="rc-cust-wrap" class="hidden flex gap-2">
            <div><label class="text-[11px] font-semibold block mb-1">Start</label><input id="rc-st" type="date" class="input-field text-xs w-32" value="${defaultStart}"></div>
            <div><label class="text-[11px] font-semibold block mb-1">End</label><input id="rc-en" type="date" class="input-field text-xs w-32" value="${Utils.today()}"></div>
          </div>
          <div><label class="text-[11px] font-semibold block mb-1">Warehouse</label>
            <select id="rc-wh" class="input-field text-xs w-36"><option value="">All Locations</option>${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}</select>
          </div>
        </div>

        <div class="flex flex-wrap gap-1.5">
          <button id="rc-print" class="btn-primary text-xs bg-slate-800 hover:bg-slate-900"><i class="fa-solid fa-print"></i> Print / Save PDF (A4)</button>
          <button id="rc-excel" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Excel</button>
          <button id="rc-pack" class="btn-secondary text-xs"><i class="fa-solid fa-layer-group text-purple-600"></i> All-in-One Pack</button>
        </div>
      </div>
    </div>

    <div class="card p-4">
      <div class="flex flex-wrap justify-between items-center gap-2 mb-3 pb-2 border-b">
        <div>
          <h3 id="rc-title" class="font-extrabold text-base text-slate-800">Report Preview</h3>
          <p id="rc-sub" class="text-xs text-slate-500"></p>
        </div>
        <div id="rc-summary-badge" class="text-sm font-extrabold text-blue-700"></div>
      </div>
      <div id="rc-table-wrap" class="overflow-x-auto"></div>
    </div>
  `;

  const prodMap = new Map(products.map(p => [p.id, p]));
  const daysOverdue = (dueStr) => Math.max(0, Math.floor((new Date(Utils.today()) - new Date(dueStr || Utils.today())) / 86400000));
  const agingBucket = (d) => d === 0 ? 'Current' : d <= 30 ? '1-30 Days' : d <= 60 ? '31-60 Days' : '60+ Days';

  let currentReport = { title: '', sub: '', cols: [], rows: [], rawExcel: [], totalsHTML: '' };

  const buildReportData = (typeId, start, end, whId) => {
    const inR = (d) => !start || (d >= start && d <= end);
    const fSales = sales.filter(s => inR(s.date) && (!whId || s.warehouseId === whId || (s.items || []).some(i => i.warehouseId === whId)));
    const fPur = purchases.filter(p => inR(p.date) && (!whId || p.warehouseId === whId));
    const fRetSale = returns.filter(r => r.type === 'SALE_RETURN' && inR(r.date));
    const fRetAll = returns.filter(r => inR(r.date));
    const fExp = expenses.filter(e => inR(e.date));
    const fDel = deliveries.filter(d => inR(d.date));
    const fPay = payments.filter(p => inR(p.date));
    const fCon = consignments.filter(c => inR(c.date));
    const fProd = productions.filter(p => inR(p.date));
    const fPts = pointsLedger.filter(l => inR(l.date));

    const fmt = (n) => Utils.formatMoney(n);
    const info = REPORT_CATALOG.find(r => r.id === typeId) || { name: typeId };

    if (typeId === 'PNL') {
      const gross = fSales.reduce((a, s) => a + Number(s.grandTotal || 0), 0);
      const ret = fRetSale.reduce((a, r) => a + Number(r.totalAmount || 0), 0);
      const netRev = gross - ret;
      const gCogs = fSales.reduce((a, s) => a + Number(s.fifoCogs ?? (s.items || []).reduce((x, i) => x + (Number(i.cost || 0) * Number(i.qty || 0)), 0)), 0);
      const rCogs = fRetSale.reduce((a, r) => a + (r.items || []).reduce((x, i) => x + (Number(i.cost || 0) * Number(i.qty || 0)), 0), 0);
      const netCogs = Math.max(0, gCogs - rCogs);
      const gp = netRev - netCogs;
      const opExp = fExp.reduce((a, e) => a + Number(e.amount || 0), 0);
      const np = gp - opExp;
      const expCatMap = {};
      fExp.forEach(e => { expCatMap[e.category || 'Other'] = (expCatMap[e.category || 'Other'] || 0) + Number(e.amount || 0); });
      const rows = [
        ['1. Gross Sales Revenue', fmt(gross)],
        ['Less: Sales Returns', `-${fmt(ret)}`],
        ['NET SALES REVENUE', fmt(netRev)],
        ['Less: FIFO Cost of Goods Sold (COGS)', `-${fmt(netCogs)}`],
        [`GROSS PROFIT (GM: ${netRev > 0 ? ((gp / netRev) * 100).toFixed(1) : '0.0'}%)`, fmt(gp)],
        ...Object.entries(expCatMap).map(([c, a]) => [`  Expense — ${c}`, `-${fmt(a)}`]),
        ['Total Operating Expenses', `-${fmt(opExp)}`],
        [`NET PROFIT / (LOSS) (Margin: ${netRev > 0 ? ((np / netRev) * 100).toFixed(1) : '0.0'}%)`, fmt(np)]
      ];
      return {
        title: info.name, cols: ['Account / Line Item', `Amount (${Utils.activeCurrency.code})`], rows,
        rawExcel: rows.map(([Account, Amount]) => ({ Account, Amount })),
        summaryText: `Net Profit: ${fmt(np)}`,
        totalsHTML: `<div>Net Revenue: ${fmt(netRev)}</div><div>Gross Profit: ${fmt(gp)}</div><div style="font-size:15px;font-weight:800;margin-top:4px;">NET PROFIT: ${fmt(np)}</div>`
      };
    }

    if (typeId === 'SALES_REG') {
      const tot = fSales.reduce((a, s) => a + Number(s.grandTotal || 0), 0);
      const rows = fSales.map(s => [s.invoiceNo, s.date, s.customerName, s.orderStage || s.deliveryStatus || 'Delivered', s.paymentStatus || 'Paid', fmt(s.tax || 0), fmt(s.grandTotal)]);
      return {
        title: info.name, cols: ['Invoice', 'Date', 'Customer', 'Stage', 'Payment', 'Tax', 'Grand Total'], rows,
        rawExcel: fSales.map(s => ({ Invoice: s.invoiceNo, Date: s.date, Customer: s.customerName, Stage: s.orderStage || s.deliveryStatus, Method: s.paymentMethod, Status: s.paymentStatus, Tax: s.tax, PointsUsed: s.pointsRedeemed || 0, PointsEarned: s.pointsEarned || 0, Paid: s.paidAmount, Due: s.dueAmount, Total: s.grandTotal })),
        summaryText: `Total: ${fmt(tot)} (${fSales.length} orders)`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL SALES: ${fmt(tot)}</div>`
      };
    }

    if (typeId === 'SALES_CUST') {
      const map = {};
      fSales.forEach(s => { const k = s.customerName || 'Walk-in'; map[k] = map[k] || { name: k, orders: 0, rev: 0, due: 0 }; map[k].orders++; map[k].rev += Number(s.grandTotal || 0); map[k].due += Number(s.dueAmount || 0); });
      const arr = Object.values(map).sort((a, b) => b.rev - a.rev);
      return {
        title: info.name, cols: ['Customer', 'Orders', 'Total Sales', 'Balance Due (A/R)'],
        rows: arr.map(c => [c.name, c.orders, fmt(c.rev), fmt(c.due)]),
        rawExcel: arr, summaryText: `${arr.length} Customers`
      };
    }

    if (typeId === 'SALES_PROD') {
      const map = {};
      fSales.forEach(s => (s.items || []).forEach(i => {
        const k = i.productId || i.name;
        map[k] = map[k] || { sku: prodMap.get(i.productId)?.sku || '-', name: i.name, qty: 0, rev: 0, cogs: 0 };
        map[k].qty += Number(i.qty || 0);
        map[k].rev += Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
        map[k].cogs += Number(i.fifoLineCost ?? (Number(i.cost || 0) * Number(i.qty || 0)));
      }));
      const arr = Object.values(map).sort((a, b) => b.rev - a.rev);
      const cols = canMargin() ? ['SKU', 'Product', 'Qty Sold', 'Net Revenue', 'FIFO COGS', 'Gross Profit', 'GM %'] : ['SKU', 'Product', 'Qty Sold', 'Net Revenue'];
      const rows = arr.map(p => {
        const gp = p.rev - p.cogs;
        const gm = p.rev > 0 ? ((gp / p.rev) * 100).toFixed(1) + '%' : '0%';
        return canMargin() ? [p.sku, p.name, p.qty, fmt(p.rev), fmt(p.cogs), fmt(gp), gm] : [p.sku, p.name, p.qty, fmt(p.rev)];
      });
      return { title: info.name, cols, rows, rawExcel: arr.map(p => canMargin() ? { ...p, GP: p.rev - p.cogs } : { SKU: p.sku, Name: p.name, Qty: p.qty, Revenue: p.rev }), summaryText: `${arr.length} Products` };
    }

    if (typeId === 'SALES_CAT') {
      const map = {};
      fSales.forEach(s => (s.items || []).forEach(i => {
        const cat = prodMap.get(i.productId)?.category || 'General';
        map[cat] = map[cat] || { Category: cat, Qty: 0, Revenue: 0 };
        map[cat].Qty += Number(i.qty || 0);
        map[cat].Revenue += Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
      }));
      const arr = Object.values(map).sort((a, b) => b.Revenue - a.Revenue);
      return { title: info.name, cols: ['3-Layer Category Path', 'Units Sold', 'Net Sales'], rows: arr.map(c => [c.Category, c.Qty, fmt(c.Revenue)]), rawExcel: arr, summaryText: `${arr.length} Categories` };
    }

    if (typeId === 'DISCOUNTS') {
      const rows = fSales.filter(s => (s.totalLineDisc || 0) + (s.tierDisc || 0) + (s.voucherDiscAmt || 0) + (s.promoDisc || 0) + (s.pointsDiscount || 0) > 0)
        .map(s => [s.invoiceNo, s.date, s.customerName, fmt(s.totalLineDisc || 0), fmt(s.tierDisc || 0), fmt(s.voucherDiscAmt || 0), fmt(s.promoDisc || 0), fmt(s.pointsDiscount || 0)]);
      return {
        title: info.name,
        cols: ['Invoice', 'Date', 'Customer', 'Line Disc', 'Tier Disc', 'Voucher Disc', 'Promo Disc', 'Points Disc'],
        rows,
        rawExcel: fSales.map(s => ({ Invoice: s.invoiceNo, LineDisc: s.totalLineDisc || 0, TierDisc: s.tierDisc || 0, VoucherDisc: s.voucherDiscAmt || 0, PromoDisc: s.promoDisc || 0, PointsDisc: s.pointsDiscount || 0 })),
        summaryText: `${rows.length} Discounted Orders`
      };
    }

    if (typeId === 'PUR_REG') {
      const tot = fPur.reduce((a, p) => a + Number(p.total || 0), 0);
      return {
        title: info.name, cols: ['PO No', 'Date', 'Supplier', 'Stage', 'Vendor Bill', 'Status', 'Total', 'Due (A/P)'],
        rows: fPur.map(p => [p.poNo, p.date, p.supplierName, StockControl.resolvePurchaseStage(p), p.vendorBillNo || '-', p.paymentStatus, fmt(p.total), fmt(p.dueAmount || 0)]),
        rawExcel: fPur, summaryText: `Total Spend: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL PURCHASES: ${fmt(tot)}</div>`
      };
    }

    if (typeId === 'PUR_SUP') {
      const map = {};
      fPur.forEach(p => { map[p.supplierName] = map[p.supplierName] || { Supplier: p.supplierName, Orders: 0, Total: 0, Due: 0 }; map[p.supplierName].Orders++; map[p.supplierName].Total += Number(p.total || 0); map[p.supplierName].Due += Number(p.dueAmount || 0); });
      const arr = Object.values(map).sort((a, b) => b.Total - a.Total);
      return { title: info.name, cols: ['Supplier', 'PO Count', 'Total Purchased', 'Payable Due'], rows: arr.map(s => [s.Supplier, s.Orders, fmt(s.Total), fmt(s.Due)]), rawExcel: arr, summaryText: `${arr.length} Suppliers` };
    }

    if (typeId === 'FIFO_VAL') {
      const cols = canCost() ? ['SKU', 'Product', 'Qty', 'FIFO Avg Cost', 'FIFO Value', 'Retail Value'] : ['SKU', 'Product', 'Qty', 'Retail Value'];
      const rows = fifoVal.byProduct.map(p => canCost() ? [p.sku, p.name, p.qty, fmt(p.fifoAvgCost), fmt(p.fifoValue), fmt(p.retailValue)] : [p.sku, p.name, p.qty, fmt(p.retailValue)]);
      return {
        title: info.name, cols, rows,
        rawExcel: fifoVal.byProduct.map(p => canCost() ? { SKU: p.sku, Name: p.name, Qty: p.qty, FIFO_AvgCost: Math.round(p.fifoAvgCost), FIFO_Value: Math.round(p.fifoValue), RetailValue: p.retailValue } : { SKU: p.sku, Name: p.name, Qty: p.qty, RetailValue: p.retailValue }),
        summaryText: canCost() ? `FIFO Value: ${fmt(fifoVal.grandFifoValue)}` : `${products.length} SKUs`,
        totalsHTML: canCost() ? `<div style="font-size:15px;font-weight:800;">TOTAL FIFO VALUE: ${fmt(fifoVal.grandFifoValue)}</div>` : ''
      };
    }

    if (typeId === 'FIFO_BATCH') {
      const layers = fifoVal.activeLayers.filter(l => !whId || l.warehouseId === whId);
      const cols = canCost() ? ['Date', 'Ref / Source', 'Product', 'Warehouse', 'Rem / Orig Qty', 'Unit Cost', 'Batch Value'] : ['Date', 'Ref / Source', 'Product', 'Warehouse', 'Rem / Orig Qty'];
      const rows = layers.map(l => {
        const p = prodMap.get(l.productId), w = warehouses.find(x => x.id === l.warehouseId);
        return canCost() ? [l.date, `${l.refNo} (${l.source})`, p?.name || l.productId, w?.name || l.warehouseId, `${l.remQty} / ${l.origQty}`, fmt(l.unitCost), fmt(l.remQty * l.unitCost)] : [l.date, `${l.refNo} (${l.source})`, p?.name || l.productId, w?.name || l.warehouseId, `${l.remQty} / ${l.origQty}`];
      });
      return { title: info.name, cols, rows, rawExcel: layers, summaryText: `${layers.length} Active Batches` };
    }

    if (typeId === 'LOW_STOCK') {
      const lows = products.map(p => {
        const c = invMatrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0, byWarehouse: {} };
        const q = whId ? (c.byWarehouse[whId]?.available ?? 0) : c.available;
        return { SKU: p.sku, Name: p.name, Category: p.category || '', Available_ATP: q, MinStock: Number(p.minStock || 5), Incoming: whId ? (c.byWarehouse[whId]?.incoming ?? 0) : c.incoming, Status: q <= Number(p.minStock || 5) ? 'REORDER' : 'OK' };
      }).sort((a, b) => (a.Available_ATP - a.MinStock) - (b.Available_ATP - b.MinStock));
      return { title: info.name, cols: ['SKU', 'Product', 'Category', 'Available (ATP)', 'Min Alert', 'Incoming PO', 'Status'], rows: lows.map(x => [x.SKU, x.Name, x.Category, x.Available_ATP, x.MinStock, `+${x.Incoming}`, x.Status]), rawExcel: lows, summaryText: `${lows.filter(x => x.Status === 'REORDER').length} Low Stock Alerts` };
    }

    if (typeId === 'AR_AGING') {
      const open = sales.filter(s => Number(s.dueAmount || 0) > 0);
      const rows = open.map(s => { const ov = daysOverdue(s.dueDate || s.date); return [s.invoiceNo, s.date, s.dueDate || s.date, s.customerName, `${ov} days`, agingBucket(ov), fmt(s.dueAmount)]; });
      const tot = open.reduce((a, s) => a + Number(s.dueAmount || 0), 0);
      return { title: info.name, cols: ['Invoice', 'Date', 'Due Date', 'Customer', 'Overdue', 'Aging Bucket', 'Balance Due'], rows, rawExcel: open, summaryText: `Total A/R: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL A/R DUE: ${fmt(tot)}</div>` };
    }

    if (typeId === 'AP_AGING') {
      const open = purchases.filter(p => Number(p.dueAmount || 0) > 0);
      const rows = open.map(p => { const ov = daysOverdue(p.dueDate || p.date); return [p.poNo, p.date, p.dueDate || p.date, p.supplierName, `${ov} days`, agingBucket(ov), fmt(p.dueAmount)]; });
      const tot = open.reduce((a, p) => a + Number(p.dueAmount || 0), 0);
      return { title: info.name, cols: ['PO No', 'Date', 'Due Date', 'Supplier', 'Overdue', 'Aging Bucket', 'Payable Due'], rows, rawExcel: open, summaryText: `Total A/P: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL A/P DUE: ${fmt(tot)}</div>` };
    }

    if (typeId === 'CASHFLOW') {
      const map = {};
      fPay.forEach(p => { const m = p.method || 'Cash'; map[m] = map[m] || { Method: m, CashIn: 0, CashOut: 0 }; if (p.direction === 'IN') map[m].CashIn += Number(p.amount || 0); else map[m].CashOut += Number(p.amount || 0); });
      const arr = Object.values(map).map(x => ({ ...x, Net: x.CashIn - x.CashOut }));
      const net = arr.reduce((a, x) => a + x.Net, 0);
      return { title: info.name, cols: ['Payment Method', 'Total Cash In', 'Total Cash Out', 'Net Cashflow'], rows: arr.map(x => [x.Method, fmt(x.CashIn), fmt(x.CashOut), fmt(x.Net)]), rawExcel: arr, summaryText: `Net Cashflow: ${fmt(net)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">NET CASHFLOW: ${fmt(net)}</div>` };
    }

    if (typeId === 'EXP_CAT') {
      const map = {};
      fExp.forEach(e => { const c = e.category || 'Other'; map[c] = map[c] || { Category: c, Entries: 0, Amount: 0 }; map[c].Entries++; map[c].Amount += Number(e.amount || 0); });
      const arr = Object.values(map).sort((a, b) => b.Amount - a.Amount);
      const tot = arr.reduce((a, x) => a + x.Amount, 0);
      return { title: info.name, cols: ['Expense Category', 'Entries', 'Share %', 'Total Amount'], rows: arr.map(x => [x.Category, x.Entries, tot > 0 ? ((x.Amount / tot) * 100).toFixed(1) + '%' : '0%', fmt(x.Amount)]), rawExcel: arr, summaryText: `Total Expenses: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL EXPENSES: ${fmt(tot)}</div>` };
    }

    if (typeId === 'COMMISSION') {
      const arr = employees.map(e => {
        const es = fSales.filter(s => s.employeeId === e.id);
        return { Staff: e.name, Tier: e.tier, RatePct: e.commissionPct || 0, Orders: es.length, Sales: es.reduce((a, b) => a + Number(b.grandTotal || 0), 0), Commission: es.reduce((a, b) => a + Number(b.commissionAmount || 0), 0) };
      });
      const totC = arr.reduce((a, x) => a + x.Commission, 0);
      return { title: info.name, cols: ['Staff', 'Tier', 'Rate %', 'Orders', 'Sales Value', 'Commission Payable'], rows: arr.map(x => [x.Staff, x.Tier, x.RatePct + '%', x.Orders, fmt(x.Sales), fmt(x.Commission)]), rawExcel: arr, summaryText: `Total Comm: ${fmt(totC)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL COMMISSION: ${fmt(totC)}</div>` };
    }

    if (typeId === 'DELIVERY') {
      const rows = fDel.map(d => [d.deliveryNo, d.trackingNo || '-', d.date, d.customerName, d.method, d.driverName || '-', d.status, d.signatureData ? 'Signed ✓' : 'No', fmt(d.deliveryFee || 0)]);
      return { title: info.name, cols: ['DO No', 'AWB', 'Date', 'Customer', 'Method', 'Driver', 'Status', 'E-Sign', 'Fee'], rows, rawExcel: fDel, summaryText: `${fDel.length} Deliveries (${fDel.filter(d => d.status === 'Delivered').length} Completed)` };
    }

    if (typeId === 'RETURNS') {
      const rows = fRetAll.map(r => [r.returnNo, r.date, r.type, r.refDocNo, r.partyName, r.refundMethod, fmt(r.totalAmount)]);
      return { title: info.name, cols: ['Note No', 'Date', 'Type', 'Ref Doc', 'Party', 'Settlement', 'Amount'], rows, rawExcel: fRetAll, summaryText: `${fRetAll.length} Return Notes` };
    }

    if (typeId === 'CONSIGN') {
      const rows = fCon.map(c => [c.consNo, c.mode, c.date, c.partyName, c.warehouseName, c.status, fmt(c.totalValue), fmt(c.settledAmount || 0)]);
      return { title: info.name, cols: ['Ref No', 'Mode', 'Date', 'Partner', 'Warehouse', 'Status', 'Consigned Val', 'Settled'], rows, rawExcel: fCon, summaryText: `${fCon.length} Consignments` };
    }

    if (typeId === 'STOCK_CTRL') {
      const arr = products.map(p => {
        const c = invMatrix.byProduct[p.id] || { onHand: 0, reserved: 0, available: 0, incoming: 0, projected: 0, byWarehouse: {} };
        const st = whId ? (c.byWarehouse[whId] || { onHand: 0, reserved: 0, available: 0, incoming: 0 }) : c;
        const proj = Math.max(0, st.available + st.incoming);
        return { SKU: p.sku, Product: p.name, OnHand: st.onHand, Reserved_SO: st.reserved, Available_ATP: st.available, Incoming_PO: st.incoming, Projected: proj };
      });
      const sumRes = arr.reduce((a, x) => a + x.Reserved_SO, 0);
      const sumInc = arr.reduce((a, x) => a + x.Incoming_PO, 0);
      return {
        title: info.name,
        cols: ['SKU', 'Product', 'On-Hand', 'Reserved (SO)', 'Available (ATP)', 'Incoming (PO)', 'Projected'],
        rows: arr.map(x => [x.SKU, x.Product, x.OnHand, x.Reserved_SO, x.Available_ATP, `+${x.Incoming_PO}`, x.Projected]),
        rawExcel: arr,
        summaryText: `Reserved: ${sumRes} | Incoming: +${sumInc}`,
        totalsHTML: `<div>Total Reserved (Open SO): <strong>${sumRes}</strong></div><div>Total Incoming (Open PO): <strong>+${sumInc}</strong></div>`
      };
    }

    if (typeId === 'LOYALTY_PTS') {
      const earned = fPts.filter(x => Number(x.points || 0) > 0).reduce((a, x) => a + Number(x.points || 0), 0);
      const redeemed = fPts.filter(x => Number(x.points || 0) < 0).reduce((a, x) => a + Math.abs(Number(x.points || 0)), 0);
      const totalLiabilityPts = customers.reduce((a, c) => a + Number(c.pointsBalance || 0), 0);
      const sorted = fPts.slice().reverse();
      return {
        title: info.name,
        cols: ['Date', 'Member Code', 'Customer', 'Type', 'Ref No', 'Points (+/-)', 'Balance After', 'Note'],
        rows: sorted.map(l => [l.date, l.memberCode || '-', l.customerName || '-', l.type || '-', l.refNo || '-', `${Number(l.points) >= 0 ? '+' : ''}${l.points}`, l.balanceAfter ?? '-', l.note || '-']),
        rawExcel: sorted,
        summaryText: `+${earned.toLocaleString()} Earned | -${redeemed.toLocaleString()} Used | Bal: ${totalLiabilityPts.toLocaleString()} pts`,
        totalsHTML: `<div>Period Earned: <strong>+${earned.toLocaleString()} pts</strong> | Redeemed: <strong>-${redeemed.toLocaleString()} pts</strong></div><div style="font-size:14px;font-weight:800;margin-top:4px;">Active Liability: ${totalLiabilityPts.toLocaleString()} pts (${fmt(totalLiabilityPts * loyaltyCfg.pointValue)})</div>`
      };
    }

    // BOM_PROD
    const rows = fProd.map(p => [p.batchNo, p.date, p.action, p.productName, p.warehouseName, p.qty, canCost() ? fmt(p.totalCost) : '-']);
    return { title: info.name, cols: ['Batch / WO', 'Date', 'Action', 'BOM Product', 'Warehouse', 'Qty', 'FIFO Cost'], rows, rawExcel: fProd, summaryText: `${fProd.length} Work Orders` };
  };

  const syncInputs = () => {
    const mode = document.getElementById('rc-fy').value;
    document.getElementById('rc-q-wrap').classList.toggle('hidden', mode === 'CUSTOM' || mode === 'ALL_TIME');
    document.getElementById('rc-cust-wrap').classList.toggle('hidden', mode !== 'CUSTOM');
  };

  const renderPreview = () => {
    const typeId = document.getElementById('rc-type').value;
    const fy = document.getElementById('rc-fy').value;
    const q = document.getElementById('rc-q').value;
    const whId = document.getElementById('rc-wh').value;

    let start = '', end = '', periodLabel = 'All Time';
    if (fy === 'CUSTOM') {
      start = document.getElementById('rc-st').value; end = document.getElementById('rc-en').value;
      if (start > end) return Utils.toast('Start Date cannot exceed End Date', 'error');
      periodLabel = `${start} to ${end}`;
    } else if (fy !== 'ALL_TIME') {
      [start, end] = getFiscalRange(fy, q);
      periodLabel = `FY ${fy}-${Number(fy) + 1} (${q}: ${start} to ${end})`;
    }

    const rep = buildReportData(typeId, start, end, whId);
    const whName = whId ? (warehouses.find(w => w.id === whId)?.name || whId) : 'All Locations';
    currentReport = { ...rep, sub: `Period: ${periodLabel} • Location: ${whName} • Currency: ${Utils.activeCurrency.code}` };

    document.getElementById('rc-title').textContent = currentReport.title;
    document.getElementById('rc-sub').textContent = currentReport.sub;
    document.getElementById('rc-summary-badge').textContent = currentReport.summaryText || '';

    const wrap = document.getElementById('rc-table-wrap');
    wrap.innerHTML = !currentReport.rows.length
      ? `<p class="p-8 text-center text-slate-400 text-sm">No records found for this report and filter selection.</p>`
      : `<table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600"><tr>${currentReport.cols.map(c => `<th class="p-2.5">${c}</th>`).join('')}</tr></thead>
          <tbody class="divide-y">${currentReport.rows.map(r => `<tr class="hover:bg-slate-50">${r.map((cell, i) => `<td class="p-2.5 ${i === r.length - 1 ? 'font-bold' : ''}">${cell}</td>`).join('')}</tr>`).join('')}</tbody>
        </table>`;
    Utils.enableTableSort(wrap);
  };

  ['rc-type', 'rc-q', 'rc-st', 'rc-en', 'rc-wh'].forEach(id => document.getElementById(id).onchange = renderPreview);
  document.getElementById('rc-fy').onchange = () => { syncInputs(); renderPreview(); };

  document.getElementById('rc-print').onclick = () => {
    const bodyHTML = `<table><thead><tr>${currentReport.cols.map(c => `<th>${c}</th>`).join('')}</tr></thead>
      <tbody>${currentReport.rows.map(r => `<tr>${r.map((c, idx) => `<td style="${idx === r.length - 1 ? 'font-weight:700;' : ''}">${c}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    Utils.printDocument({
      title: currentReport.title.replace(/^\d+\.\s*/, ''),
      docNo: `RPT-${Utils.today()}`, date: Utils.today(),
      partyTitle: 'Report Scope & Filters', partyName: currentReport.sub,
      bodyHTML, totalsHTML: currentReport.totalsHTML || `<div style="font-weight:700;">${currentReport.summaryText || ''}</div>`,
      settings, forceA4: true
    });
  };

  document.getElementById('rc-excel').onclick = () => {
    const id = document.getElementById('rc-type').value;
    ExcelTool.exportJSON(currentReport.rawExcel, `SmartBiz_${id}_${Utils.today()}.xlsx`, id);
  };

  document.getElementById('rc-pack').onclick = () => {
    const fy = document.getElementById('rc-fy').value;
    const q = document.getElementById('rc-q').value;
    const whId = document.getElementById('rc-wh').value;
    let start = '', end = '';
    if (fy === 'CUSTOM') { start = document.getElementById('rc-st').value; end = document.getElementById('rc-en').value; }
    else if (fy !== 'ALL_TIME') [start, end] = getFiscalRange(fy, q);

    const sheets = {};
    REPORT_CATALOG.forEach(r => {
      sheets[r.id] = buildReportData(r.id, start, end, whId).rawExcel;
    });
    ExcelTool.exportMultiSheet(sheets, `SmartBiz_Complete_BI_Pack_${Utils.today()}.xlsx`);
  };

  syncInputs();
  renderPreview();
}
// === END OF reports.js ===