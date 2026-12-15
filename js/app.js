import { DB } from './core/db.js';
import { Auth } from './core/auth.js';
import { i18n } from './core/i18n.js';
import { Utils } from './core/utils.js';
import { WMSEngine } from './core/wms-engine.js';

const APP_VERSION = 'v2.2 Cloud';
const BRAND_CACHE_KEY = 'smartbiz_brand_cache';
const SIDEBAR_MINI_KEY = 'smartbiz_sidebar_minimized';

let currentRoute = 'dashboard';
let activeWmsSubTab = 'inbound';
let deferredInstallPrompt = null;
let lastKnownBrand = null;
let sidebarMinimized = localStorage.getItem(SIDEBAR_MINI_KEY) === '1';
let wmsBadgeCounts = { inbound: 0, outbound: 0, openPicklists: 0, dailyNew: 0, total: 0 };

window.ERP_WMS_STATE = {
  getSubTab: () => activeWmsSubTab,
  setSubTab: (t) => { activeWmsSubTab = t; },
  refreshBadges: () => refreshWmsBadges()
};

window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  deferredInstallPrompt = e;
  updateInstallButtonState();
});

window.addEventListener('appinstalled', () => {
  deferredInstallPrompt = null;
  updateInstallButtonState();
  Utils.toast?.('SmartBiz ERP installed successfully!');
});

const MENU_GROUPS = [
  {
    id: 'grp-overview', en: 'Overview & BI', my: 'ခြုံငုံသုံးသပ်ချက် & BI', icon: 'fa-chart-pie', open: true,
    items: [
      { id: 'dashboard', en: 'Interactive BI Dashboard', my: 'BI ဒက်ရှ်ဘုတ်', icon: 'fa-gauge-high', perm: 'dashboard' },
      { id: 'reports', en: 'Report Center (22)', my: 'အစီရင်ခံစာများ (၂၂)', icon: 'fa-chart-line', perm: 'reports' }
    ]
  },
  {
    id: 'grp-sales', en: 'Sales & Delivery', my: 'အရောင်း နှင့် ပို့ဆောင်ရေး', icon: 'fa-bag-shopping', open: false,
    items: [
      { id: 'sales', en: 'Sales Orders', my: 'အရောင်းဘောက်ချာများ', icon: 'fa-file-invoice-dollar', perm: 'sales' },
      { id: 'quotations', en: 'Quotations', my: 'ဈေးနှုန်းကမ်းလှမ်းလွှာ', icon: 'fa-file-signature', perm: 'quotations' },
      { id: 'picklists', en: 'Picklists & Packing', my: 'Picklist နှင့် ထုပ်ပိုးမှု', icon: 'fa-clipboard-list', perm: 'deliveries' },
      { id: 'deliveries', en: 'Delivery & Waybill', my: 'ပစ္စည်းပို့ဆောင်မှု', icon: 'fa-truck-fast', perm: 'deliveries' },
      { id: 'sales-returns', en: 'Sales Returns', my: 'အရောင်းပြန်သွင်း', icon: 'fa-rotate-left', perm: 'sales' },
      { id: 'customers', en: 'Customers & Members', my: 'ဖောက်သည် နှင့် Member များ', icon: 'fa-users', perm: 'customers' }
    ]
  },
  {
    id: 'grp-purchasing', en: 'Purchasing', my: 'အဝယ်စာရင်း', icon: 'fa-cart-shopping', open: false,
    items: [
      { id: 'purchases', en: 'Purchase Orders', my: 'အဝယ်ဘောက်ချာများ', icon: 'fa-cart-plus', perm: 'purchases' },
      { id: 'purchase-returns', en: 'Purchase Returns', my: 'အဝယ်ပြန်ပို့', icon: 'fa-truck-arrow-right', perm: 'purchases' },
      { id: 'suppliers', en: 'Suppliers', my: 'ကုန်ပစ္စည်းတင်သွင်းသူများ', icon: 'fa-industry', perm: 'suppliers' }
    ]
  },
  {
    id: 'grp-wms', en: 'Warehouse (WMS)', my: 'ဂိုဒေါင် (WMS)', icon: 'fa-boxes-packing', open: false, isWmsMain: true,
    items: [
      { id: 'wms-inbound', en: 'Inbound Receive (PO)', my: 'အဝင်လက်ခံ (PO)', icon: 'fa-dolly', perm: 'wms', wmsTab: 'inbound' },
      { id: 'wms-outbound', en: 'Outbound Dispatch (SO)', my: 'အထွက်ပို့ (SO / Pick)', icon: 'fa-truck-ramp-box', perm: 'wms', wmsTab: 'outbound' },
      { id: 'wms-bins', en: 'Sub-Locations / Bins', my: 'စင် / Bin များ', icon: 'fa-table-cells', perm: 'wms', wmsTab: 'bins' },
      { id: 'wms-locator', en: 'Bin Stock Locator', my: 'စင်အလိုက် လက်ကျန်ရှာရန်', icon: 'fa-magnifying-glass-location', perm: 'wms', wmsTab: 'locator' },
      { id: 'wms-daily', en: 'Daily In/Out Log', my: 'နေ့စဉ် အဝင်/အထွက် မှတ်တမ်း', icon: 'fa-calendar-day', perm: 'wms', wmsTab: 'daily' }
    ]
  },
  {
    id: 'grp-inventory', en: 'Inventory & BOM', my: 'ကုန်ပစ္စည်း နှင့် BOM', icon: 'fa-boxes-stacked', open: false,
    items: [
      { id: 'products', en: 'Products Setup', my: 'ကုန်ပစ္စည်းစာရင်း', icon: 'fa-box-open', perm: 'inventory' },
      { id: 'stock-list', en: 'Stock Control & FIFO', my: 'လက်ကျန်ထိန်းချုပ်မှု နှင့် FIFO', icon: 'fa-warehouse', perm: 'inventory' },
      { id: 'product-ledger', en: 'Product Ledger (Stock Card)', my: 'ကုန်ပစ္စည်း အဝင်/အထွက် (Ledger)', icon: 'fa-book-bookmark', perm: 'inventory' },
      { id: 'transfers', en: 'Stock Transfer', my: 'ဂိုဒေါင်လွှဲပြောင်းမှု', icon: 'fa-right-left', perm: 'inventory' },
      { id: 'adjustments', en: 'Stock Adjustment', my: 'လက်ကျန်ချိန်ညှိမှု', icon: 'fa-sliders', perm: 'inventory' },
      { id: 'serials', en: 'Serials & Warranty', my: 'Serial နှင့် အာမခံ', icon: 'fa-barcode', perm: 'inventory' },
      { id: 'bom', en: 'BOM Recipes & List', my: 'BOM ထုတ်လုပ်မှု', icon: 'fa-industry', perm: 'bom' }
    ]
  },
  {
    id: 'grp-consign', en: 'Consignment', my: 'အပ်ကုန်စာရင်း', icon: 'fa-people-carry-box', open: false,
    items: [
      { id: 'consign-in', en: 'Consignment In (Vendor)', my: 'အပ်ကုန်လက်ခံ', icon: 'fa-dolly', perm: 'consignment' },
      { id: 'consign-out', en: 'Consignment Out (Dealer)', my: 'အပ်ကုန်ပေးပို့', icon: 'fa-store', perm: 'consignment' }
    ]
  },
  {
    id: 'grp-accounts', en: 'Accounts & Finance', my: 'ငွေစာရင်း နှင့် ဘဏ္ဍာရေး', icon: 'fa-landmark', open: false,
    items: [
      { id: 'cashbook', en: 'Cashbook & Closing', my: 'ငွေစာရင်း နှင့် နေ့စဉ်ပိတ်စာရင်း', icon: 'fa-book-open', perm: 'accounts' },
      { id: 'payments', en: 'A/R, A/P & Payments', my: 'ရရန်/ပေးရန် နှင့် ငွေချေမှု', icon: 'fa-money-bill-transfer', perm: 'accounts' },
      { id: 'expenses', en: 'Operating Expenses', my: 'အသုံးစရိတ်များ', icon: 'fa-receipt', perm: 'accounts' }
    ]
  },
  {
    id: 'grp-settings', en: 'Settings & Admin', my: 'ဆက်တင် နှင့် စီမံခန့်ခွဲမှု', icon: 'fa-gear', open: false,
    items: [
      { id: 'company', en: 'Company & Logo', my: 'ကုမ္ပဏီ နှင့် လိုဂို', icon: 'fa-building', perm: 'settings' },
      { id: 'users', en: 'Users, Login & Rights', my: 'အသုံးပြုသူ နှင့် ခွင့်ပြုချက်', icon: 'fa-user-shield', perm: 'settings' },
      { id: 'telegram', en: 'Telegram Bot Alerts', my: 'Telegram အသိပေးချက်', icon: 'fa-paper-plane', perm: 'settings' },
      { id: 'categories', en: '3-Layer Categories', my: 'ကုန်ပစ္စည်းအမျိုးအစား (၃ ဆင့်)', icon: 'fa-sitemap', perm: 'settings' },
      { id: 'exp-categories', en: 'Expense Categories', my: 'အသုံးစရိတ်အမျိုးအစား', icon: 'fa-tags', perm: 'settings' },
      { id: 'pay-methods', en: 'Payment Methods', my: 'ငွေပေးချေမှုနည်းလမ်း', icon: 'fa-credit-card', perm: 'settings' },
      { id: 'tax-tiers', en: 'Tax Tiers', my: 'အခွန်နှုန်းထားများ', icon: 'fa-percent', perm: 'settings' },
      { id: 'pay-terms', en: 'Payment Terms', my: 'ငွေချေကာလသတ်မှတ်ချက်', icon: 'fa-calendar-days', perm: 'settings' },
      { id: 'price-tiers', en: 'Price Tiers', my: 'ဖောက်သည်အဆင့် နှင့် လျှော့ဈေး', icon: 'fa-layer-group', perm: 'settings' },
      { id: 'loyalty', en: 'Member & Loyalty', my: 'Member နှင့် Points စနစ်', icon: 'fa-crown', perm: 'settings' },
      { id: 'promotions', en: 'Promotions & Points', my: 'ပရိုမိုးရှင်း နှင့် Points', icon: 'fa-bullhorn', perm: 'settings' },
      { id: 'warehouses', en: 'Warehouses', my: 'ဂိုဒေါင် / ဆိုင်ခွဲများ', icon: 'fa-warehouse', perm: 'settings' },
      { id: 'print', en: 'Print & Barcode Setup', my: 'ဘောက်ချာ နှင့် ဘားကုတ်ပုံစံ', icon: 'fa-print', perm: 'settings' },
      { id: 'activity', en: 'Activity Logs', my: 'လုပ်ဆောင်ချက်မှတ်တမ်း', icon: 'fa-clock-rotate-left', perm: 'settings' },
      { id: 'backup', en: 'Backup & Currencies', my: 'Backup နှင့် ငွေကြေးလဲနှုန်း', icon: 'fa-database', perm: 'settings' }
    ]
  }
];

const ROUTES = {
  dashboard: { en: 'Interactive BI Dashboard', my: 'BI ဒက်ရှ်ဘုတ်', file: './modules/dashboard.js', fn: 'renderDashboard' },
  reports: { en: 'Report Center (22)', my: 'အစီရင်ခံစာများ (၂၂)', file: './modules/reports.js', fn: 'renderReports' },
  sales: { en: 'Sales Orders', my: 'အရောင်းဘောက်ချာများ', file: './modules/sales.js', fn: 'renderSales' },
  quotations: { en: 'Quotations', my: 'ဈေးနှုန်းကမ်းလှမ်းလွှာ', file: './modules/sales.js', fn: 'renderQuotations' },
  picklists: { en: 'Picklists & Packing', my: 'Picklist နှင့် ထုပ်ပိုးမှု', file: './modules/picklists.js', fn: 'renderPicklists' },
  deliveries: { en: 'Delivery & Waybill', my: 'ပစ္စည်းပို့ဆောင်မှု', file: './modules/deliveries.js', fn: 'renderDeliveries' },
  'sales-returns': { en: 'Sales Returns', my: 'အရောင်းပြန်သွင်း', file: './modules/sales.js', fn: 'renderSalesReturns' },
  customers: { en: 'Customers & Members', my: 'ဖောက်သည် နှင့် Member များ', file: './modules/customers.js', fn: 'renderCustomers' },
  purchases: { en: 'Purchase Orders', my: 'အဝယ်ဘောက်ချာများ', file: './modules/purchases.js', fn: 'renderPurchases' },
  'purchase-returns': { en: 'Purchase Returns', my: 'အဝယ်ပြန်ပို့', file: './modules/purchases.js', fn: 'renderPurchaseReturns' },
  suppliers: { en: 'Suppliers', my: 'ကုန်ပစ္စည်းတင်သွင်းသူများ', file: './modules/purchases.js', fn: 'renderSuppliers' },
  wms: { en: 'Warehouse (WMS)', my: 'ဂိုဒေါင် (WMS)', file: './modules/wms.js', fn: 'renderWMS', altFn: 'renderWms' },
  'wms-inbound': { en: 'WMS — Inbound Receive (PO)', my: 'WMS — အဝင်လက်ခံ (PO)', file: './modules/wms.js', fn: 'renderWMS', wmsTab: 'inbound' },
  'wms-outbound': { en: 'WMS — Outbound Dispatch (SO)', my: 'WMS — အထွက်ပို့ (SO / Pick)', file: './modules/wms.js', fn: 'renderWMS', wmsTab: 'outbound' },
  'wms-bins': { en: 'WMS — Sub-Locations / Bins', my: 'WMS — စင် / Bin များ', file: './modules/wms.js', fn: 'renderWMS', wmsTab: 'bins' },
  'wms-locator': { en: 'WMS — Bin Stock Locator', my: 'WMS — စင်အလိုက် လက်ကျန်ရှာရန်', file: './modules/wms.js', fn: 'renderWMS', wmsTab: 'locator' },
  'wms-daily': { en: 'WMS — Daily In/Out Log', my: 'WMS — နေ့စဉ် အဝင်/အထွက် မှတ်တမ်း', file: './modules/wms.js', fn: 'renderWMS', wmsTab: 'daily' },
  inventory: { en: 'Stock Control & FIFO', my: 'လက်ကျန်ထိန်းချုပ်မှု နှင့် FIFO', file: './modules/inventory.js', fn: 'renderStockList' },
  products: { en: 'Products Setup', my: 'ကုန်ပစ္စည်းစာရင်း', file: './modules/inventory.js', fn: 'renderProducts' },
  'stock-list': { en: 'Stock Control & FIFO', my: 'လက်ကျန်ထိန်းချုပ်မှု နှင့် FIFO', file: './modules/inventory.js', fn: 'renderStockList' },
  'product-ledger': { en: 'Product Ledger (Stock Card)', my: 'ကုန်ပစ္စည်း အဝင်/အထွက် (Ledger)', file: './modules/product-ledger.js', fn: 'renderProductLedger' },
  transfers: { en: 'Stock Transfer', my: 'ဂိုဒေါင်လွှဲပြောင်းမှု', file: './modules/inventory.js', fn: 'renderTransfers' },
  adjustments: { en: 'Stock Adjustment', my: 'လက်ကျန်ချိန်ညှိမှု', file: './modules/inventory.js', fn: 'renderAdjustments' },
  serials: { en: 'Serial No., Warranty & Expiry', my: 'Serial နှင့် အာမခံ', file: './modules/serials.js', fn: 'renderSerials' },
  bom: { en: 'BOM Recipes & List', my: 'BOM ထုတ်လုပ်မှု', file: './modules/bom.js', fn: 'renderBOM', altFn: 'renderBom' },
  'consign-in': { en: 'Consignment In (Vendor)', my: 'အပ်ကုန်လက်ခံ', file: './modules/consignment.js', fn: 'renderConsignmentIn', tab: 'IN' },
  'consign-out': { en: 'Consignment Out (Dealer)', my: 'အပ်ကုန်ပေးပို့', file: './modules/consignment.js', fn: 'renderConsignmentOut', tab: 'OUT' },
  consignment_out: { en: 'Consignment Out (Dealer)', my: 'အပ်ကုန်ပေးပို့', file: './modules/consignment.js', fn: 'renderConsignmentOut', tab: 'OUT' },
  cashbook: { en: 'Cashbook & Daily Closing', my: 'ငွေစာရင်း နှင့် နေ့စဉ်ပိတ်စာရင်း', file: './modules/cashbook.js', fn: 'renderCashbook' },
  payments: { en: 'A/R, A/P & Payments', my: 'ရရန်/ပေးရန် နှင့် ငွေချေမှု', file: './modules/accounts.js', fn: 'renderPayments' },
  expenses: { en: 'Operating Expenses', my: 'အသုံးစရိတ်များ', file: './modules/accounts.js', fn: 'renderExpenses' },
  company: { en: 'Company & Logo', my: 'ကုမ္ပဏီ နှင့် လိုဂို', file: './modules/settings.js', fn: 'renderCompanySettings', tab: 'company' },
  users: { en: 'Users, Login & Rights', my: 'အသုံးပြုသူ နှင့် ခွင့်ပြုချက်', file: './modules/settings.js', fn: 'renderUsersTab', tab: 'users' },
  telegram: { en: 'Telegram Bot Alerts', my: 'Telegram အသိပေးချက်', file: './modules/settings.js', fn: 'renderTelegramSettings', tab: 'telegram' },
  categories: { en: '3-Layer Categories', my: 'ကုန်ပစ္စည်းအမျိုးအစား (၃ ဆင့်)', file: './modules/settings.js', fn: 'renderCategoriesSettings', tab: 'categories' },
  'exp-categories': { en: 'Expense Categories', my: 'အသုံးစရိတ်အမျိုးအစား', file: './modules/settings.js', fn: 'renderExpenseCategories', tab: 'exp_cats' },
  'pay-methods': { en: 'Payment Methods', my: 'ငွေပေးချေမှုနည်းလမ်း', file: './modules/settings.js', fn: 'renderPaymentMethods', tab: 'payments' },
  'tax-tiers': { en: 'Tax Tiers', my: 'အခွန်နှုန်းထားများ', file: './modules/settings.js', fn: 'renderTaxTiers', tab: 'tax' },
  'pay-terms': { en: 'Payment Terms', my: 'ငွေချေကာလသတ်မှတ်ချက်', file: './modules/settings.js', fn: 'renderPaymentTerms', tab: 'terms' },
  'price-tiers': { en: 'Price Tiers', my: 'ဖောက်သည်အဆင့် နှင့် လျှော့ဈေး', file: './modules/settings.js', fn: 'renderPriceTiers', tab: 'tiers' },
  loyalty: { en: 'Member & Loyalty Setup', my: 'Member နှင့် Points စနစ်', file: './modules/settings.js', fn: 'renderLoyaltySettings', tab: 'loyalty' },
  warehouses: { en: 'Warehouses', my: 'ဂိုဒေါင် / ဆိုင်ခွဲများ', file: './modules/settings.js', fn: 'renderWarehouses', tab: 'warehouses' },
  promotions: { en: 'Promotions & Points', my: 'ပရိုမိုးရှင်း နှင့် Points', file: './modules/settings.js', fn: 'renderPromotions', tab: 'promotions' },
  print: { en: 'Print & Barcode Setup', my: 'ဘောက်ချာ နှင့် ဘားကုတ်ပုံစံ', file: './modules/settings.js', fn: 'renderPrintSettings', tab: 'print' },
  activity: { en: 'Activity Logs', my: 'လုပ်ဆောင်ချက်မှတ်တမ်း', file: './modules/settings.js', fn: 'renderActivityLog', tab: 'activity' },
  backup: { en: 'Backup & Currencies', my: 'Backup နှင့် ငွေကြေးလဲနှုန်း', file: './modules/settings.js', fn: 'renderBackupAudit', tab: 'backup' }
};

function isMy() {
  const cur = localStorage.getItem('erp_lang') || i18n?.lang || 'en';
  return cur === 'my' || cur === 'mm';
}

function lbl(obj) {
  return isMy() ? (obj.my || obj.en) : obj.en;
}

function hasPerm(perm) {
  const emp = window.ERP?.currentEmployee;
  if (!emp) return true;
  const perms = emp.permissions || [];
  return perms.includes('all') || perms.includes(perm);
}

function getEl(...ids) {
  for (const id of ids) {
    const el = document.getElementById(id);
    if (el) return el;
  }
  return null;
}

function getAllEls(...ids) {
  const out = [];
  for (const id of ids) {
    const el = document.getElementById(id);
    if (el && !out.includes(el)) out.push(el);
  }
  return out;
}

function stopCameraStreams(root = document) {
  try {
    root.querySelectorAll('video').forEach(v => {
      try {
        const stream = v.srcObject;
        if (stream && typeof stream.getTracks === 'function') stream.getTracks().forEach(t => t.stop());
        v.srcObject = null;
      } catch (_) {}
    });
  } catch (_) {}
}

async function stopScannerSafe() {
  stopCameraStreams(document);
  try {
    const mod = await import('./core/scanner.js');
    if (mod?.Scanner?.close) await mod.Scanner.close();
  } catch (_) {}
}

function isTopLevelOverlay(el) {
  if (!el || el === document.body || el === document.documentElement) return false;
  const id = el.id || '';
  if (id === 'auth-screen' || id === 'mobile-drawer' || id === 'sidebar-overlay') return false;
  if (/-(body|box|title|header|footer|content)$/i.test(id)) return false;
  if (id === 'app-modal' || id === 'scanner-modal' || id === 'qr-modal' || id === 'barcode-modal') return true;
  return !!(el.classList?.contains('fixed') && el.classList?.contains('inset-0'));
}

function findEnclosingOverlay(el) {
  let cur = el;
  while (cur && cur !== document.body) {
    if (isTopLevelOverlay(cur)) return cur;
    cur = cur.parentElement;
  }
  return null;
}

function hideOverlayElement(el) {
  if (!el || !isTopLevelOverlay(el)) return;
  stopCameraStreams(el);
  el.classList.add('hidden');
  el.classList.remove('flex');
}

function forceCloseModal(specificOverlay = null) {
  if (specificOverlay && isTopLevelOverlay(specificOverlay)) {
    hideOverlayElement(specificOverlay);
    if (/scan|qr|barcode/i.test(specificOverlay.id || '')) stopScannerSafe();
    if (specificOverlay.id === 'app-modal') {
      try { Utils.closeModal?.(); } catch (_) {}
    }
    return;
  }
  try { Utils.closeModal?.(); } catch (_) {}
  ['app-modal', 'scanner-modal', 'qr-modal', 'barcode-modal'].forEach(id => hideOverlayElement(document.getElementById(id)));
  stopScannerSafe();
}

function openMobileDrawer() {
  const dr = document.getElementById('mobile-drawer');
  if (dr) dr.classList.remove('hidden');
}

function closeMobileDrawer() {
  const dr = document.getElementById('mobile-drawer');
  if (dr) dr.classList.add('hidden');
}

function toggleSidebarMinimized() {
  sidebarMinimized = !sidebarMinimized;
  localStorage.setItem(SIDEBAR_MINI_KEY, sidebarMinimized ? '1' : '0');
  applySidebarMinimizedState();
}

function applySidebarMinimizedState() {
  const sidebar = document.getElementById('sidebar');
  const toggleBtn = document.getElementById('btn-toggle-sidebar');
  if (sidebar) sidebar.classList.toggle('sidebar-minimized', sidebarMinimized);
  if (toggleBtn) {
    toggleBtn.innerHTML = sidebarMinimized
      ? '<i class="fa-solid fa-angles-right text-xs"></i>'
      : '<i class="fa-solid fa-angles-left text-xs"></i>';
    toggleBtn.title = sidebarMinimized ? 'Expand Menu' : 'Minimize Menu';
  }
}

function initSidebarMinimizeControl() {
  const sidebar = document.getElementById('sidebar');
  if (sidebar) {
    const brandHeader = sidebar.firstElementChild;
    if (brandHeader) brandHeader.classList.add('sb-brand-row');
    const brandTextWrap = sidebar.querySelector('#sidebar-company-name')?.parentElement;
    if (brandTextWrap) brandTextWrap.classList.add('sb-hide-mini');
    const footerUserWrap = sidebar.querySelector('#current-user-label')?.parentElement;
    if (footerUserWrap) footerUserWrap.classList.add('sb-hide-mini');
  }

  let topBtn = document.getElementById('btn-toggle-sidebar');
  const pageTitle = document.getElementById('page-title');
  if (!topBtn && pageTitle) {
    topBtn = document.createElement('button');
    topBtn.id = 'btn-toggle-sidebar';
    topBtn.type = 'button';
    topBtn.className = 'hidden md:inline-flex items-center justify-center w-8 h-8 rounded-lg border border-slate-200 text-slate-600 hover:bg-slate-100 hover:text-blue-600 shrink-0 transition';
    pageTitle.parentElement.insertBefore(topBtn, pageTitle);
  }
  if (topBtn) topBtn.onclick = toggleSidebarMinimized;

  const sideBtn = document.getElementById('btn-sidebar-collapse');
  if (sideBtn) sideBtn.onclick = toggleSidebarMinimized;

  applySidebarMinimizedState();
}

async function refreshWmsBadges() {
  if (!hasPerm('wms')) {
    wmsBadgeCounts = { inbound: 0, outbound: 0, openPicklists: 0, dailyNew: 0, total: 0 };
    return wmsBadgeCounts;
  }
  try {
    const [allWhs, purchases, sales, picklists, wmsLogs] = await Promise.all([
      DB.getAll('warehouses').catch(() => []),
      DB.getAll('purchases').catch(() => []),
      DB.getAll('sales').catch(() => []),
      DB.getAll('picklists').catch(() => []),
      DB.getAll('wmsLogs').catch(() => [])
    ]);
    const allowedWhs = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(allWhs) : allWhs;
    const agg = { inbound: 0, outbound: 0, openPicklists: 0, dailyNew: 0, total: 0 };
    for (const w of allowedWhs) {
      const c = WMSEngine.getUnreadCounts({ whId: w.id, purchases, sales, picklists, wmsLogs });
      agg.inbound += c.inbound;
      agg.outbound += c.outbound;
      agg.openPicklists += c.openPicklists;
      agg.dailyNew += c.dailyNew;
      agg.total += c.total;
    }
    wmsBadgeCounts = agg;
    renderSidebar();
  } catch (_) {}
  return wmsBadgeCounts;
}

window.ERP = {
  version: APP_VERSION,
  currentEmployee: null,
  pendingOrderExplosion: null,
  hasPerm,
  canEditDelete: () => {
    const e = window.ERP.currentEmployee;
    return !e || (e.permissions || []).includes('all') || e.canEditDelete === true;
  },
  canViewCost: () => {
    const e = window.ERP.currentEmployee;
    return !e || (e.permissions || []).includes('all') || e.viewCostPrice === true;
  },
  canViewMargin: () => {
    const e = window.ERP.currentEmployee;
    return !e || (e.permissions || []).includes('all') || e.viewGPMargin === true;
  },
  canViewPnL: () => {
    const e = window.ERP.currentEmployee;
    return !e || (e.permissions || []).includes('all') || e.viewPnL === true;
  },
  closeModal: () => forceCloseModal(),
  navigate: (route) => navigate(route),
  refreshHeader: () => syncBrandAndCurrencies(),
  reloadHeader: () => syncBrandAndCurrencies(),
  refreshWmsBadges: () => refreshWmsBadges()
};

function isStandalonePWA() {
  return window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
}

function updateInstallButtonState() {
  const btn = document.getElementById('btn-install-pwa');
  if (!btn) return;
  if (isStandalonePWA()) {
    btn.classList.add('hidden');
    return;
  }
  btn.classList.remove('hidden');
  btn.onclick = async () => {
    if (deferredInstallPrompt) {
      deferredInstallPrompt.prompt();
      const choice = await deferredInstallPrompt.userChoice;
      if (choice?.outcome === 'accepted') {
        deferredInstallPrompt = null;
        btn.classList.add('hidden');
      }
    } else {
      Utils.toast('Browser Address Bar ရှိ Install icon (သို့) Menu -> Install App ကို နှိပ်၍ ထည့်သွင်းနိုင်ပါသည်။', 'info');
    }
  };
}

function saveBrandCache(brand) {
  if (!brand) return;
  lastKnownBrand = brand;
  try { localStorage.setItem(BRAND_CACHE_KEY, JSON.stringify(brand)); } catch (_) {}
}

function applyCachedBrand() {
  try {
    const raw = localStorage.getItem(BRAND_CACHE_KEY);
    if (raw) {
      const b = JSON.parse(raw);
      lastKnownBrand = b;
      Utils.applyBrandIdentity(b);
      return;
    }
  } catch (_) {}
  if (lastKnownBrand) Utils.applyBrandIdentity(lastKnownBrand);
}

function getItemBadgeCount(it) {
  if (it.wmsTab === 'inbound') return wmsBadgeCounts.inbound;
  if (it.wmsTab === 'outbound') return wmsBadgeCounts.outbound;
  if (it.wmsTab === 'daily') return wmsBadgeCounts.dailyNew;
  return 0;
}

function buildGroupMenuHtml() {
  const htmlParts = [];
  for (const g of MENU_GROUPS) {
    const visibleItems = g.items.filter(it => hasPerm(it.perm));
    if (!visibleItems.length) continue;

    const isActiveGrp = visibleItems.some(it => {
      if (it.id === currentRoute) return true;
      if (g.isWmsMain && currentRoute === 'wms' && it.wmsTab === activeWmsSubTab) return true;
      return false;
    });
    const isOpen = !!g.open;
    const grpBtnCls = isActiveGrp || isOpen
      ? 'bg-blue-950/70 text-white border border-blue-700/60 shadow-sm'
      : 'bg-slate-900/50 text-slate-200 border border-slate-800/90 hover:bg-slate-800/80';

    const mainBadge = g.isWmsMain && wmsBadgeCounts.total > 0
      ? `<span class="px-1.5 py-0.5 text-[10px] font-extrabold rounded-full bg-rose-600 text-white sb-hide-mini">${wmsBadgeCounts.total}</span>`
      : '';

    const itemsHtml = visibleItems.map(it => {
      const active = it.id === currentRoute || (g.isWmsMain && currentRoute === 'wms' && it.wmsTab === activeWmsSubTab);
      const btnCls = active
        ? 'bg-blue-600 text-white font-bold shadow-md shadow-blue-600/30'
        : 'text-slate-400 hover:text-white hover:bg-slate-800/70';
      const icoCls = active ? 'text-white' : 'text-slate-400';
      const cnt = getItemBadgeCount(it);
      const itemBadge = cnt > 0
        ? `<span class="ml-auto px-1.5 py-0.2 text-[10px] font-extrabold rounded-full ${active ? 'bg-white text-blue-700' : 'bg-amber-500 text-slate-950'} sb-hide-mini">${cnt}</span>`
        : '';

      return '<button type="button" data-route="' + it.id + '" title="' + lbl(it) + '" class="w-full flex items-center gap-3 px-3.5 py-2.5 rounded-xl text-[13px] transition ' + btnCls + '">'
        + '<i class="fa-solid ' + it.icon + ' w-4 text-center shrink-0 ' + icoCls + '"></i>'
        + '<span class="truncate sb-hide-mini">' + lbl(it) + '</span>'
        + itemBadge + '</button>';
    }).join('');

    htmlParts.push(
      '<div class="mb-2">'
      + '<button type="button" data-grp-toggle="' + g.id + '" title="' + lbl(g) + '" class="w-full flex items-center justify-between px-3.5 py-2.5 rounded-2xl text-[13px] font-bold transition ' + grpBtnCls + '">'
      + '<span class="flex items-center gap-3 min-w-0"><i class="fa-solid ' + g.icon + ' w-4 text-center shrink-0 text-blue-400"></i><span class="truncate sb-hide-mini">' + lbl(g) + '</span></span>'
      + '<span class="flex items-center gap-1.5 shrink-0">' + mainBadge
      + '<i class="fa-solid ' + (isOpen ? 'fa-chevron-down' : 'fa-chevron-right') + ' text-[11px] text-slate-400 sb-hide-mini"></i></span>'
      + '</button>'
      + '<div data-grp-body="' + g.id + '" class="mt-1.5 ml-4 pl-3 border-l border-slate-700/80 space-y-1 ' + (isOpen ? '' : 'hidden') + '">'
      + itemsHtml
      + '</div></div>'
    );
  }
  return htmlParts.join('');
}

function buildBottomNavHtml() {
  const quickIds = ['dashboard', 'wms-inbound', 'sales', 'purchases', 'product-ledger'];
  const items = quickIds
    .map(id => {
      const grp = MENU_GROUPS.find(g => g.items.some(i => i.id === id));
      return grp?.items.find(i => i.id === id);
    })
    .filter(Boolean)
    .filter(it => hasPerm(it.perm));

  if (!items.length) return '';
  return '<div class="grid grid-cols-' + items.length + ' gap-1 px-2 py-1.5">'
    + items.map(it => {
      const active = it.id === currentRoute;
      return '<button type="button" data-route="' + it.id + '" class="flex flex-col items-center justify-center py-1 rounded-lg text-[10px] font-semibold '
        + (active ? 'text-blue-600 bg-blue-50 font-bold' : 'text-slate-500 hover:text-slate-800') + '">'
        + '<i class="fa-solid ' + it.icon + ' text-sm mb-0.5"></i>'
        + '<span class="truncate max-w-full">' + lbl(it).split(' ')[0] + '</span></button>';
    }).join('')
    + '</div>';
}

function bindNavEvents(container) {
  container.querySelectorAll('[data-grp-toggle]').forEach(btn => {
    btn.onclick = () => {
      const targetId = btn.dataset.grpToggle;
      const targetGrp = MENU_GROUPS.find(x => x.id === targetId);
      if (!targetGrp) return;

      if (sidebarMinimized && container.id === 'desktop-nav') {
        sidebarMinimized = false;
        localStorage.setItem(SIDEBAR_MINI_KEY, '0');
        applySidebarMinimizedState();
        MENU_GROUPS.forEach(g => { g.open = (g.id === targetId); });
        renderSidebar();
        return;
      }

      const willOpen = !targetGrp.open;
      MENU_GROUPS.forEach(g => { g.open = (g.id === targetId) ? willOpen : false; });
      renderSidebar();
    };
  });

  container.querySelectorAll('[data-route]').forEach(btn => {
    btn.onclick = () => {
      closeMobileDrawer();
      navigate(btn.dataset.route);
    };
  });
}

function renderSidebar() {
  const groupHtml = buildGroupMenuHtml();
  for (const nav of getAllEls('desktop-nav', 'mobile-drawer-nav')) {
    nav.innerHTML = groupHtml;
    bindNavEvents(nav);
  }

  const bnav = document.getElementById('mobile-bottom-nav');
  if (bnav) {
    bnav.innerHTML = buildBottomNavHtml();
    bindNavEvents(bnav);
  }
}

async function navigate(routeId) {
  const target = ROUTES[routeId] ? routeId : 'dashboard';
  const cfg = ROUTES[target];
  currentRoute = target;
  if (cfg.wmsTab) activeWmsSubTab = cfg.wmsTab;

  const parent = MENU_GROUPS.find(g => g.items.some(i => i.id === target));
  if (parent) {
    MENU_GROUPS.forEach(g => { g.open = (g.id === parent.id); });
  }
  renderSidebar();

  const titleEl = document.getElementById('page-title');
  if (titleEl) titleEl.textContent = lbl(cfg);

  const main = document.getElementById('main-content');
  if (!main) return;

  main.innerHTML = '<div class="card p-10 text-center text-slate-400 text-xs">'
    + '<i class="fa-solid fa-spinner fa-spin text-blue-600 text-lg mb-2"></i>'
    + '<div>Loading ' + lbl(cfg) + '...</div></div>';

  try {
    const mod = await import(cfg.file);
    const renderFn = mod[cfg.fn] || (cfg.altFn && mod[cfg.altFn]) || mod.renderSettings || mod.renderConsignment || mod.default;
    if (typeof renderFn !== 'function') throw new Error('Export "' + cfg.fn + '" not found in ' + cfg.file);
    main.innerHTML = '';
    if (cfg.tab && renderFn.length >= 2) await renderFn(main, cfg.tab);
    else await renderFn(main);
    DB.updateSyncBadge?.();
  } catch (err) {
    console.error('Module load error:', err);
    main.innerHTML = '<div class="card p-10 text-center text-rose-600 text-sm font-semibold">'
      + 'Module error (' + cfg.file + '): ' + err.message + '</div>';
  }
}

async function syncBrandAndCurrencies() {
  try {
    const settingsList = await DB.getAll('settings');
    const s = settingsList[0] || {};
    const brand = { companyName: s.companyName || 'SmartBiz ERP', logoUrl: s.logoUrl || '' };
    saveBrandCache(brand);
    Utils.applyBrandIdentity(brand);

    const currencies = Array.isArray(s.currencies) && s.currencies.length
      ? s.currencies
      : [{ code: 'MMK', symbol: 'Ks', rate: 1 }, { code: 'USD', symbol: '$', rate: 4500 }, { code: 'THB', symbol: '฿', rate: 130 }];

    const curSel = document.getElementById('currency-switcher');
    if (curSel) {
      const prev = curSel.value || s.baseCurrency || currencies[0].code;
      const validPrev = currencies.some(c => c.code === prev) ? prev : (s.baseCurrency || currencies[0].code);
      curSel.innerHTML = currencies.map(c =>
        '<option value="' + c.code + '"' + (c.code === validPrev ? ' selected' : '') + '>' + c.code + '</option>'
      ).join('');
      Utils.setCurrencies(currencies, s.baseCurrency || currencies[0].code);
      Utils.setActiveCurrency(validPrev);
    }
  } catch (_) {}
}

function updateSidebarUserDisplay(emp) {
  const displayName = (emp?.name && !/^admin(\s*owner)?$/i.test(emp.name.trim()))
    ? emp.name
    : (emp?.email || emp?.name || 'Admin');
  const displayRole = emp?.tier || 'Owner / Admin';

  const uName = getEl('current-user-label', 'user-name');
  const uRole = getEl('current-tier-label', 'user-role');
  if (uName) { uName.textContent = displayName; uName.title = emp?.email || displayName; }
  if (uRole) uRole.textContent = displayRole;
}

async function openGlobalSearch() {
  const [products, sales, customers, deliveries, serials, bins] = await Promise.all([
    DB.getAll('products'), DB.getAll('sales'), DB.getAll('customers'),
    DB.getAll('deliveries'), DB.getAll('serials'), DB.getAll('warehouseBins').catch(() => [])
  ]);

  Utils.openModal('Quick Search (Ctrl+K)',
    '<div class="space-y-3">'
    + '<input id="gs-input" class="input-field text-sm" placeholder="Search SKU, Bin Code, Serial, Invoice, Member Code, Waybill..." autofocus />'
    + '<div id="gs-results" class="max-h-80 overflow-y-auto divide-y text-xs"></div>'
    + '</div>', 'md');

  const inp = document.getElementById('gs-input');
  const box = document.getElementById('gs-results');

  const runSearch = () => {
    const q = inp.value.trim().toLowerCase();
    const has = (...vals) => vals.join(' ').toLowerCase().includes(q);
    const hits = [];

    Object.entries(ROUTES).forEach(([id, r]) => {
      if (!q || has(r.en, r.my, id)) hits.push({ badge: 'Menu', label: lbl(r), sub: id, route: id });
    });

    if (q) {
      bins.filter(b => has(b.code, b.zone, b.rack, b.warehouseName)).slice(0, 5)
        .forEach(b => hits.push({ badge: 'WMS Bin', label: b.code, sub: (b.warehouseName || '') + ' • Z:' + (b.zone || '-'), route: 'wms-bins' }));
      products.filter(p => has(p.sku, p.name, p.barcode)).slice(0, 5)
        .forEach(p => hits.push({ badge: 'Product', label: p.name, sub: (p.sku || '') + ' • ' + Utils.formatMoney(p.price), route: 'products' }));
      serials.filter(s => has(s.serialNo, s.batchNo, s.productName)).slice(0, 5)
        .forEach(s => hits.push({ badge: 'Serial', label: s.serialNo, sub: (s.productName || '') + ' • ' + (s.status || ''), route: 'serials' }));
      sales.filter(s => has(s.invoiceNo, s.customerName)).slice(0, 5)
        .forEach(s => hits.push({ badge: 'Sales', label: s.invoiceNo, sub: (s.customerName || '') + ' • ' + Utils.formatMoney(s.grandTotal), route: 'sales' }));
      customers.filter(c => has(c.name, c.phone, c.memberCode)).slice(0, 5)
        .forEach(c => hits.push({ badge: 'Member', label: c.name, sub: (c.memberCode || c.phone || '-') + ' • ' + Number(c.pointsBalance || 0) + ' pts', route: 'customers' }));
      deliveries.filter(d => has(d.deliveryNo, d.trackingNo, d.refDocNo)).slice(0, 5)
        .forEach(d => hits.push({ badge: 'Delivery', label: d.deliveryNo, sub: (d.refDocNo || '-') + ' • ' + (d.status || ''), route: 'deliveries' }));
    }

    if (!hits.length) {
      box.innerHTML = '<div class="p-6 text-center text-slate-400">No matches found.</div>';
      return;
    }

    box.innerHTML = hits.slice(0, 20).map((h, i) =>
      '<button type="button" data-gs-idx="' + i + '" class="w-full text-left px-3 py-2 hover:bg-blue-50 flex justify-between items-center gap-2">'
      + '<div><div class="font-bold text-slate-800">' + h.label + '</div>'
      + '<div class="text-[11px] text-slate-400">' + h.sub + '</div></div>'
      + '<span class="badge bg-slate-100 text-slate-600">' + h.badge + '</span></button>'
    ).join('');

    box.querySelectorAll('[data-gs-idx]').forEach(b => {
      b.onclick = () => {
        const hit = hits[Number(b.dataset.gsIdx)];
        forceCloseModal();
        if (hit?.route) navigate(hit.route);
      };
    });
  };

  inp.oninput = Utils.debounce ? Utils.debounce(runSearch, 160) : runSearch;
  runSearch();
  setTimeout(() => inp.focus(), 50);
}

function applyLanguage(nextLang) {
  const normalized = (nextLang === 'my' || nextLang === 'mm') ? 'my' : 'en';
  i18n.setLang?.(normalized);
  const langLabel = document.getElementById('lang-label');
  const langBtn = document.getElementById('lang-toggle');
  if (langLabel) langLabel.textContent = normalized === 'en' ? 'မြန်မာ' : 'EN';
  if (langBtn) langBtn.title = normalized === 'en' ? 'မြန်မာဘာသာသို့ ပြောင်းရန်' : 'Switch to English';
}

function bindGlobalModalClose() {
  if (document.body.dataset.modalCloseBound) return;
  document.body.dataset.modalCloseBound = '1';

  let pointerDownOverlay = null;

  const isFormOverlay = (overlay) => !!overlay?.querySelector('form');
  const clearDirty = (overlay) => { if (overlay) delete overlay.dataset.dirty; };
  const confirmCloseIfDirty = (overlay) => {
    if (overlay?.dataset?.dirty === '1') {
      return confirm('မသိမ်းရသေးသည့် အချက်အလက်များ ရှိနေပါသည်။ ပိတ်လိုက်မှာ သေချာပါသလား?');
    }
    return true;
  };

  // Form ထဲ စာရိုက်/ပြောင်းလဲလိုက်တာနဲ့ dirty flag မှတ်ထားမည်
  const markDirty = (e) => {
    const overlay = findEnclosingOverlay(e.target);
    if (overlay && isFormOverlay(overlay)) overlay.dataset.dirty = '1';
  };
  document.addEventListener('input', markDirty, true);
  document.addEventListener('change', markDirty, true);

  // Save (Submit) နှိပ်လိုက်ရင် dirty flag ကို ပြန်ဖြုတ်ပေးမည်
  document.addEventListener('submit', (e) => {
    clearDirty(findEnclosingOverlay(e.target));
  }, true);

  // Drag-out ကြောင့် မပိတ်စေရန် pointerdown စမှတ်ကို မှတ်ထားမည်
  document.addEventListener('pointerdown', (e) => {
    pointerDownOverlay = isTopLevelOverlay(e.target) ? e.target : null;
  }, true);

  document.addEventListener('click', (e) => {
    // 1. Backdrop (Modal အပြင်ဘက်) ကို နှိပ်မိခြင်း
    if (isTopLevelOverlay(e.target) && !e.target.classList.contains('hidden')) {
      const clickedSameBackdrop = pointerDownOverlay === e.target;
      pointerDownOverlay = null;
      // Form ပါနေတဲ့ Modal (SO, PO စသည်) ဆိုရင် အပြင်ဘက်နှိပ်မိရုံနဲ့ လုံးဝမပိတ်ပါ
      if (!clickedSameBackdrop || isFormOverlay(e.target)) {
        e.preventDefault();
        e.stopPropagation();
        return;
      }
      clearDirty(e.target);
      forceCloseModal(e.target);
      return;
    }

    // 2. X သို့မဟုတ် Cancel ခလုတ်ကို နှိပ်ခြင်း
    const btn = e.target.closest('button, [data-close-modal]');
    if (!btn) return;

    const overlay = findEnclosingOverlay(btn);
    if (!overlay || overlay.classList.contains('hidden')) return;

    const txt = (btn.textContent || '').trim();
    const isCloseBtn =
      /close/i.test(btn.id || '') ||
      btn.hasAttribute('data-close-modal') ||
      btn.classList.contains('modal-close') ||
      !!btn.querySelector('.fa-xmark, .fa-times, .fa-close') ||
      /^[×✕x]$/i.test(txt) ||
      /^cancel$/i.test(txt);

    if (isCloseBtn) {
      e.preventDefault();
      if (!confirmCloseIfDirty(overlay)) {
        e.stopImmediatePropagation();
        e.stopPropagation();
        return;
      }
      clearDirty(overlay);
      forceCloseModal(overlay);
    }
  }, true);

  // 3. Escape ခလုတ်နှိပ်ခြင်း
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      closeMobileDrawer();
      document.querySelectorAll('.fixed.inset-0:not(.hidden)').forEach(m => {
        if (!isTopLevelOverlay(m)) return;
        if (!confirmCloseIfDirty(m)) return;
        clearDirty(m);
        forceCloseModal(m);
      });
    }
  });
}

function bindTopbarAndPWA() {
  bindGlobalModalClose();
  updateInstallButtonState();
  initSidebarMinimizeControl();

  const menuBtn = document.getElementById('mobile-menu-btn');
  const drClose = document.getElementById('mobile-drawer-close');
  const drBackdrop = document.getElementById('mobile-drawer-backdrop');
  if (menuBtn) menuBtn.onclick = openMobileDrawer;
  if (drClose) drClose.onclick = closeMobileDrawer;
  if (drBackdrop) drBackdrop.onclick = closeMobileDrawer;

  const syncBtn = document.getElementById('btn-sync');
  if (syncBtn) {
    syncBtn.onclick = async () => {
      try {
        syncBtn.disabled = true;
        const icon = syncBtn.querySelector('i');
        if (icon) icon.classList.add('fa-spin');
        await DB.forceSyncAll();
        await syncBrandAndCurrencies();
        await refreshWmsBadges();
        await navigate(currentRoute);
        Utils.toast('Synced latest data from Cloud!');
      } catch (err) {
        Utils.toast('Sync error: ' + err.message, 'error');
      } finally {
        syncBtn.disabled = false;
        const icon = syncBtn.querySelector('i');
        if (icon) icon.classList.remove('fa-spin');
      }
    };
  }

  const curSel = document.getElementById('currency-switcher');
  if (curSel) {
    curSel.onchange = () => {
      Utils.setActiveCurrency(curSel.value);
      navigate(currentRoute);
    };
  }

  const langBtn = document.getElementById('lang-toggle');
  if (langBtn) {
    applyLanguage(isMy() ? 'my' : 'en');
    langBtn.onclick = () => {
      applyLanguage(isMy() ? 'en' : 'my');
      renderSidebar();
      navigate(currentRoute);
    };
  }

  const searchBtn = document.getElementById('btn-global-search');
  if (searchBtn) searchBtn.onclick = openGlobalSearch;
  window.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      openGlobalSearch();
    }
  });

  const doLogout = async () => {
    if (!confirm('Sign out of SmartBiz ERP?')) return;
    closeMobileDrawer();
    const savedBrand = lastKnownBrand;
    await DB.clearCache?.();
    saveBrandCache(savedBrand);
    if (Auth.logout) await Auth.logout();
    applyCachedBrand();
  };

  const logoutBtn = document.getElementById('btn-logout');
  const mobLogoutBtn = document.getElementById('mobile-logout-btn');
  if (logoutBtn) logoutBtn.onclick = doLogout;
  if (mobLogoutBtn) mobLogoutBtn.onclick = doLogout;
}

async function startApp(employee) {
  window.ERP.currentEmployee = employee || {
    name: 'Admin Owner', tier: 'Owner / Admin', permissions: ['all'],
    allowedWarehouses: ['all'],
    canEditDelete: true, viewCostPrice: true, viewPnL: true, viewGPMargin: true
  };

  applyLanguage(isMy() ? 'my' : 'en');
  updateSidebarUserDisplay(window.ERP.currentEmployee);
  await syncBrandAndCurrencies();
  bindTopbarAndPWA();
  await refreshWmsBadges();

  const firstRoute = hasPerm('dashboard')
    ? 'dashboard'
    : (MENU_GROUPS.flatMap(g => g.items).find(i => hasPerm(i.perm))?.id || 'dashboard');
  await navigate(firstRoute);
}

document.addEventListener('DOMContentLoaded', () => {
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
  bindGlobalModalClose();
  applyCachedBrand();
  if (Auth && typeof Auth.init === 'function') {
    Auth.init((emp) => startApp(emp));
  } else {
    startApp(null);
  }
});
// === END OF app.js ===
