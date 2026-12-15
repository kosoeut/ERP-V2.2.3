const translations = {
  en: {
    cat_overview: "Overview & Reports", cat_sales: "Sales & Delivery", cat_purchase: "Purchasing",
    cat_inventory: "Inventory & BOM", cat_consign: "Consignment", cat_accounts: "Accounts & Finance",
    cat_settings: "Settings & Admin",
    dashboard: "Interactive Dashboard", reports: "Report Center",
    sales: "Sales Orders", quotations: "Quotations", picklists: "Picklists & Packing", deliveries: "Delivery & Dispatch",
    sales_returns: "Sales Returns", customers: "Customers & Members",
    purchases: "Purchase Orders", purchase_returns: "Purchase Returns", suppliers: "Suppliers",
    products: "Products Setup", inventory: "Stock Control & FIFO", transfers: "Stock Transfer",
    adjustments: "Stock Adjustment", serials: "Serials & Warranty", bom: "BOM & Production",
    consign_in: "Consignment In", consign_out: "Consignment Out",
    cashbook: "Cashbook & Closing", accounts: "A/R, A/P & Payments", expenses: "Operating Expenses",
    set_company: "Company & Logo", set_doc_numbers: "Document No.", set_users: "Users, Tiers & Access", set_telegram: "Telegram Alerts",
    set_categories: "3-Layer Categories", set_exp_cats: "Expense Categories", set_payments: "Payment Methods",
    set_tax: "Tax Tiers", set_terms: "Payment Terms", set_tiers: "Price Tiers",
    set_loyalty: "Member & Loyalty", set_promotions: "Promotions & Points", set_warehouses: "Locations / Warehouses",
    set_print: "Print & Barcode", set_activity: "Activity Log", set_backup: "Backup & Currencies",
    save: "Save", cancel: "Cancel", edit: "Edit", delete: "Delete", print: "Print",
    export_excel: "Export Excel", import_excel: "Import Excel"
  },
  my: {
    cat_overview: "ပင်မနှင့် အစီရင်ခံစာ", cat_sales: "အရောင်းနှင့် ပို့ဆောင်ရေး", cat_purchase: "အဝယ်စီမံခန့်ခွဲမှု",
    cat_inventory: "ကုန်လက်ကျန်နှင့် BOM", cat_consign: "အပ်ကုန်စာရင်း", cat_accounts: "ငွေစာရင်းနှင့် ဘဏ္ဍာရေး",
    cat_settings: "စနစ်ဆက်တင်များ",
    dashboard: "BI ဒက်ရှ်ဘုတ်", reports: "အစီရင်ခံစာစင်တာ",
    sales: "အရောင်းအော်ဒါ (Sales)", quotations: "ဈေးနှုန်းကမ်းလှမ်းလွှာ", picklists: "Picklist နှင့် ပစ္စည်းထုပ်ပိုးမှု", deliveries: "ပို့ဆောင်ရေး (Delivery)",
    sales_returns: "အရောင်းပြန်သွင်း", customers: "ဖောက်သည် နှင့် Member များ",
    purchases: "အဝယ်အော်ဒါ (PO)", purchase_returns: "အဝယ်ပြန်ပို့", suppliers: "ကုန်ပေးသွင်းသူများ",
    products: "ကုန်ပစ္စည်း Setup", inventory: "လက်ကျန်ထိန်းချုပ်မှု နှင့် FIFO", transfers: "ဂိုဒေါင်ပြောင်းရွှေ့",
    adjustments: "လက်ကျန်ညှိနှိုင်း", serials: "Serial နှင့် အာမခံ", bom: "BOM နှင့် ကုန်ထုတ်လုပ်မှု",
    consign_in: "အပ်ကုန်လက်ခံ", consign_out: "အပ်ကုန်ပေးပို့",
    cashbook: "ငွေစာရင်း နှင့် နေ့စဉ်ပိတ်စာရင်း", accounts: "ငွေစာရင်း (A/R & A/P)", expenses: "အသုံးစရိတ်များ",
    set_company: "ကုမ္ပဏီနှင့် Logo", set_doc_numbers: "စာရွက်စာတမ်းနံပါတ်", set_users: "ဝန်ထမ်းနှင့် ခွင့်ပြုချက်", set_telegram: "Telegram အသိပေးချက်",
    set_categories: "ကုန်ပစ္စည်းအမျိုးအစား (၃ ဆင့်)", set_exp_cats: "အသုံးစရိတ်အမျိုးအစား", set_payments: "ငွေပေးချေနည်းလမ်း",
    set_tax: "အခွန်နှုန်းထား (Tax)", set_terms: "ငွေချေစည်းကမ်း", set_tiers: "ဈေးနှုန်းအဆင့် (Tiers)",
    set_loyalty: "Member နှင့် Points စနစ်", set_promotions: "ပရိုမိုးရှင်း နှင့် Points", set_warehouses: "ဂိုဒေါင်/ဆိုင်ခွဲများ",
    set_print: "ပရင့် နှင့် ဘားကုတ်ပုံစံ", set_activity: "လုပ်ဆောင်ချက်မှတ်တမ်း", set_backup: "Backup နှင့် ငွေကြေး",
    save: "သိမ်းမည်", cancel: "ပယ်ဖျက်မည်", edit: "ပြင်မည်", delete: "ဖျက်မည်", print: "ပရင့်ထုတ်မည်",
    export_excel: "Excel ထုတ်မည်", import_excel: "Excel သွင်းမည်"
  }
};

const alertPhrases = {
  "Saved!": "သိမ်းဆည်းပြီးပါပြီ!",
  "Updated!": "ပြင်ဆင်ပြီးပါပြီ!",
  "Deleted!": "ဖျက်ပြီးပါပြီ!",
  "Cancelled": "ပယ်ဖျက်လိုက်ပါပြီ",
  "Copied!": "ကူးယူပြီးပါပြီ!",
  "Company profile & logo saved!": "ကုမ္ပဏီအချက်အလက်နှင့် Logo သိမ်းဆည်းပြီးပါပြီ!",
  "Document No. setup saved!": "စာရွက်စာတမ်းနံပါတ် Setup သိမ်းဆည်းပြီးပါပြီ!",
  "User & Rights saved!": "ဝန်ထမ်းနှင့် ခွင့်ပြုချက်များ သိမ်းဆည်းပြီးပါပြီ!",
  "User profile removed & access disabled.": "ဝန်ထမ်းအကောင့်ကို ပိတ်သိမ်းဖယ်ရှားပြီးပါပြီ။",
  "Telegram settings saved!": "Telegram ဆက်တင်များ သိမ်းဆည်းပြီးပါပြီ!",
  "Default test message sent!": "Default စမ်းသပ်စာ ပေးပို့ပြီးပါပြီ!",
  "Sales test message sent!": "အရောင်းအဖွဲ့ စမ်းသပ်စာ ပေးပို့ပြီးပါပြီ!",
  "WMS test message sent!": "WMS ဂိုဒေါင် စမ်းသပ်စာ ပေးပို့ပြီးပါပြီ!",
  "Category saved!": "အမျိုးအစား သိမ်းဆည်းပြီးပါပြီ!",
  "Tax Tier saved!": "အခွန်နှုန်းထား သိမ်းဆည်းပြီးပါပြီ!",
  "Default Tax Tier updated!": "ပင်မအခွန်နှုန်းထား ပြောင်းလဲပြီးပါပြီ!",
  "Member & Loyalty settings saved!": "Member နှင့် Loyalty ဆက်တင်များ သိမ်းဆည်းပြီးပါပြီ!",
  "Customer App link copied!": "Customer App လင့်ခ်ကို ကူးယူပြီးပါပြီ!",
  "Document Print & Letterhead settings saved!": "ပရင့်နှင့် Letterhead ဆက်တင်များ သိမ်းဆည်းပြီးပါပြီ!",
  "Barcode Paper & Sticker setup saved!": "ဘားကုတ်စာရွက်နှင့် စတစ်ကာ ဆက်တင်များ သိမ်းဆည်းပြီးပါပြီ!",
  "At least one currency must remain": "အနည်းဆုံး ငွေကြေး (၁) မျိုး ကျန်ရှိရပါမည်",
  "Enter valid code and exchange rate": "မှန်ကန်သော ငွေကြေးကုတ်နှင့် လဲလှယ်နှုန်း ထည့်သွင်းပါ",
  "Enter Name and Email": "အမည်နှင့် အီးမေးလ် ထည့်သွင်းပါ",
  "Password must be at least 6 characters": "စကားဝှက်သည် အနည်းဆုံး စာလုံး ၆ လုံး ရှိရပါမည်",
  "Product saved!": "ကုန်ပစ္စည်း သိမ်းဆည်းပြီးပါပြီ!",
  "SKU and Product Name are required": "SKU နှင့် ကုန်ပစ္စည်းအမည် မဖြစ်မနေ ထည့်သွင်းပါ",
  "Shelf / Bin saved!": "စင် / Bin နေရာ သိမ်းဆည်းပြီးပါပြီ!",
  "Bin relocation completed!": "Bin နေရာရွှေ့ပြောင်းမှု ပြီးစီးပါပြီ!",
  "Create at least one Shelf/Bin first in the Sub-Locations tab.": "Sub-Locations Tab တွင် စင် / Bin အနည်းဆုံး (၁) ခု အရင်ဖန်တီးပါ။",
  "Enter at least one location field or Bin Code": "တည်နေရာအကွက် တစ်ခုခု သို့မဟုတ် Bin Code ထည့်သွင်းပါ",
  "Supplier name is required": "ကုန်ပေးသွင်းသူအမည် ထည့်သွင်းပါ",
  "Supplier payment recorded!": "ကုန်ပေးသွင်းသူသို့ ငွေပေးချေမှု မှတ်တမ်းတင်ပြီးပါပြီ!",
  "Select at least one item": "အနည်းဆုံး ပစ္စည်း (၁) မျိုး ရွေးချယ်ပါ",
  "Select a product first": "ကုန်ပစ္စည်း အရင်ရွေးချယ်ပါ",
  "Select at least one product with qty greater than 0": "အရေအတွက် 0 ထက်ကြီးသော ပစ္စည်း အနည်းဆုံး (၁) မျိုး ရွေးချယ်ပါ",
  "Enter valid amount": "မှန်ကန်သော ငွေပမာဏ ထည့်သွင်းပါ",
  "Enter return reason": "ပြန်ပို့ရသည့် အကြောင်းရင်း ထည့်သွင်းပါ",
  "Enter return qty": "ပြန်ပို့မည့် အရေအတွက် ထည့်သွင်းပါ",
  "No purchase orders available": "အဝယ်အော်ဒါ (PO) မရှိသေးပါ",
  "Purchase Order deleted!": "အဝယ်အော်ဒါ (PO) ကို ဖျက်ပြီးပါပြီ!",
  "Transfer deleted & reversed!": "လွှဲပြောင်းမှုကို ဖျက်ပြီး လက်ကျန်ပြန်ပေါင်းပြီးပါပြီ!",
  "Source and destination warehouses must be different": "ထွက်မည့်ဂိုဒေါင်နှင့် ဝင်မည့်ဂိုဒေါင် မတူညီရပါ",
  "Add at least one item with qty > 0": "အရေအတွက် 0 ထက်ကြီးသော ပစ္စည်း အနည်းဆုံး (၁) မျိုး ထည့်ပါ",
  "Please enter a reason for adjustment": "လက်ကျန်ညှိနှိုင်းရသည့် အကြောင်းရင်း ထည့်သွင်းပါ",
  "Add at least one line with qty > 0": "အရေအတွက် 0 ထက်ကြီးသော စာကြောင်း အနည်းဆုံး (၁) ကြောင်း ထည့်ပါ",
  "Adjustment deleted & reversed!": "လက်ကျန်ညှိနှိုင်းမှုကို ဖျက်ပြီး မူလအတိုင်း ပြန်ပြင်ပြီးပါပြီ!",
  "Need at least 1 product and 2 warehouses for transfer": "ဂိုဒေါင်ပြောင်းရွှေ့ရန် ပစ္စည်း အနည်းဆုံး (၁) မျိုးနှင့် ဂိုဒေါင် (၂) ခု လိုအပ်ပါသည်",
  "Add products and warehouses first": "ကုန်ပစ္စည်းနှင့် ဂိုဒေါင်များကို အရင်ထည့်သွင်းပါ",
  "BOM removed!": "BOM ဖွဲ့စည်းပုံကို ဖယ်ရှားပြီးပါပြီ!",
  "BOM Recipe saved!": "BOM Recipe သိမ်းဆည်းပြီးပါပြီ!",
  "Select a Finished / Bundle Product first": "ကုန်ချော / အတွဲပစ္စည်းကို အရင်ရွေးချယ်ပါ",
  "Add at least one component with qty greater than 0": "အရေအတွက် 0 ထက်ကြီးသော ပါဝင်ပစ္စည်း အနည်းဆုံး (၁) မျိုး ထည့်ပါ",
  "Cannot add the finished BOM product as its own component": "ကုန်ချောပစ္စည်းကိုယ်တိုင်ကို ပါဝင်ပစ္စည်းအဖြစ် ပြန်ထည့်၍မရပါ",
  "Select a warehouse": "ဂိုဒေါင် ရွေးချယ်ပါ",
  "Insufficient finished stock": "ကုန်ချောလက်ကျန် မလုံလောက်ပါ",
  "Serial assigned & warranty started!": "Serial သတ်မှတ်ပြီး အာမခံသက်တမ်း စတင်လိုက်ပါပြီ!",
  "Warranty claim logged!": "အာမခံ Claim မှတ်တမ်းတင်ပြီးပါပြီ!",
  "At least 1 item row is required": "အနည်းဆုံး ပစ္စည်း (၁) ကြောင်း ရှိရပါမည်",
  "Select a product and enter at least 1 serial number": "ပစ္စည်းရွေးချယ်ပြီး Serial နံပါတ် အနည်းဆုံး (၁) ခု ထည့်သွင်းပါ",
  "Already fully received": "ပစ္စည်းအားလုံး လက်ခံပြီးဖြစ်ပါသည်",
  "Already dispatched": "ပစ္စည်းအားလုံး ပို့ဆောင်ပြီးဖြစ်ပါသည်",
  "Scanner module not configured": "Scanner စနစ် ချိတ်ဆက်မထားပါ",
  "Product has no SKU or Barcode to print": "ပရင့်ထုတ်ရန် SKU သို့မဟုတ် Barcode မရှိပါ",
  "JsBarcode library not loaded": "JsBarcode စနစ် မဖွင့်နိုင်သေးပါ",
  "Local & IndexedDB cache cleared — next view fetches fresh data": "Cache ရှင်းလင်းပြီးပါပြီ — နောက်တစ်ကြိမ်တွင် ဒေတာအသစ်များ ဆွဲယူပါမည်"
};

const alertPatterns = [
  [/^Save failed:\s*(.+)$/i, "သိမ်းဆည်းမှု မအောင်မြင်ပါ: $1"],
  [/^Error:\s*(.+)$/i, "အမှားအယွင်း: $1"],
  [/^Transfer failed:\s*(.+)$/i, "လွှဲပြောင်းမှု မအောင်မြင်ပါ: $1"],
  [/^Adjustment failed:\s*(.+)$/i, "ညှိနှိုင်းမှု မအောင်မြင်ပါ: $1"],
  [/^Delete failed:\s*(.+)$/i, "ဖျက်သိမ်းမှု မအောင်မြင်ပါ: $1"],
  [/^Scanner error:\s*(.+)$/i, "စကင်နာ အမှားအယွင်း: $1"],
  [/^Telegram test failed:\s*(.+)$/i, "Telegram စမ်းသပ်ပေးပို့မှု မအောင်မြင်ပါ: $1"],
  [/^Login setup failed:\s*(.+)$/i, "Login အကောင့်ဖန်တီးမှု မအောင်မြင်ပါ: $1"],
  [/^Transfer\s+([A-Z0-9-]+)\s+saved!$/i, "လွှဲပြောင်းမှု $1 သိမ်းဆည်းပြီးပါပြီ!"],
  [/^Adjustment\s+([A-Z0-9-]+)\s+saved!$/i, "လက်ကျန်ညှိနှိုင်းမှု $1 သိမ်းဆည်းပြီးပါပြီ!"],
  [/^PO\s+([A-Z0-9-]+)\s+sent to WMS Inbound!$/i, "အဝယ်အော်ဒါ $1 ကို WMS Inbound သို့ ပို့ပြီးပါပြီ!"],
  [/^PO\s+([A-Z0-9-]+)\s+saved & received!$/i, "အဝယ်အော်ဒါ $1 သိမ်းဆည်းပြီး ကုန်လက်ခံပြီးပါပြီ!"],
  [/^Debit Note\s+([A-Z0-9-]+)\s+saved!$/i, "Debit Note $1 သိမ်းဆည်းပြီးပါပြီ!"],
  [/^Paid\s+(.+?)\s+to\s+(.+)!$/i, "$2 ထံသို့ $1 ပေးချေပြီးပါပြီ!"],
  [/^Supplier\s+"(.+)"\s+saved!$/i, "ကုန်ပေးသွင်းသူ \"$1\" သိမ်းဆည်းပြီးပါပြီ!"],
  [/^Deleted currency\s+(.+)$/i, "ငွေကြေး $1 ကို ဖျက်ပြီးပါပြီ"],
  [/^Currency\s+(.+)\s+saved!$/i, "ငွေကြေး $1 သိမ်းဆည်းပြီးပါပြီ!"],
  [/^(.+)\s+is now the Base Currency!$/i, "$1 ကို ပင်မငွေကြေး (Base Currency) အဖြစ် သတ်မှတ်ပြီးပါပြီ!"],
  [/^Deleted bin\s+(.+)$/i, "Bin $1 ကို ဖျက်ပြီးပါပြီ"],
  [/^Recorded\s+(.+?)\s+\((IN|OUT)\)!$/i, "$1 ($2) မှတ်တမ်းတင်ပြီးပါပြီ!"],
  [/^Recorded\s+(\d+)\s+items under\s+(.+?)\s+\((IN|OUT)\)!$/i, "ပစ္စည်း $1 မျိုးကို $2 ($3) ဖြင့် မှတ်တမ်းတင်ပြီးပါပြီ!"],
  [/^Received\s+(.+?)\s+into\s+(.+?)\s+& updated PO!$/i, "$1 ဖြင့် $2 သို့ လက်ခံပြီး PO ကို အပ်ဒိတ်လုပ်ပြီးပါပြီ!"],
  [/^Dispatched\s+(.+?)\s+& updated\s+(.+)!$/i, "$1 ဖြင့် ပို့ဆောင်ပြီး $2 ကို အပ်ဒိတ်လုပ်ပြီးပါပြီ!"],
  [/^Marked current items in\s+(.+?)\s+as seen!$/i, "$1 ရှိ စာရင်းအသစ်များကို ဖတ်ပြီးအဖြစ် မှတ်သားပြီးပါပြီ!"],
  [/^No stocked products in\s+(.+)$/i, "$1 တွင် လက်ကျန်ရှိသော ပစ္စည်းမရှိပါ"],
  [/^\+1 Qty:\s*(.+?)\s*\(Total:\s*(\d+)\)$/i, "+1 ခု: $1 (စုစုပေါင်း: $2)"],
  [/^\+1 Qty:\s*(.+)$/i, "+1 ခု: $1"],
  [/^Added:\s*(.+)$/i, "ထည့်ပြီးပါပြီ: $1"],
  [/^Added Component:\s*(.+)$/i, "ပါဝင်ပစ္စည်း ထည့်ပြီးပါပြီ: $1"],
  [/^Selected Finished Product:\s*(.+)$/i, "ကုန်ချောပစ္စည်း ရွေးပြီးပါပြီ: $1"],
  [/^Scanned:\s*(.+)$/i, "စကင်န်ဖတ်ပြီး: $1"],
  [/^Scanned barcode:\s*(.+)$/i, "ဘားကုတ် စကင်န်ဖတ်ပြီး: $1"],
  [/^Product not found for code:\s*(.+)$/i, "ကုတ်နံပါတ် \"$1\" နှင့် ကိုက်ညီသော ပစ္စည်းမတွေ့ပါ"],
  [/^Code\s+"(.+?)"\s+not found$/i, "ကုတ်နံပါတ် \"$1\" ရှာမတွေ့ပါ"],
  [/^Shortage:\s*(.+)$/i, "ကုန်ပစ္စည်း မလုံလောက်ပါ: $1"],
  [/^([A-Z0-9-]+)\s+completed!$/i, "$1 ပြီးစီးပါပြီ!"],
  [/^Work Order\s+([A-Z0-9-]+)\s+reversed!$/i, "Work Order $1 ကို ပြန်ဖျက်ပြီးပါပြီ!"],
  [/^Imported\s+(\d+)\s+BOM items!$/i, "BOM ပစ္စည်း $1 မျိုး သွင်းပြီးပါပြီ!"],
  [/^Registered\s+(\d+)\s+serial\(s\) across\s+(\d+)\s+item\(s\)!$/i, "ပစ္စည်း $2 မျိုးအတွက် Serial $1 ခု မှတ်ပုံတင်ပြီးပါပြီ!"],
  [/^Cache TTL updated to\s+(\d+)\s+minute\(s\)$/i, "Cache သက်တမ်းကို $1 မိနစ်သို့ ပြောင်းလဲပြီးပါပြီ"],
  [/^Deleted\s+(\d+)\s+demo record\(s\)! Reloading\.\.\.$/i, "Demo ဒေတာ $1 ခု ဖျက်ပြီးပါပြီ! ပြန်လည်ဖွင့်နေပါသည်..."]
];

export const i18n = {
  lang: localStorage.getItem('erp_lang') || 'en',
  t(key) { return translations[this.lang]?.[key] || translations.en[key] || key; },
  translateAlert(message) {
    const raw = String(message ?? '').trim();
    if (!raw || this.lang !== 'my') return String(message ?? '');
    if (translations.my[raw]) return translations.my[raw];
    if (alertPhrases[raw]) return alertPhrases[raw];
    for (const [rx, tpl] of alertPatterns) {
      if (rx.test(raw)) return raw.replace(rx, tpl);
    }
    return String(message ?? '');
  },
  setLang(next) {
    this.lang = next === 'my' || next === 'mm' ? 'my' : 'en';
    localStorage.setItem('erp_lang', this.lang);
    return this.lang;
  },
  setLanguage(next) {
    return this.setLang(next);
  },
  toggle() {
    return this.setLang(this.lang === 'en' ? 'my' : 'en');
  }
};
// === END OF i18n.js ===
