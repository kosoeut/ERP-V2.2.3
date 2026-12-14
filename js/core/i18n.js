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
    set_company: "Company & Logo", set_users: "Users, Tiers & Access", set_telegram: "Telegram Alerts",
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
    set_company: "ကုမ္ပဏီနှင့် Logo", set_users: "ဝန်ထမ်းနှင့် ခွင့်ပြုချက်", set_telegram: "Telegram အသိပေးချက်",
    set_categories: "ကုန်ပစ္စည်းအမျိုးအစား (၃ ဆင့်)", set_exp_cats: "အသုံးစရိတ်အမျိုးအစား", set_payments: "ငွေပေးချေနည်းလမ်း",
    set_tax: "အခွန်နှုန်းထား (Tax)", set_terms: "ငွေချေစည်းကမ်း", set_tiers: "ဈေးနှုန်းအဆင့် (Tiers)",
    set_loyalty: "Member နှင့် Points စနစ်", set_promotions: "ပရိုမိုးရှင်း နှင့် Points", set_warehouses: "ဂိုဒေါင်/ဆိုင်ခွဲများ",
    set_print: "ပရင့် နှင့် ဘားကုတ်ပုံစံ", set_activity: "လုပ်ဆောင်ချက်မှတ်တမ်း", set_backup: "Backup နှင့် ငွေကြေး",
    save: "သိမ်းမည်", cancel: "ပယ်ဖျက်မည်", edit: "ပြင်မည်", delete: "ဖျက်မည်", print: "ပရင့်ထုတ်မည်",
    export_excel: "Excel ထုတ်မည်", import_excel: "Excel သွင်းမည်"
  }
};

export const i18n = {
  lang: localStorage.getItem('erp_lang') || 'en',
  t(key) { return translations[this.lang]?.[key] || translations.en[key] || key; },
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