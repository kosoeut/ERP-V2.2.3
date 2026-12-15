import { USE_FIREBASE, firestore } from '../config/firebase-config.js';
import { collection, getDocs, doc, setDoc, deleteDoc, query, orderBy, limit } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

const IDB_NAME = 'smartbiz_erp_cache_v22';
const IDB_STORE = 'collections';
const DEFAULT_TTL_MS = 10 * 60 * 1000; // 10 minutes persistent local cache (Sync button refreshes anytime)
const DOCNO_CACHE_KEY = 'smartbiz_docno_cfg';

export const DEFAULT_DOC_NO_CONFIG = {
  INV: { label: 'Sales Invoice (SO)', prefix: 'INV-', nextNo: 1, digits: 4 },
  QT: { label: 'Quotation', prefix: 'QT-', nextNo: 1, digits: 4 },
  PO: { label: 'Purchase Order (PO)', prefix: 'PO-', nextNo: 1, digits: 4 },
  GRN: { label: 'Goods Received Note (GRN)', prefix: 'GRN-', nextNo: 1, digits: 4 },
  PICK: { label: 'Picklist', prefix: 'PICK-', nextNo: 1, digits: 4 },
  DO: { label: 'Delivery Order (DO)', prefix: 'DO-', nextNo: 1, digits: 4 },
  CN: { label: 'Sales Return (Credit Note)', prefix: 'CN-', nextNo: 1, digits: 4 },
  DN: { label: 'Purchase Return (Debit Note)', prefix: 'DN-', nextNo: 1, digits: 4 },
  TRF: { label: 'Stock Transfer', prefix: 'TRF-', nextNo: 1, digits: 4 },
  ADJ: { label: 'Stock Adjustment', prefix: 'ADJ-', nextNo: 1, digits: 4 },
  WO: { label: 'BOM Production (WO)', prefix: 'WO-', nextNo: 1, digits: 4 },
  UNB: { label: 'BOM Unbundle', prefix: 'UNB-', nextNo: 1, digits: 4 },
  'DIR-IN': { label: 'WMS Direct Receive (IN)', prefix: 'DIN-', nextNo: 1, digits: 4 },
  'DIR-OUT': { label: 'WMS Direct Dispatch (OUT)', prefix: 'DOUT-', nextNo: 1, digits: 4 }
};

function mergeDocNoConfig(rawCfg = {}) {
  const merged = {};
  for (const [k, def] of Object.entries(DEFAULT_DOC_NO_CONFIG)) {
    const cur = rawCfg?.[k] || {};
    merged[k] = {
      label: def.label,
      prefix: cur.prefix !== undefined ? String(cur.prefix) : def.prefix,
      nextNo: Math.max(1, Number(cur.nextNo) || def.nextNo),
      digits: Math.min(8, Math.max(1, Number(cur.digits) || def.digits))
    };
  }
  for (const [k, val] of Object.entries(rawCfg || {})) {
    if (!merged[k] && val && typeof val === 'object') {
      merged[k] = {
        label: val.label || k,
        prefix: String(val.prefix ?? `${k}-`),
        nextNo: Math.max(1, Number(val.nextNo) || 1),
        digits: Math.min(8, Math.max(1, Number(val.digits) || 4))
      };
    }
  }
  return merged;
}

function syncDocNoLocal(cfg) {
  try {
    localStorage.setItem(DOCNO_CACHE_KEY, JSON.stringify(mergeDocNoConfig(cfg)));
  } catch (_) {}
}

const BASE_DEFAULTS = {
  settings: [{
    id: 'main',
    companyName: 'SmartBiz ERP',
    phone: '',
    email: '',
    address: '',
    taxId: '',
    bankInfo: '',
    logoUrl: '',
    baseCurrency: 'MMK',
    docNoConfig: mergeDocNoConfig({}),
    currencies: [
      { code: 'MMK', symbol: 'Ks', rate: 1 },
      { code: 'USD', symbol: '$', rate: 4500 },
      { code: 'THB', symbol: '฿', rate: 130 }
    ],
    loyaltyConfig: {
      enabled: true,
      earnPerAmount: 1000,
      earnPoints: 1,
      pointValue: 10,
      minRedeemPoints: 10,
      maxRedeemPct: 50,
      tiers: [
        { id: 'mt_bronze', name: 'Bronze', minPoints: 0, multiplier: 1, color: '#b45309' },
        { id: 'mt_silver', name: 'Silver', minPoints: 500, multiplier: 1.25, color: '#475569' },
        { id: 'mt_gold', name: 'Gold', minPoints: 2000, multiplier: 1.5, color: '#ca8a04' },
        { id: 'mt_platinum', name: 'Platinum', minPoints: 5000, multiplier: 2, color: '#4f46e5' }
      ]
    },
    printConfig: {
      layout: 'a4_modern',
      paperSize: 'A4',
      customPaperWidthMm: 210,
      customPaperHeightMm: 297,
      marginTopMm: 8,
      marginBottomMm: 8,
      marginLeftMm: 10,
      marginRightMm: 10,
      letterheadMode: 'standard',
      letterheadBlankTopMm: 35,
      letterheadBannerUrl: '',
      letterheadBannerHeightMm: 32,
      accentColor: '#1e40af',
      fontSize: 12,
      logoHeight: 54,
      logoAlign: 'left',
      showLogo: true,
      showCompanyAddress: true,
      showCompanyContact: true,
      showTaxId: true,
      showBankInfo: true,
      showSignatures: true,
      headerNote: 'Thank you for your business!',
      footerNote: 'Goods sold are subject to company return policy.',
      termsText: '1. Please verify items upon delivery.\n2. Payment is due as per agreed payment terms.'
    }
  }],
  warehouses: [
    { id: 'wh_main', code: 'MWH', name: 'Main Warehouse', location: '', phone: '' }
  ],
  paymentMethods: [
    { id: 'pm_cash', name: 'Cash', type: 'Cash', accountNo: '-', active: true },
    { id: 'pm_kpay', name: 'KBZPay', type: 'Mobile Wallet', accountNo: '', active: true },
    { id: 'pm_bank', name: 'Bank Transfer', type: 'Bank', accountNo: '', active: true },
    { id: 'pm_cred', name: 'Credit Account', type: 'Credit', accountNo: 'A/R-A/P', active: true }
  ],
  taxTiers: [
    { id: 'tx_0', name: 'Tax Exempt (0%)', rate: 0, inclusive: false, active: true },
    { id: 'tx_5', name: 'Commercial Tax (5%)', rate: 5, inclusive: false, active: true }
  ],
  paymentTerms: [
    { id: 'pt_cod', name: 'Due on Receipt / COD', days: 0, note: '' },
    { id: 'pt_n15', name: 'Net 15 Days', days: 15, note: '' },
    { id: 'pt_n30', name: 'Net 30 Days', days: 30, note: '' }
  ],
  customerTiers: [
    { id: 'ct_reg', name: 'Regular', discountPct: 0, minSpend: 0 },
    { id: 'ct_vip', name: 'VIP Wholesale', discountPct: 10, minSpend: 0 }
  ]
};

const _memCache = new Map();
const _inFlight = new Map();
let _readsCount = 0;
let _idbPromise = null;

function fastClone(data) {
  if (typeof structuredClone === 'function') {
    try { return structuredClone(data); } catch (_) {}
  }
  return JSON.parse(JSON.stringify(data));
}

function openIDB() {
  if (_idbPromise) return _idbPromise;
  if (typeof indexedDB === 'undefined') return Promise.resolve(null);
  _idbPromise = new Promise((resolve) => {
    try {
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(IDB_STORE)) {
          db.createObjectStore(IDB_STORE, { keyPath: 'col' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch (_) {
      resolve(null);
    }
  });
  return _idbPromise;
}

async function idbGet(col) {
  const db = await openIDB();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(col);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => resolve(null);
    } catch (_) {
      resolve(null);
    }
  });
}

async function idbSet(col, rows) {
  const db = await openIDB();
  if (!db) return;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put({ col, rows, updatedAt: Date.now() });
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    } catch (_) {
      resolve();
    }
  });
}

async function idbClear(col = null) {
  const db = await openIDB();
  if (!db) return;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      if (col) store.delete(col);
      else store.clear();
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    } catch (_) {
      resolve();
    }
  });
}

function getCacheTtlMs() {
  const savedMin = Number(localStorage.getItem('erp_cache_ttl_min'));
  if (!Number.isNaN(savedMin) && savedMin >= 0) return savedMin * 60 * 1000;
  return DEFAULT_TTL_MS;
}

function updateReadsBadge() {
  const el = document.getElementById('sync-reads-count');
  if (el) el.textContent = String(_readsCount);
}

export const DB = {
  get readsCount() { return _readsCount; },

  getMergedDocNoConfig(rawCfg = {}) {
    return mergeDocNoConfig(rawCfg);
  },

  updateSyncBadge() {
    updateReadsBadge();
  },

  setCacheTtlMinutes(mins = 10) {
    localStorage.setItem('erp_cache_ttl_min', String(Math.max(0, Number(mins) || 0)));
  },

  getCacheStats() {
    let totalDocs = 0;
    const cols = [];
    _memCache.forEach((rows, col) => {
      totalDocs += rows.length;
      cols.push({ col, count: rows.length });
    });
    return {
      cachedCollections: _memCache.size,
      totalCachedDocs: totalDocs,
      readsThisSession: _readsCount,
      ttlMinutes: Math.round(getCacheTtlMs() / 60000),
      cols
    };
  },

  async clearCache(colName = null) {
    if (colName) {
      _memCache.delete(colName);
      await idbClear(colName);
    } else {
      _memCache.clear();
      await idbClear(null);
    }
  },

  async forceSyncAll() {
    _memCache.clear();
    await idbClear(null);
    await Promise.all(
      ['settings', 'warehouses', 'products', 'customers', 'sales', 'purchases'].map(c =>
        this.getAll(c, true).catch(() => [])
      )
    );
    updateReadsBadge();
  },

  async getAll(colName, forceRefresh = false) {
    if (!forceRefresh && _memCache.has(colName)) {
      const hit = _memCache.get(colName);
      if (colName === 'settings' && hit[0]?.docNoConfig) {
        syncDocNoLocal(hit[0].docNoConfig);
      }
      return fastClone(hit);
    }

    const inflightKey = `${colName}:${forceRefresh ? '1' : '0'}`;
    if (_inFlight.has(inflightKey)) {
      const shared = await _inFlight.get(inflightKey);
      return fastClone(shared);
    }

    const loader = (async () => {
      if (USE_FIREBASE) {
        const ttlMs = getCacheTtlMs();
        if (!forceRefresh && ttlMs > 0) {
          const cached = await idbGet(colName);
          if (cached && Array.isArray(cached.rows) && (Date.now() - Number(cached.updatedAt || 0)) < ttlMs) {
            _memCache.set(colName, cached.rows);
            if (colName === 'settings' && cached.rows[0]?.docNoConfig) {
              syncDocNoLocal(cached.rows[0].docNoConfig);
            }
            return cached.rows;
          }
        }

        const snap = await getDocs(collection(firestore, colName));
        _readsCount += Math.max(1, snap.size);
        updateReadsBadge();
        let docs = snap.docs.map(d => ({ id: d.id, ...d.data() }));
        if (docs.length === 0 && BASE_DEFAULTS[colName]?.length) {
          docs = fastClone(BASE_DEFAULTS[colName]);
        }
        if (colName === 'settings' && docs[0]) {
          docs[0].docNoConfig = mergeDocNoConfig(docs[0].docNoConfig || {});
          syncDocNoLocal(docs[0].docNoConfig);
        }
        _memCache.set(colName, docs);
        idbSet(colName, docs).catch(() => {});
        return docs;
      }

      const key = `erp_v2_${colName}`;
      if (!localStorage.getItem(key)) {
        localStorage.setItem(key, JSON.stringify(BASE_DEFAULTS[colName] || []));
      }
      const list = JSON.parse(localStorage.getItem(key) || '[]');
      if (colName === 'settings' && list[0]) {
        list[0].docNoConfig = mergeDocNoConfig(list[0].docNoConfig || {});
        syncDocNoLocal(list[0].docNoConfig);
      }
      _memCache.set(colName, list);
      return list;
    })();

    _inFlight.set(inflightKey, loader);
    try {
      const result = await loader;
      return fastClone(result);
    } finally {
      _inFlight.delete(inflightKey);
    }
  },

  async getRecent(colName, maxCount = 200, orderField = 'date') {
    if (_memCache.has(colName)) {
      const rows = _memCache.get(colName);
      return fastClone(rows.slice(-maxCount));
    }
    if (USE_FIREBASE) {
      try {
        const qRef = query(collection(firestore, colName), orderBy(orderField, 'desc'), limit(maxCount));
        const snap = await getDocs(qRef);
        _readsCount += Math.max(1, snap.size);
        updateReadsBadge();
        return snap.docs.map(d => ({ id: d.id, ...d.data() }));
      } catch (_) {
        const all = await this.getAll(colName);
        return all.slice(-maxCount);
      }
    }
    const all = await this.getAll(colName);
    return all.slice(-maxCount);
  },

  async getPage(colName, { page = 1, pageSize = 50, filterFn = null, sortFn = null } = {}) {
    let rows = await this.getAll(colName);
    if (typeof filterFn === 'function') rows = rows.filter(filterFn);
    if (typeof sortFn === 'function') rows = rows.sort(sortFn);
    const total = rows.length;
    const totalPages = Math.max(1, Math.ceil(total / pageSize));
    const safePage = Math.min(Math.max(1, Number(page) || 1), totalPages);
    const start = (safePage - 1) * pageSize;
    return {
      items: rows.slice(start, start + pageSize),
      total,
      page: safePage,
      pageSize,
      totalPages
    };
  },

  async persistDocNoConfig(nextCfg) {
    const merged = mergeDocNoConfig(nextCfg);
    syncDocNoLocal(merged);
    const settingsList = await this.getAll('settings').catch(() => []);
    const main = settingsList[0] || { id: 'main' };
    main.docNoConfig = merged;
    await this.save('settings', main);
  },

  async nextDocNo(docKey, fallbackPrefix = '') {
    const settingsList = await this.getAll('settings').catch(() => []);
    const main = settingsList[0] || { id: 'main' };
    const cfgMap = mergeDocNoConfig(main.docNoConfig || {});
    const k = String(docKey || fallbackPrefix || 'DOC').toUpperCase();
    const entry = cfgMap[k] || { label: k, prefix: `${fallbackPrefix || k}-`, nextNo: 1, digits: 4 };
    const formatted = `${entry.prefix}${String(entry.nextNo).padStart(entry.digits, '0')}`;
    entry.nextNo += 1;
    cfgMap[k] = entry;
    main.docNoConfig = cfgMap;
    syncDocNoLocal(cfgMap);
    await this.save('settings', main);
    return formatted;
  },

  async save(colName, item) {
    const clean = { ...item };
    if (!clean.id) clean.id = `${colName.slice(0, 3)}_${Date.now()}_${Math.floor(Math.random() * 1000)}`;

    if (colName === 'settings' && clean.docNoConfig) {
      clean.docNoConfig = mergeDocNoConfig(clean.docNoConfig);
      syncDocNoLocal(clean.docNoConfig);
    }

    if (USE_FIREBASE) {
      await setDoc(doc(firestore, colName, clean.id), clean, { merge: true });
    } else {
      const list = await this.getAll(colName);
      const idx = list.findIndex(x => x.id === clean.id);
      if (idx >= 0) list[idx] = clean; else list.push(clean);
      localStorage.setItem(`erp_v2_${colName}`, JSON.stringify(list));
    }

    if (_memCache.has(colName)) {
      const cached = _memCache.get(colName);
      const idx = cached.findIndex(x => x.id === clean.id);
      if (idx >= 0) cached[idx] = clean; else cached.push(clean);
      if (USE_FIREBASE) idbSet(colName, cached).catch(() => {});
    } else if (USE_FIREBASE) {
      idbClear(colName).catch(() => {});
    }

    // Auto-bump sequential counter if a saved document carries a higher sequence number
    if (colName !== 'settings') {
      const docStr = clean.invoiceNo || clean.quoteNo || clean.poNo || clean.pickNo || clean.deliveryNo || clean.returnNo || clean.transferNo || clean.adjNo || clean.batchNo || clean.grnNo || '';
      if (docStr) {
        try {
          const rawLocal = JSON.parse(localStorage.getItem(DOCNO_CACHE_KEY) || 'null');
          if (rawLocal) {
            let changed = false;
            for (const entry of Object.values(rawLocal)) {
              if (entry?.prefix && String(docStr).startsWith(entry.prefix)) {
                const tail = String(docStr).slice(entry.prefix.length);
                if (/^\d+$/.test(tail)) {
                  const numVal = Number(tail);
                  if (numVal >= Number(entry.nextNo || 1)) {
                    entry.nextNo = numVal + 1;
                    changed = true;
                  }
                }
              }
            }
            if (changed) {
              syncDocNoLocal(rawLocal);
              this.persistDocNoConfig(rawLocal).catch(() => {});
            }
          }
        } catch (_) {}
      }
    }

    return clean;
  },

  async remove(colName, id) {
    if (USE_FIREBASE) {
      await deleteDoc(doc(firestore, colName, id));
    } else {
      const list = (await this.getAll(colName)).filter(x => x.id !== id);
      localStorage.setItem(`erp_v2_${colName}`, JSON.stringify(list));
    }

    if (_memCache.has(colName)) {
      const next = _memCache.get(colName).filter(x => x.id !== id);
      _memCache.set(colName, next);
      if (USE_FIREBASE) idbSet(colName, next).catch(() => {});
    } else if (USE_FIREBASE) {
      idbClear(colName).catch(() => {});
    }
  }
};

window.__ERP_PERSIST_DOCNO__ = (cfg) => DB.persistDocNoConfig(cfg).catch(() => {});
// === END OF db.js ===
