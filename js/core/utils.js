import { i18n } from './i18n.js';

const BRAND_CACHE_KEY = 'smartbiz_brand_cache';
const DOCNO_CACHE_KEY = 'smartbiz_docno_cfg';
const MODAL_SIZES = {
  sm: 'max-w-md',
  md: 'max-w-xl',
  lg: 'max-w-3xl',
  xl: 'max-w-5xl'
};

function toAsciiDigits(str) {
  return String(str || '').replace(/[\u1040-\u1049]/g, ch => String(ch.charCodeAt(0) - 0x1040));
}

function stripPrintMmk(html) {
  return String(html || '').replace(/>([^<]+)</g, (_full, text) => {
    const cleaned = text
      .replace(/(\d[\d,.]*)\s*MMK\b/gi, '$1')
      .replace(/\bMMK\s*(\d[\d,.]*)/gi, '$1');
    return `>${cleaned}<`;
  });
}

// Upgrade faint grey text colors (#94a3b8 / #64748b / #475569) in print body/totals to crisp readable #334155
function normalizePrintMutedColor(html) {
  return String(html || '').replace(/(^|[;\s"'])color\s*:\s*(?:#94a3b8|#64748b|#475569)\b/gi, '$1color:#334155');
}

// Bump only SKU label font size by 1 step (10px -> 11px) in print output without changing other text sizes
function bumpPrintSkuFontSize(html) {
  return String(html || '').replace(/(<[^>]*\bSKU:[^>]*>)/gi, tag =>
    tag.replace(/font-size\s*:\s*10px/gi, 'font-size:11px')
  );
}

function formatPrintTotalsCard(cleanTotalsHTML, accent = '#1e40af') {
  const raw = String(cleanTotalsHTML || '').trim();
  if (!raw) return '';

  const divMatches = [...raw.matchAll(/<div[^>]*>([\s\S]*?)<\/div>/gi)];
  if (!divMatches.length) {
    return `<div style="background:#f1f5f9; border:1px solid #cbd5e1; border-radius:10px; padding:12px 16px; text-align:right; font-size:12px; line-height:1.65; color:#1e293b;">${raw}</div>`;
  }

  const rowsHtml = [];
  for (const m of divMatches) {
    const plain = m[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    if (!plain) continue;
    const colonIdx = plain.indexOf(':');
    if (colonIdx === -1) {
      rowsHtml.push(`<div style="padding:3px 0; text-align:right; font-weight:700; color:#0f172a;">${m[1]}</div>`);
      continue;
    }
    const label = plain.slice(0, colonIdx).trim();
    const val = plain.slice(colonIdx + 1).trim();
    const isTotal = /^(grand\s*)?total$/i.test(label);
    const isDiscOrPaid = /disc|paid/i.test(label);
    const isDue = /due|balance/i.test(label);
    const isZeroDue = isDue && /^0(\.00)?$/.test(val.replace(/,/g, ''));

    if (isTotal) {
      rowsHtml.push(`
        <div style="display:flex; justify-content:space-between; align-items:baseline; gap:20px; border-top:2px solid ${accent}; margin-top:7px; padding-top:8px;">
          <span style="font-weight:800; color:#0f172a; font-size:12px; text-transform:uppercase; letter-spacing:0.03em;">${label}</span>
          <span style="font-size:16px; font-weight:800; color:${accent};">${val}</span>
        </div>`);
    } else if (isDiscOrPaid) {
      rowsHtml.push(`
        <div style="display:flex; justify-content:space-between; align-items:center; gap:20px; padding:3px 0; color:#047857;">
          <span style="color:#1e293b;">${label}</span>
          <span style="font-weight:700; color:#047857;">${val}</span>
        </div>`);
    } else if (isDue) {
      rowsHtml.push(`
        <div style="display:flex; justify-content:space-between; align-items:center; gap:20px; padding:3px 0; color:${isZeroDue ? '#334155' : '#b91c1c'};">
          <span style="color:#1e293b; font-weight:${isZeroDue ? '600' : '700'};">${label}</span>
          <span style="color:${isZeroDue ? '#334155' : '#b91c1c'}; font-weight:${isZeroDue ? '700' : '800'};">${val}</span>
        </div>`);
    } else {
      rowsHtml.push(`
        <div style="display:flex; justify-content:space-between; align-items:center; gap:20px; padding:3px 0; color:#1e293b;">
          <span style="color:#334155; font-weight:600;">${label}</span>
          <span style="font-weight:700; color:#0f172a;">${val}</span>
        </div>`);
    }
  }

  return `
    <div style="background:#f1f5f9; border:1px solid #cbd5e1; border-radius:10px; padding:12px 16px; font-size:11.5px; line-height:1.5; color:#1e293b;">
      ${rowsHtml.join('')}
    </div>`;
}

function injectDocPageStyle(pc = {}, isThermal = false) {
  let styleEl = document.getElementById('erp-dynamic-page-style');
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = 'erp-dynamic-page-style';
    document.head.appendChild(styleEl);
  }

  if (isThermal) {
    styleEl.textContent = `@media print { @page { size: 80mm auto; margin: 2mm; } }`;
    return;
  }

  const accent = pc.accentColor || '#1e40af';
  const sizeMap = {
    A4: 'A4',
    A5: 'A5',
    Letter: 'letter',
    Custom: `${Number(pc.customPaperWidthMm) || 210}mm ${Number(pc.customPaperHeightMm) || 297}mm`
  };
  const pageSize = sizeMap[pc.paperSize] || 'A4';
  const mt = Number(pc.marginTopMm ?? 8);
  const mr = Number(pc.marginRightMm ?? 10);
  const mb = Number(pc.marginBottomMm ?? 8);
  const ml = Number(pc.marginLeftMm ?? 10);

  styleEl.textContent = `
    @media print {
      @page { size: ${pageSize}; margin: ${mt}mm ${mr}mm ${mb}mm ${ml}mm; }
      #print-area .print-a4 {
        --print-accent: ${accent};
        font-variant-numeric: tabular-nums;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
      #print-area .print-a4 table { width: 100%; border-collapse: collapse; margin-top: 12px; border: none !important; }
      #print-area .print-a4 thead th {
        background: #e2e8f0 !important;
        color: #0f172a !important;
        border-top: 1px solid #94a3b8 !important;
        border-left: none !important;
        border-right: none !important;
        border-bottom: 2px solid ${accent} !important;
        padding: 9px 10px !important;
        font-weight: 700 !important;
        font-size: 10.5px !important;
        text-transform: uppercase;
        letter-spacing: 0.05em;
      }
      #print-area .print-a4 tbody td {
        background: transparent !important;
        border-top: none !important;
        border-left: none !important;
        border-right: none !important;
        border-bottom: 1px solid #cbd5e1 !important;
        padding: 10px 10px !important;
        vertical-align: top;
        line-height: 1.45;
      }
      #print-area .print-a4 tbody tr:last-child td {
        border-bottom: 1.5px solid #94a3b8 !important;
      }
    }
  `;
}

export const Utils = {
  currencies: [
    { code: 'MMK', symbol: 'Ks', rate: 1 },
    { code: 'USD', symbol: '$', rate: 4500 },
    { code: 'THB', symbol: '฿', rate: 130 }
  ],
  activeCurrency: { code: 'MMK', symbol: 'Ks', rate: 1 },

  setCurrencies(list = [], baseCode = 'MMK') {
    if (Array.isArray(list) && list.length) {
      this.currencies = list.map(c => ({
        code: String(c.code || 'MMK').toUpperCase(),
        symbol: c.symbol || (c.code === 'MMK' ? 'Ks' : c.code),
        rate: Number(c.rate) || 1
      }));
    }
    const keep = this.currencies.find(c => c.code === this.activeCurrency?.code)
      || this.currencies.find(c => c.code === String(baseCode || '').toUpperCase())
      || this.currencies[0];
    if (keep) this.activeCurrency = keep;
  },

  setActiveCurrency(code) {
    const hit = this.currencies.find(c => c.code === String(code || '').toUpperCase());
    if (hit) this.activeCurrency = hit;
  },

  formatMoney(amountInBase) {
    const cur = this.activeCurrency || { code: 'MMK', symbol: 'Ks', rate: 1 };
    const val = (Number(amountInBase) || 0) / (Number(cur.rate) || 1);
    const formatted = val.toLocaleString('en-US', {
      minimumFractionDigits: cur.code === 'MMK' ? 0 : 2,
      maximumFractionDigits: cur.code === 'MMK' ? 0 : 2
    });
    return cur.code === 'MMK'
      ? `${formatted} ${cur.symbol || 'Ks'}`
      : `${cur.symbol || cur.code}${formatted}`;
  },

  today() {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  },

  nowLocal() {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
  },

  addDays(dateStr, days) {
    const base = String(dateStr || this.today()).slice(0, 10);
    const [y, m, day] = base.split('-').map(Number);
    const d = (y && m && day) ? new Date(y, m - 1, day) : new Date();
    d.setDate(d.getDate() + (Number(days) || 0));
    const pad = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  },

  genDocNo(prefix) {
    const key = String(prefix || 'DOC').trim().toUpperCase();
    let cfg = {};
    try {
      cfg = JSON.parse(localStorage.getItem(DOCNO_CACHE_KEY) || '{}') || {};
    } catch (_) {}

    const entry = cfg[key] || {
      label: key,
      prefix: key.endsWith('-') ? key : `${key}-`,
      nextNo: 1,
      digits: 4
    };
    const nextNum = Math.max(1, Number(entry.nextNo) || 1);
    const padLen = Math.min(8, Math.max(1, Number(entry.digits) || 4));
    const docPrefix = entry.prefix !== undefined ? String(entry.prefix) : `${key}-`;
    const formatted = `${docPrefix}${String(nextNum).padStart(padLen, '0')}`;

    cfg[key] = { ...entry, prefix: docPrefix, nextNo: nextNum + 1, digits: padLen };
    try {
      localStorage.setItem(DOCNO_CACHE_KEY, JSON.stringify(cfg));
    } catch (_) {}
    window.__ERP_PERSIST_DOCNO__?.(cfg);

    return formatted;
  },

  nl2br(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/\n/g, '<br/>');
  },

  calcDiscount(gross, val, type = 'amt') {
    const g = Math.max(0, Number(gross) || 0);
    const v = Math.max(0, Number(val) || 0);
    if (!g || !v) return 0;
    const disc = type === 'pct' ? g * (Math.min(100, v) / 100) : v;
    return Math.min(g, Math.round(disc));
  },

  getDefaultTaxTier(taxTiers = []) {
    if (!Array.isArray(taxTiers) || !taxTiers.length) return null;
    return taxTiers.find(t => t.isDefault === true) || taxTiers[0];
  },

  calcTax(baseAmount, taxTier = null) {
    const amt = Math.max(0, Number(baseAmount) || 0);
    const rate = Math.max(0, Number(taxTier?.rate || 0));
    const inclusive = Boolean(taxTier?.inclusive);
    if (!amt || !rate) {
      return { taxAmount: 0, netBeforeTax: amt, totalWithTax: amt, rate, inclusive };
    }
    if (inclusive) {
      const taxAmount = Math.round(amt - (amt / (1 + rate / 100)));
      return { taxAmount, netBeforeTax: Math.max(0, amt - taxAmount), totalWithTax: amt, rate, inclusive: true };
    }
    const taxAmount = Math.round(amt * (rate / 100));
    return { taxAmount, netBeforeTax: amt, totalWithTax: Math.round(amt + taxAmount), rate, inclusive: false };
  },

  debounce(fn, delay = 220) {
    let timer = null;
    return (...args) => {
      clearTimeout(timer);
      timer = setTimeout(() => fn(...args), delay);
    };
  },

  mountProductPicker(hostEl, {
    products = [],
    selectedId = '',
    placeholder = 'Type SKU, Name, Barcode...',
    compact = true,
    activeOnly = true,
    excludeIds = [],
    onSelect = null,
    metaFn = null
  } = {}) {
    if (!hostEl) return null;
    const exclSet = new Set((excludeIds || []).filter(Boolean));
    const pool = products.filter(p => {
      if (exclSet.has(p.id)) return false;
      if (activeOnly && (p.active === false || p.inactive === true) && p.id !== selectedId) return false;
      return true;
    });

    const selProd = selectedId ? products.find(p => p.id === selectedId) : null;
    const initText = selProd ? `${selProd.name}${selProd.sku ? ` (${selProd.sku})` : ''}` : '';

    hostEl.innerHTML = `
      <div class="relative w-full">
        <input
          type="text"
          autocomplete="off"
          data-pp-input
          class="input-field w-full ${compact ? 'text-xs py-1 pr-7' : 'text-xs py-1.5 pr-7'}"
          value="${initText.replace(/"/g, '&quot;')}"
          placeholder="${placeholder}"
        />
        <button type="button" data-pp-clear class="${initText ? '' : 'hidden'} absolute right-1.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-rose-500 px-1" title="Clear">
          <i class="fa-solid fa-xmark text-[11px]"></i>
        </button>
      </div>
    `;

    const input = hostEl.querySelector('[data-pp-input]');
    const clearBtn = hostEl.querySelector('[data-pp-clear]');
    let dropdown = null;
    let currentSelectedId = selectedId || '';
    let lastHits = [];

    const closeDropdown = () => {
      if (dropdown) {
        dropdown.remove();
        dropdown = null;
      }
    };

    const positionDropdown = () => {
      if (!dropdown) return;
      const r = input.getBoundingClientRect();
      dropdown.style.left = `${Math.max(8, r.left)}px`;
      dropdown.style.top = `${r.bottom + 3}px`;
      dropdown.style.width = `${Math.max(260, r.width)}px`;
    };

    const selectProductObj = (p) => {
      if (!p) return;
      currentSelectedId = p.id;
      input.value = `${p.name}${p.sku ? ` (${p.sku})` : ''}`;
      clearBtn.classList.remove('hidden');
      closeDropdown();
      onSelect?.(p);
    };

    const renderShortlist = (queryStr) => {
      const normalized = toAsciiDigits(queryStr).trim().toLowerCase();
      if (!normalized) {
        lastHits = [];
        closeDropdown();
        return;
      }
      const tokens = normalized.split(/\s+/).filter(Boolean);
      const hits = pool.filter(p => {
        const hay = toAsciiDigits(`${p.sku || ''} ${p.name || ''} ${p.barcode || ''} ${p.category || ''}`).toLowerCase();
        const compactHay = hay.replace(/[^a-z0-9\u1000-\u109f]/g, '');
        return tokens.every(tok => {
          const compactTok = tok.replace(/[^a-z0-9\u1000-\u109f]/g, '');
          return hay.includes(tok) || (compactTok && compactHay.includes(compactTok));
        });
      }).slice(0, 25);
      lastHits = hits;

      if (!dropdown) {
        dropdown = document.createElement('div');
        dropdown.className = 'fixed z-[95] bg-white border border-slate-200 rounded-xl shadow-2xl max-h-60 overflow-y-auto divide-y divide-slate-100 text-xs';
        document.body.appendChild(dropdown);
      }
      positionDropdown();

      if (!hits.length) {
        dropdown.innerHTML = `<div class="p-3 text-center text-slate-400">No items match "${queryStr}"</div>`;
        return;
      }

      dropdown.innerHTML = hits.map(p => {
        const sub = typeof metaFn === 'function' ? metaFn(p) : `${p.sku || '-'} • ${this.formatMoney(p.price || 0)}`;
        return `
          <button type="button" data-pp-hit="${p.id}" class="w-full text-left px-3 py-2 hover:bg-blue-50 flex justify-between items-center gap-2 transition">
            <div class="min-w-0">
              <div class="font-bold text-slate-800 truncate">${p.type === 'bom' ? '<span class="text-purple-700">[BOM]</span> ' : ''}${p.name}</div>
              <div class="text-[10px] text-slate-400 font-mono truncate">${sub}</div>
            </div>
            <i class="fa-solid fa-plus text-[10px] text-blue-500 shrink-0"></i>
          </button>`;
      }).join('');

      dropdown.querySelectorAll('[data-pp-hit]').forEach(btn => {
        btn.onmousedown = (ev) => {
          ev.preventDefault();
          const p = pool.find(x => x.id === btn.dataset.ppHit);
          selectProductObj(p);
        };
      });
    };

    input.addEventListener('input', () => {
      clearBtn.classList.toggle('hidden', !input.value);
      if (!input.value.trim()) {
        currentSelectedId = '';
        onSelect?.(null);
      }
      renderShortlist(input.value);
    });

    input.addEventListener('keydown', (ev) => {
      if (ev.key === 'Enter' && dropdown && lastHits.length) {
        ev.preventDefault();
        selectProductObj(lastHits[0]);
      } else if (ev.key === 'Escape') {
        closeDropdown();
      }
    });

    input.addEventListener('focus', () => {
      if (input.value.trim() && !currentSelectedId) {
        renderShortlist(input.value);
      }
    });

    input.addEventListener('blur', () => {
      setTimeout(closeDropdown, 150);
    });

    clearBtn.onclick = () => {
      input.value = '';
      currentSelectedId = '';
      clearBtn.classList.add('hidden');
      closeDropdown();
      onSelect?.(null);
      input.focus();
    };

    const onScrollOrResize = () => positionDropdown();
    window.addEventListener('resize', onScrollOrResize, { passive: true });
    window.addEventListener('scroll', onScrollOrResize, true);

    return {
      setProduct(prod) {
        currentSelectedId = prod?.id || '';
        input.value = prod ? `${prod.name}${prod.sku ? ` (${prod.sku})` : ''}` : '';
        clearBtn.classList.toggle('hidden', !input.value);
        closeDropdown();
      },
      focus: () => input.focus(),
      destroy: () => {
        closeDropdown();
        window.removeEventListener('resize', onScrollOrResize);
        window.removeEventListener('scroll', onScrollOrResize, true);
      }
    };
  },

  paginateTable({ rows = [], page = 1, pageSize = 50, tbodyEl, pagerEl, renderRow, emptyHtml = '', onPageChange = null }) {
    const total = rows.length;
    const totalPages = Math.max(1, Math.ceil(total / pageSize));
    const safePage = Math.min(Math.max(1, Number(page) || 1), totalPages);
    const start = (safePage - 1) * pageSize;
    const slice = rows.slice(start, start + pageSize);

    if (tbodyEl) {
      tbodyEl.innerHTML = !slice.length ? emptyHtml : slice.map(renderRow).join('');
    }

    if (pagerEl) {
      if (total <= pageSize && pageSize === 50) {
        pagerEl.innerHTML = total ? `<div class="text-[11px] text-slate-400">Showing all ${total} record(s)</div>` : '';
      } else {
        pagerEl.innerHTML = `
          <div class="flex flex-wrap justify-between items-center gap-2 text-xs text-slate-600">
            <div>Showing <strong>${total ? start + 1 : 0}–${Math.min(start + pageSize, total)}</strong> of <strong>${total}</strong></div>
            <div class="flex items-center gap-1.5">
              <button type="button" data-pg-prev class="btn-secondary text-[11px] py-1 px-2" ${safePage <= 1 ? 'disabled' : ''}>Prev</button>
              <span class="font-bold px-1.5">Page ${safePage} / ${totalPages}</span>
              <button type="button" data-pg-next class="btn-secondary text-[11px] py-1 px-2" ${safePage >= totalPages ? 'disabled' : ''}>Next</button>
            </div>
          </div>`;
        pagerEl.querySelector('[data-pg-prev]')?.addEventListener('click', () => onPageChange?.(safePage - 1));
        pagerEl.querySelector('[data-pg-next]')?.addEventListener('click', () => onPageChange?.(safePage + 1));
      }
    }
    return { slice, page: safePage, totalPages };
  },

  enableTableSort(root = document) {
    if (!root) return;
    root.querySelectorAll('table').forEach(table => {
      const thead = table.querySelector('thead');
      const tbody = table.querySelector('tbody');
      if (!thead || !tbody) return;

      thead.querySelectorAll('th').forEach((th, colIdx) => {
        if (th.dataset.sortable === '1' || /action/i.test(th.textContent || '')) return;
        th.dataset.sortable = '1';
        th.style.cursor = 'pointer';
        th.title = 'Click to sort';
        th.onclick = () => {
          const rows = [...tbody.querySelectorAll('tr')];
          if (rows.length <= 1) return;
          const asc = th.dataset.sortDir !== 'asc';
          thead.querySelectorAll('th').forEach(h => { if (h !== th) delete h.dataset.sortDir; });
          th.dataset.sortDir = asc ? 'asc' : 'desc';

          rows.sort((a, b) => {
            const cA = a.children[colIdx];
            const cB = b.children[colIdx];
            const vA = cA?.dataset.sort ?? (cA?.textContent || '').trim();
            const vB = cB?.dataset.sort ?? (cB?.textContent || '').trim();
            const nA = Number(String(vA).replace(/[^0-9.-]/g, ''));
            const nB = Number(String(vB).replace(/[^0-9.-]/g, ''));
            if (!Number.isNaN(nA) && !Number.isNaN(nB) && String(vA) !== '' && String(vB) !== '') {
              return asc ? nA - nB : nB - nA;
            }
            return asc ? String(vA).localeCompare(String(vB)) : String(vB).localeCompare(String(vA));
          });
          rows.forEach(r => tbody.appendChild(r));
        };
      });
    });
  },

  compressImage(file, maxWidth = 420, quality = 0.78) {
    return new Promise((resolve, reject) => {
      if (!file) return resolve('');
      const reader = new FileReader();
      reader.onload = (e) => {
        const img = new Image();
        img.onload = () => {
          const scale = Math.min(1, maxWidth / img.width);
          const canvas = document.createElement('canvas');
          canvas.width = Math.round(img.width * scale);
          canvas.height = Math.round(img.height * scale);
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          const mime = file.type === 'image/png' ? 'image/png' : 'image/jpeg';
          resolve(canvas.toDataURL(mime, quality));
        };
        img.onerror = reject;
        img.src = e.target.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  },

  applyBrandIdentity(settings) {
    if (!settings) return;
    const brand = { companyName: settings.companyName || 'SmartBiz ERP', logoUrl: settings.logoUrl || '' };
    try {
      localStorage.setItem(BRAND_CACHE_KEY, JSON.stringify(brand));
      localStorage.setItem('erp_brand_cache', JSON.stringify(brand));
    } catch (_) {}

    const authName = document.getElementById('auth-company-name');
    const sideName = document.getElementById('sidebar-company-name');
    const mobTitle = document.getElementById('mobile-drawer-title');
    if (authName) authName.textContent = brand.companyName;
    if (sideName) sideName.textContent = brand.companyName;
    if (mobTitle) mobTitle.textContent = brand.companyName;

    const authLogo = document.getElementById('auth-logo-wrap');
    const sideLogo = document.getElementById('sidebar-logo-wrap');
    const mobLogo = document.getElementById('mobile-header-logo');

    if (brand.logoUrl) {
      if (authLogo) authLogo.innerHTML = `<img src="${brand.logoUrl}" alt="Logo" class="w-full h-full object-contain" />`;
      if (sideLogo) sideLogo.innerHTML = `<img src="${brand.logoUrl}" alt="Logo" class="w-full h-full object-contain" />`;
      if (mobLogo) {
        mobLogo.classList.remove('hidden');
        mobLogo.classList.add('flex');
        mobLogo.innerHTML = `<img src="${brand.logoUrl}" alt="Logo" class="w-full h-full object-contain" />`;
      }
    }
  },

  loadCachedBrand() {
    try {
      const cached = JSON.parse(localStorage.getItem(BRAND_CACHE_KEY) || localStorage.getItem('erp_brand_cache') || 'null');
      if (cached) this.applyBrandIdentity(cached);
    } catch (_) {}
  },

  printDocument({ title, docNo, date, dueDate, statusBadge = '', partyTitle, partyName, partyMeta = '', bodyHTML, totalsHTML = '', settings = {}, forceA4 = false }) {
    const pc = settings.printConfig || {};
    const layout = forceA4 ? 'a4_modern' : (pc.layout || 'a4_modern');
    const accent = pc.accentColor || '#1e40af';
    const fontSize = pc.fontSize || 12;
    const logoH = pc.logoHeight || 52;
    const linePx = Math.max(0, Number(pc.headerLinePx ?? 2));
    const sigGapPx = Math.max(20, Number(pc.signatureGapPx ?? 68));
    const isThermal = layout === 'thermal';
    const area = document.getElementById('print-area');
    if (!area) return;

    const cleanBodyHTML = bumpPrintSkuFontSize(normalizePrintMutedColor(stripPrintMmk(bodyHTML)));
    const cleanTotalsHTML = normalizePrintMutedColor(stripPrintMmk(totalsHTML));

    injectDocPageStyle(pc, isThermal);

    if (isThermal) {
      area.innerHTML = `
        <div class="print-thermal">
          <div style="text-align:center; margin-bottom:8px;">
            ${pc.showLogo !== false && settings.logoUrl ? `<img src="${settings.logoUrl}" style="max-height:42px; max-width:140px; margin:0 auto 4px; object-fit:contain;">` : ''}
            <div style="font-weight:700; font-size:14px;">${settings.companyName || 'SmartBiz ERP'}</div>
            ${pc.showCompanyAddress !== false && settings.address ? `<div>${settings.address}</div>` : ''}
            ${pc.showCompanyContact !== false && settings.phone ? `<div>Tel: ${settings.phone}</div>` : ''}
            ${pc.showTaxId && settings.taxId ? `<div>Tax ID: ${settings.taxId}</div>` : ''}
          </div>
          <div style="border-top:1px dashed #000; border-bottom:1px dashed #000; padding:4px 0; margin-bottom:6px;">
            <div><strong>${title}:</strong> ${docNo}</div>
            <div><strong>Date:</strong> ${date}</div>
            <div><strong>${partyTitle}:</strong> ${partyName}</div>
          </div>
          ${cleanBodyHTML}
          <div style="margin-top:8px; text-align:right;">${cleanTotalsHTML}</div>
          <p style="text-align:center; margin-top:10px; font-size:10px; color:#334155;">${pc.footerNote || ''}</p>
        </div>`;
    } else {
      const lhMode = pc.letterheadMode || 'standard';
      const blankTopMm = Number(pc.letterheadBlankTopMm ?? 35);
      const bannerH = Number(pc.letterheadBannerHeightMm ?? 32);
      const dividerHtml = linePx > 0
        ? `<div style="border-bottom:${linePx}px solid ${accent}; margin:10px 0 12px 0;"></div>`
        : `<div style="height:10px;"></div>`;

      let letterheadBlock = '';
      if (lhMode === 'preprinted') {
        letterheadBlock = `<div style="height:${blankTopMm}mm;"></div>`;
      } else if (lhMode === 'banner' && pc.letterheadBannerUrl) {
        letterheadBlock = `
          <div style="text-align:center;">
            <img src="${pc.letterheadBannerUrl}" style="width:100%; max-height:${bannerH}mm; object-fit:contain; display:block; margin:0 auto;" />
          </div>`;
      } else {
        const isCenter = pc.logoAlign === 'center';
        const logoImg = pc.showLogo !== false && settings.logoUrl
          ? `<img src="${settings.logoUrl}" class="print-logo" style="max-height:${logoH}px; ${isCenter ? 'margin:0 auto 6px;' : ''}">` : '';
        letterheadBlock = `
          <div style="${isCenter ? 'text-align:center;' : 'display:flex; gap:14px; align-items:center;'}">
            ${logoImg}
            <div>
              <h1 style="font-size:21px; font-weight:800; color:${accent}; margin:0; line-height:1.2;">${settings.companyName || 'SmartBiz ERP'}</h1>
              ${pc.showCompanyAddress !== false && settings.address ? `<p style="font-size:11px; color:#334155; margin:3px 0 1px 0;">${this.nl2br(settings.address)}</p>` : ''}
              ${pc.showCompanyContact !== false && (settings.phone || settings.email) ? `<p style="font-size:11px; color:#334155; margin:0;">${settings.phone ? 'Tel: ' + settings.phone : ''} ${settings.email ? '| ' + settings.email : ''}</p>` : ''}
              ${pc.showTaxId && settings.taxId ? `<p style="font-size:11px; color:#1e293b; margin:2px 0 0 0;"><strong>Tax ID:</strong> ${settings.taxId}</p>` : ''}
            </div>
          </div>`;
      }

      const hasTerms = Boolean(pc.termsText && String(pc.termsText).trim());
      const hasBank = Boolean(pc.showBankInfo && settings.bankInfo && String(settings.bankInfo).trim());
      const totalsCardHTML = formatPrintTotalsCard(cleanTotalsHTML, accent);

      area.innerHTML = `
        <div class="print-a4" style="--print-accent:${accent}; font-size:${fontSize}px; padding:0;">
          ${letterheadBlock}
          ${dividerHtml}

          <div style="display:flex; justify-content:space-between; align-items:flex-start; gap:16px; margin-bottom:14px;">
            <div style="flex:1; background:#f1f5f9; border:1px solid #cbd5e1; border-radius:6px; padding:10px 12px; font-size:11.5px; color:#1e293b;">
              <div style="font-size:10px; font-weight:700; color:#334155; text-transform:uppercase; margin-bottom:2px;">${partyTitle}</div>
              <div style="font-size:13.5px; font-weight:800; color:#0f172a;">${partyName}</div>
              ${partyMeta ? `<div style="color:#1e293b; margin-top:3px;">${partyMeta}</div>` : ''}
            </div>

            <div style="min-width:215px; text-align:right; padding:4px 2px;">
              <h2 style="font-size:18px; font-weight:800; color:#0f172a; margin:0; text-transform:uppercase; letter-spacing:0.02em;">${title}</h2>
              <p style="font-size:12.5px; font-weight:800; color:${accent}; margin:3px 0;">${docNo}</p>
              ${statusBadge ? `<div style="display:inline-block; font-size:10px; font-weight:700; padding:2px 8px; border:1px solid ${accent}; color:${accent}; border-radius:4px; margin-bottom:4px;">${statusBadge}</div>` : ''}
              <p style="font-size:11px; margin:2px 0; color:#1e293b;"><strong>Date:</strong> ${date}</p>
              ${dueDate ? `<p style="font-size:11px; margin:2px 0; color:#1e293b;"><strong>Due Date:</strong> ${dueDate}</p>` : ''}
              ${pc.headerNote ? `<p style="font-size:10.5px; color:#334155; margin:4px 0 0 0;">${this.nl2br(pc.headerNote)}</p>` : ''}
            </div>
          </div>

          ${cleanBodyHTML}

          <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-top:18px; gap:20px; page-break-inside:avoid;">
            <div style="flex:1; min-width:0;">
              ${hasTerms ? `
                <div style="background:#f1f5f9; border:1px solid #cbd5e1; border-radius:10px; padding:11px 14px; font-size:11px; color:#1e293b; line-height:1.55;">
                  <div style="font-size:10px; font-weight:800; color:#0f172a; text-transform:uppercase; letter-spacing:0.05em; margin-bottom:4px;">TERMS &amp; CONDITIONS</div>
                  <div style="color:#1e293b;">${this.nl2br(pc.termsText)}</div>
                </div>` : ''}
              ${hasBank ? `
                <div style="${hasTerms ? 'margin-top:10px;' : ''} font-size:11px; color:#1e293b; line-height:1.5;">
                  <strong style="color:#0f172a;">Bank Account:</strong> ${this.nl2br(settings.bankInfo)}
                </div>` : ''}
            </div>
            ${totalsCardHTML ? `<div style="min-width:255px; max-width:300px; shrink-0;">${totalsCardHTML}</div>` : ''}
          </div>

          ${pc.showSignatures !== false ? `
            <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:32px; margin-top:${sigGapPx}px; text-align:center; font-size:11px; font-weight:600; color:#1e293b; page-break-inside:avoid;">
              <div style="border-top:1px solid #64748b; padding-top:7px;">Prepared By</div>
              <div style="border-top:1px solid #64748b; padding-top:7px;">Approved By</div>
              <div style="border-top:1px solid #64748b; padding-top:7px;">Received / Customer Sign</div>
            </div>` : ''}

          ${pc.footerNote ? `<p style="text-align:center; margin-top:22px; font-size:10.5px; color:#334155;">${pc.footerNote}</p>` : ''}
        </div>`;
    }
    setTimeout(() => window.print(), 150);
  },

  printDHLWaybill(delivery, settings = {}) {
    if (!delivery) return;
    const awb = delivery.trackingNo || delivery.deliveryNo || 'AWB-0000';
    const area = document.getElementById('print-area');
    if (!area) return;

    injectDocPageStyle({ paperSize: 'A4', marginTopMm: 8, marginRightMm: 8, marginBottomMm: 8, marginLeftMm: 8 }, false);

    const codStr = stripPrintMmk(`<span>${this.formatMoney(delivery.codAmount || 0)}</span>`).replace(/<\/?span>/g, '');

    area.innerHTML = `
      <div class="print-a4" style="border:2px solid #0f172a; padding:16px; font-size:12px;">
        <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:3px solid #f59e0b; padding-bottom:10px; margin-bottom:12px;">
          <div>
            <div style="font-size:20px; font-weight:800; color:#0f172a;">DELIVERY WAYBILL</div>
            <div style="font-size:12px; color:#334155;">${settings.companyName || 'SmartBiz ERP'} • ${settings.phone || ''}</div>
          </div>
          <div style="text-align:right;">
            <svg id="wb-print-bc"></svg>
            <div style="font-family:monospace; font-weight:700; font-size:12px;">${awb}</div>
          </div>
        </div>
        <div style="display:grid; grid-template-columns:1fr 1fr; gap:12px; margin-bottom:12px;">
          <div style="background:#f1f5f9; border:1px solid #cbd5e1; padding:10px; border-radius:6px; color:#1e293b;">
            <div style="font-size:10px; font-weight:700; color:#334155; text-transform:uppercase;">Consignee / Ship To</div>
            <div style="font-size:14px; font-weight:800; margin-top:2px; color:#0f172a;">${delivery.customerName || '-'}</div>
            <div>${delivery.customerPhone || ''}</div>
            <div style="margin-top:4px;">${this.nl2br(delivery.address || 'Showroom Pickup')}</div>
          </div>
          <div style="background:#f1f5f9; border:1px solid #cbd5e1; padding:10px; border-radius:6px; color:#1e293b;">
            <div><strong>DO No:</strong> ${delivery.deliveryNo || '-'}</div>
            <div><strong>Ref Invoice:</strong> ${delivery.refDocNo || 'Standalone'}</div>
            <div><strong>Date:</strong> ${delivery.date || this.today()}</div>
            <div><strong>Method:</strong> ${delivery.method || '-'} | <strong>Driver:</strong> ${delivery.driverName || '-'}</div>
            <div><strong>Pieces:</strong> ${delivery.pieces || 1} | <strong>COD:</strong> ${codStr}</div>
          </div>
        </div>
        <table>
          <thead><tr><th>#</th><th>Item Description</th><th>Pickup Location</th><th style="text-align:right;">Qty</th></tr></thead>
          <tbody>
            ${(delivery.items || []).map((i, idx) => `<tr><td>${idx + 1}</td><td><strong>${i.name || ''}</strong></td><td>${i.warehouseName || '-'}${i.binCode ? `<div style="font-size:10px;color:#334155;font-family:monospace;">Bin: ${i.binCode}</div>` : ''}</td><td style="text-align:right; font-weight:700;">${i.qty || 0}</td></tr>`).join('') || '<tr><td colspan="4" style="text-align:center;">Package / Parcel</td></tr>'}
          </tbody>
        </table>
        ${delivery.signatureData ? `<div style="margin-top:16px; text-align:right;"><img src="${delivery.signatureData}" style="max-height:60px; display:inline-block;" /><div style="font-size:11px; color:#1e293b;">Signed by: ${delivery.receiverName || '-'} (${delivery.deliveredAt || ''})</div></div>` : ''}
      </div>`;

    if (window.JsBarcode) {
      try { JsBarcode('#wb-print-bc', awb, { format: 'CODE128', width: 1.5, height: 38, displayValue: false }); } catch (_) {}
    }
    setTimeout(() => window.print(), 180);
  },

  toast(message, type = 'success') {
    const container = document.getElementById('toast-container');
    if (!container) return;
    const localized = i18n?.translateAlert ? i18n.translateAlert(message) : String(message ?? '');
    const colors = { success: 'bg-emerald-600 text-white', error: 'bg-rose-600 text-white', info: 'bg-blue-600 text-white', warning: 'bg-amber-500 text-white' };
    const el = document.createElement('div');
    el.className = `${colors[type] || colors.info} px-4 py-2.5 rounded-xl shadow-lg text-xs md:text-sm font-semibold transition-opacity`;
    el.textContent = localized;
    container.appendChild(el);
    setTimeout(() => { el.style.opacity = '0'; setTimeout(() => el.remove(), 300); }, 3000);
  },

  openModal(title, htmlContent, size = 'lg') {
    const titleEl = document.getElementById('modal-title');
    const bodyEl = document.getElementById('modal-body');
    const modal = document.getElementById('app-modal');
    const box = document.getElementById('modal-box');
    if (!modal || !bodyEl) return;

    if (box) {
      box.classList.remove('max-w-md', 'max-w-xl', 'max-w-3xl', 'max-w-5xl');
      box.classList.add(MODAL_SIZES[size] || 'max-w-3xl');
    }
    if (titleEl) titleEl.textContent = title;
    bodyEl.classList.remove('hidden');
    bodyEl.innerHTML = htmlContent;
    modal.classList.remove('hidden');
    modal.classList.add('flex');
  },

  closeModal() {
    const modal = document.getElementById('app-modal');
    if (!modal) return;
    modal.classList.add('hidden');
    modal.classList.remove('flex');
  }
};
// === END OF utils.js ===
