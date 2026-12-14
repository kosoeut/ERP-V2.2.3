import { Utils } from './utils.js';

function injectBarcodePageStyle(cfg) {
  let styleEl = document.getElementById('erp-dynamic-page-style');
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = 'erp-dynamic-page-style';
    document.head.appendChild(styleEl);
  }
  const pw = Number(cfg.paperWidthMm) || 210;
  const ph = Number(cfg.paperHeightMm) || 297;
  styleEl.textContent = `@media print { @page { size: ${pw}mm ${ph}mm; margin: 0mm; } }`;
}

export const BarcodeTool = {
  PAPER_PRESETS: [
    { id: 'A4', name: 'A4 Sheet (210 × 297 mm)', w: 210, h: 297, cols: 3, lw: 60, lh: 30, gx: 4, gy: 4, mt: 8, ml: 8 },
    { id: 'ROLL_50_30', name: 'Thermal Roll 1-Col (50 × 30 mm)', w: 50, h: 30, cols: 1, lw: 48, lh: 28, gx: 0, gy: 0, mt: 1, ml: 1 },
    { id: 'ROLL_40_25', name: 'Thermal Roll 1-Col (40 × 25 mm)', w: 40, h: 25, cols: 1, lw: 38, lh: 23, gx: 0, gy: 0, mt: 1, ml: 1 },
    { id: 'ROLL_105_30', name: 'Thermal Roll 2-Col (105 × 30 mm)', w: 105, h: 30, cols: 2, lw: 50, lh: 28, gx: 3, gy: 0, mt: 1, ml: 1 },
    { id: 'ROLL_100_50', name: 'Shipping Sticker (100 × 50 mm)', w: 100, h: 50, cols: 1, lw: 96, lh: 46, gx: 0, gy: 0, mt: 2, ml: 2 },
    { id: 'CUSTOM', name: 'Custom Paper Size (mm)', w: 210, h: 297, cols: 3, lw: 50, lh: 30, gx: 4, gy: 4, mt: 5, ml: 5 }
  ],

  generateCode(prefix = '885') {
    const rand = Math.floor(100000000 + Math.random() * 900000000);
    return `${prefix}${rand}`;
  },

  defaultConfig(bc = {}) {
    return {
      paperPreset: bc.paperPreset || 'A4',
      paperWidthMm: Number(bc.paperWidthMm) || 210,
      paperHeightMm: Number(bc.paperHeightMm) || 297,
      labelWidthMm: Number(bc.labelWidthMm) || 50,
      labelHeightMm: Number(bc.labelHeightMm) || 30,
      columns: Math.max(1, Number(bc.columns) || 3),
      gapXMm: Number(bc.gapXMm ?? 4),
      gapYMm: Number(bc.gapYMm ?? 4),
      pageMarginTopMm: Number(bc.pageMarginTopMm ?? bc.pageMarginMm ?? 5),
      pageMarginLeftMm: Number(bc.pageMarginLeftMm ?? bc.pageMarginMm ?? 5),
      barcodeFormat: bc.barcodeFormat || 'CODE128',
      barWidth: Number(bc.barWidth) || 1.3,
      barcodeHeightPx: Number(bc.barcodeHeightPx) || 32,
      fontSizePx: Number(bc.fontSizePx) || 10,
      showBorder: bc.showBorder !== false,
      showCompany: bc.showCompany !== false,
      showName: bc.showName !== false,
      showBarcodeText: bc.showBarcodeText !== false,
      showPrice: bc.showPrice !== false,
      showSku: bc.showSku !== false
    };
  },

  printLabels(product, qty = 1, companyName = 'SmartBiz ERP', cfgOverrides = {}) {
    if (!window.JsBarcode) return Utils.toast('JsBarcode library not loaded', 'error');
    const cfg = this.defaultConfig(cfgOverrides);
    const code = String(product.barcode || product.sku || '000000');
    const count = Math.max(1, Math.min(300, Number(qty) || 1));
    const area = document.getElementById('print-area');
    if (!area) return;

    injectBarcodePageStyle(cfg);

    const borderCss = cfg.showBorder ? '0.4px dashed #cbd5e1' : 'none';
    let cardsHTML = '';
    for (let i = 0; i < count; i++) {
      cardsHTML += `
        <div class="label-card" style="width:${cfg.labelWidthMm}mm;height:${cfg.labelHeightMm}mm;box-sizing:border-box;padding:1.5mm 2mm;border:${borderCss};display:flex;flex-direction:column;justify-content:center;align-items:center;overflow:hidden;page-break-inside:avoid;break-inside:avoid;">
          ${cfg.showCompany ? `<div style="font-size:${Math.max(7, cfg.fontSizePx - 2)}px;font-weight:700;text-transform:uppercase;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:100%;">${companyName}</div>` : ''}
          ${cfg.showName ? `<div style="font-size:${cfg.fontSizePx}px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:100%;">${product.name || ''}</div>` : ''}
          <svg class="bc-svg" style="max-width:96%;height:${cfg.barcodeHeightPx}px;margin:1px auto;display:block;"
            jsbarcode-value="${code}"
            jsbarcode-format="${cfg.barcodeFormat}"
            jsbarcode-width="${cfg.barWidth}"
            jsbarcode-height="${cfg.barcodeHeightPx}"
            jsbarcode-displayvalue="${cfg.showBarcodeText ? 'true' : 'false'}"
            jsbarcode-fontsize="${Math.max(8, cfg.fontSizePx - 1)}"
            jsbarcode-margin="1"></svg>
          ${(cfg.showSku || cfg.showPrice) ? `
            <div style="display:flex;justify-content:space-between;width:100%;font-size:${Math.max(8, cfg.fontSizePx - 1)}px;margin-top:1px;">
              ${cfg.showSku ? `<span>${product.sku || ''}</span>` : '<span></span>'}
              ${cfg.showPrice ? `<strong>${Utils.formatMoney(product.price || 0)}</strong>` : ''}
            </div>` : ''}
        </div>`;
    }

    area.innerHTML = `
      <div style="width:${cfg.paperWidthMm}mm;box-sizing:border-box;display:grid;grid-template-columns:repeat(${cfg.columns}, ${cfg.labelWidthMm}mm);column-gap:${cfg.gapXMm}mm;row-gap:${cfg.gapYMm}mm;padding-top:${cfg.pageMarginTopMm}mm;padding-left:${cfg.pageMarginLeftMm}mm;justify-content:start;">
        ${cardsHTML}
      </div>`;

    try {
      JsBarcode('.bc-svg').init();
      setTimeout(() => window.print(), 180);
    } catch (_) {
      Utils.toast(`Invalid characters for ${cfg.barcodeFormat} format — try CODE128`, 'error');
    }
  }
};
// === END OF barcode.js ===