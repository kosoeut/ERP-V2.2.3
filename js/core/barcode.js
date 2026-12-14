import { Utils } from './utils.js';

function makeQrSvg(text, sizePx = 72) {
  if (typeof window.qrcode !== 'function') return '';
  const qr = window.qrcode(0, 'M');
  qr.addData(String(text || ''));
  qr.make();
  const raw = qr.createSvgTag({ scalable: true, margin: 1 });
  return raw.replace('<svg ', `<svg style="width:${sizePx}px;height:${sizePx}px;display:block;margin:0 auto;" `);
}

export const BarcodeTool = {
  PAPER_PRESETS: [
    { id: 'ROLL_50x30', name: 'Thermal Roll 50×30 mm (1 Col)', w: 50, h: 30, cols: 1, lw: 48, lh: 28, gx: 0, gy: 0, mt: 1, ml: 1 },
    { id: 'ROLL_40x30', name: 'Thermal Roll 40×30 mm (1 Col)', w: 40, h: 30, cols: 1, lw: 38, lh: 28, gx: 0, gy: 0, mt: 1, ml: 1 },
    { id: 'ROLL_35x25', name: 'Thermal Roll 35×25 mm (2 Col)', w: 74, h: 25, cols: 2, lw: 35, lh: 23, gx: 2, gy: 0, mt: 1, ml: 1 },
    { id: 'A4_40', name: 'A4 Sheet — 40 Labels (4×10)', w: 210, h: 297, cols: 4, lw: 48, lh: 27, gx: 2, gy: 2, mt: 8, ml: 6 },
    { id: 'A4_24', name: 'A4 Sheet — 24 Labels (3×8)', w: 210, h: 297, cols: 3, lw: 64, lh: 34, gx: 3, gy: 2, mt: 8, ml: 6 },
    { id: 'CUSTOM', name: 'Custom Paper Size (mm)', w: 210, h: 297, cols: 3, lw: 50, lh: 30, gx: 2, gy: 2, mt: 5, ml: 5 }
  ],

  defaultConfig(saved = {}) {
    return {
      paperPreset: 'ROLL_50x30',
      paperWidthMm: 50,
      paperHeightMm: 30,
      labelWidthMm: 48,
      labelHeightMm: 28,
      columns: 1,
      gapXMm: 0,
      gapYMm: 0,
      pageMarginTopMm: 1,
      pageMarginLeftMm: 1,
      barcodeFormat: 'QR', // Default QR for fast phone scanning
      barWidth: 1.3,
      barcodeHeightPx: 48,
      fontSizePx: 9,
      showCompany: true,
      showName: true,
      showBarcodeText: true,
      showSku: true,
      showPrice: true,
      showBorder: false,
      ...saved
    };
  },

  printLabels(product, count = 1, companyName = 'SmartBiz ERP', customCfg = {}) {
    if (!product) return;
    const cfg = this.defaultConfig(customCfg);
    const code = String(product.barcode || product.sku || product.id || '').trim();
    if (!code) return Utils.toast('Product has no SKU or Barcode to print', 'error');

    const qty = Math.max(1, Math.min(200, Number(count) || 1));
    const isQR = cfg.barcodeFormat === 'QR';
    const area = document.getElementById('print-area');
    if (!area) return;

    let styleEl = document.getElementById('erp-dynamic-page-style');
    if (!styleEl) {
      styleEl = document.createElement('style');
      styleEl.id = 'erp-dynamic-page-style';
      document.head.appendChild(styleEl);
    }
    styleEl.textContent = `
      @media print {
        @page { size: ${cfg.paperWidthMm}mm ${cfg.paperHeightMm}mm; margin: 0; }
        body { margin: 0; padding: 0; }
      }
    `;

    const qrSizePx = Math.max(36, Math.min(120, Number(cfg.barcodeHeightPx) || 48));
    const qrSvg = isQR ? makeQrSvg(code, qrSizePx) : '';

    const labelsHtml = Array.from({ length: qty }, (_, idx) => `
      <div style="
        width:${cfg.labelWidthMm}mm;
        height:${cfg.labelHeightMm}mm;
        box-sizing:border-box;
        padding:1.5mm;
        ${cfg.showBorder ? 'border:1px dashed #94a3b8;' : ''}
        display:flex;
        flex-direction:${isQR ? 'row' : 'column'};
        align-items:center;
        justify-content:${isQR ? 'flex-start' : 'center'};
        gap:${isQR ? '2mm' : '0.5mm'};
        overflow:hidden;
        page-break-inside:avoid;
        background:#fff;
      ">
        ${isQR ? `
          <div style="flex-shrink:0;">${qrSvg || `<div style="font-size:8px;">QR Error</div>`}</div>
          <div style="flex:1;min-width:0;text-align:left;line-height:1.25;font-size:${cfg.fontSizePx}px;">
            ${cfg.showCompany ? `<div style="font-size:${Math.max(7, cfg.fontSizePx - 1)}px;color:#475569;font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${companyName}</div>` : ''}
            ${cfg.showName ? `<div style="font-weight:800;color:#0f172a;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;">${product.name || ''}</div>` : ''}
            ${cfg.showSku || cfg.showBarcodeText ? `<div style="font-family:monospace;font-size:${Math.max(7, cfg.fontSizePx - 1)}px;color:#334155;">${code}</div>` : ''}
            ${cfg.showPrice ? `<div style="font-weight:800;color:#0f172a;margin-top:1px;">${Utils.formatMoney(product.price || 0)}</div>` : ''}
          </div>
        ` : `
          ${cfg.showCompany ? `<div style="font-size:${Math.max(7, cfg.fontSizePx - 1)}px;font-weight:700;color:#475569;">${companyName}</div>` : ''}
          ${cfg.showName ? `<div style="font-size:${cfg.fontSizePx}px;font-weight:700;text-align:center;max-width:100%;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${product.name || ''}</div>` : ''}
          <svg id="bc-lbl-${idx}" style="max-width:100%;"></svg>
          <div style="font-size:${Math.max(7, cfg.fontSizePx - 1)}px;display:flex;gap:6px;justify-content:center;">
            ${cfg.showSku ? `<span style="font-family:monospace;">${product.sku || ''}</span>` : ''}
            ${cfg.showPrice ? `<strong>${Utils.formatMoney(product.price || 0)}</strong>` : ''}
          </div>
        `}
      </div>
    `).join('');

    area.innerHTML = `
      <div style="
        padding-top:${cfg.pageMarginTopMm}mm;
        padding-left:${cfg.pageMarginLeftMm}mm;
        display:grid;
        grid-template-columns:repeat(${cfg.columns}, ${cfg.labelWidthMm}mm);
        column-gap:${cfg.gapXMm}mm;
        row-gap:${cfg.gapYMm}mm;
      ">
        ${labelsHtml}
      </div>
    `;

    if (!isQR) {
      if (!window.JsBarcode) return Utils.toast('JsBarcode library not loaded', 'error');
      for (let i = 0; i < qty; i++) {
        try {
          window.JsBarcode(`#bc-lbl-${i}`, code, {
            format: cfg.barcodeFormat || 'CODE128',
            width: Number(cfg.barWidth) || 1.3,
            height: Number(cfg.barcodeHeightPx) || 32,
            displayValue: cfg.showBarcodeText !== false,
            fontSize: Number(cfg.fontSizePx) || 10,
            margin: 1
          });
        } catch (_) {
          return Utils.toast(`Invalid code "${code}" for format ${cfg.barcodeFormat}`, 'error');
        }
      }
    }

    setTimeout(() => window.print(), 160);
  }
};
// === END OF barcode.js ===
