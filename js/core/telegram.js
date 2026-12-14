import { DB } from './db.js';
import { Utils } from './utils.js';

const DEFAULT_CFG = {
  id: 'telegram_main',
  botToken: '',
  chatId: '',
  enabled: false,
  onNewSale: true,
  onLowStock: true,
  onDailyClosing: true
};

export const TelegramAlert = {
  async getConfig() {
    try {
      const list = await DB.getAll('telegramConfig');
      if (list.length) return { ...DEFAULT_CFG, ...list[0] };
    } catch (_) {}
    try {
      const cached = JSON.parse(localStorage.getItem('erp_tg_cfg') || 'null');
      if (cached) return { ...DEFAULT_CFG, ...cached };
    } catch (_) {}
    return { ...DEFAULT_CFG };
  },

  async saveConfig(cfg) {
    const clean = {
      ...DEFAULT_CFG,
      ...cfg,
      id: 'telegram_main',
      botToken: String(cfg?.botToken || '').trim(),
      chatId: String(cfg?.chatId || '').trim(),
      enabled: !!cfg?.enabled,
      onNewSale: cfg?.onNewSale !== false,
      onLowStock: cfg?.onLowStock !== false,
      onDailyClosing: cfg?.onDailyClosing !== false
    };
    try { localStorage.setItem('erp_tg_cfg', JSON.stringify(clean)); } catch (_) {}
    return DB.save('telegramConfig', clean);
  },

  async sendMessage(htmlText, overrideCfg = null) {
    const cfg = overrideCfg ? { ...DEFAULT_CFG, ...overrideCfg } : await this.getConfig();
    if (!cfg.enabled || !cfg.botToken || !cfg.chatId) return false;

    const url = `https://api.telegram.org/bot${encodeURIComponent(cfg.botToken)}/sendMessage`;
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        chat_id: cfg.chatId,
        text: htmlText,
        parse_mode: 'HTML',
        disable_web_page_preview: true
      })
    });

    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      throw new Error(errData?.description || `HTTP ${res.status}`);
    }
    return true;
  },

  async notifyOrderCreated(sale) {
    if (!sale) return false;
    const cfg = await this.getConfig();
    if (!cfg.enabled || !cfg.onNewSale) return false;
    const msg = [
      `<b>New Sales Order</b>`,
      `Invoice: <code>${sale.invoiceNo || sale.id}</code>`,
      `Customer: ${sale.customerName || 'Walk-in'}`,
      `Total: <b>${Utils.formatMoney(sale.grandTotal || 0)}</b>`,
      `Status: ${sale.paymentStatus || 'Paid'} • ${sale.deliveryStatus || 'Delivered'}`
    ].join('\n');
    return this.sendMessage(msg, cfg).catch(() => false);
  },

  async notifySale(sale) {
    return this.notifyOrderCreated(sale);
  }
};
// === END OF telegram.js ===