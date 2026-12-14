import { DB } from './db.js';
import { Utils } from './utils.js';

const DEFAULT_TG = {
  enabled: false,
  botToken: '',
  chatId: '',
  salesChatId: '',
  wmsChatId: '',
  onNewSale: true,
  onLowStock: true,
  onDailyClosing: true,
  onWmsInOut: true
};

function resolveTargetChatId(cfg, channel = 'default') {
  const baseId = String(cfg?.chatId || '').trim();
  if (channel === 'sales') {
    return String(cfg?.salesChatId || '').trim() || baseId;
  }
  if (channel === 'wms') {
    return String(cfg?.wmsChatId || '').trim() || baseId;
  }
  return baseId;
}

export const TelegramAlert = {
  async getConfig() {
    const rows = await DB.getAll('telegramConfig').catch(() => []);
    const row = rows.find(r => r.id === 'main') || rows[0] || {};
    return { ...DEFAULT_TG, ...row, id: row.id || 'main' };
  },

  async saveConfig(cfg) {
    const payload = { ...DEFAULT_TG, ...cfg, id: 'main' };
    await DB.save('telegramConfig', payload);
    return payload;
  },

  async sendMessage(text, overrideCfg = null, channel = 'default') {
    const cfg = overrideCfg || await this.getConfig();
    const token = String(cfg.botToken || '').trim();
    const chatId = resolveTargetChatId(cfg, channel);
    if (!token || !chatId) throw new Error('Telegram Bot Token or Chat ID is missing.');

    const url = `https://api.telegram.org/bot${encodeURIComponent(token)}/sendMessage`;
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        chat_id: chatId,
        text: String(text || ''),
        parse_mode: 'HTML',
        disable_web_page_preview: true
      })
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok || !data.ok) {
      throw new Error(data.description || `Telegram HTTP ${res.status}`);
    }
    return data;
  },

  async notifyOrderCreated(sale) {
    try {
      const cfg = await this.getConfig();
      const targetId = resolveTargetChatId(cfg, 'sales');
      if (!cfg.enabled || !cfg.onNewSale || !cfg.botToken || !targetId) return;
      const itemsText = (sale.items || [])
        .slice(0, 8)
        .map(i => `• ${i.name} × ${i.qty}`)
        .join('\n');
      const msg = [
        `<b>🧾 New Sales Order: ${sale.invoiceNo}</b>`,
        `Date: ${sale.date || Utils.today()}`,
        `Customer: <b>${sale.customerName || 'Walk-in'}</b>`,
        `Total: <b>${Utils.formatMoney(sale.grandTotal || 0)}</b> (${sale.paymentStatus || 'Paid'})`,
        itemsText ? `\n${itemsText}` : ''
      ].filter(Boolean).join('\n');
      await this.sendMessage(msg, cfg, 'sales');
    } catch (_) {}
  },

  async notifyWmsInOut({ type = 'IN', date = Utils.today(), warehouseName = '', refDocNo = '', itemsSummary = '', note = '', operatorName = '' }) {
    try {
      const cfg = await this.getConfig();
      const targetId = resolveTargetChatId(cfg, 'wms');
      if (!cfg.enabled || cfg.onWmsInOut === false || !cfg.botToken || !targetId) return;
      const isIn = String(type).toUpperCase() === 'IN';
      const msg = [
        `<b>${isIn ? '📥 WMS Inbound (IN)' : '📤 WMS Outbound (OUT)'}</b>`,
        `Location: <b>${warehouseName || '-'}</b>`,
        `Date: ${date}`,
        refDocNo ? `Ref: <code>${refDocNo}</code>` : '',
        itemsSummary ? `\n${itemsSummary}` : '',
        operatorName ? `By: ${operatorName}` : '',
        note ? `Note: ${note}` : ''
      ].filter(Boolean).join('\n');
      await this.sendMessage(msg, cfg, 'wms');
    } catch (_) {}
  },

  async notifyLowStock(lowProducts, warehouses = []) {
    try {
      const cfg = await this.getConfig();
      const targetId = resolveTargetChatId(cfg, 'default');
      if (!cfg.enabled || !cfg.onLowStock || !cfg.botToken || !targetId || !lowProducts?.length) return;
      const whMap = {};
      warehouses.forEach(w => { whMap[w.id] = w.code || w.name; });
      const lines = lowProducts.slice(0, 12).map(p => {
        const total = Object.values(p.stock || {}).reduce((a, b) => a + Number(b || 0), 0);
        const byWh = Object.entries(p.stock || {})
          .filter(([, q]) => Number(q || 0) > 0)
          .map(([wid, q]) => `${whMap[wid] || wid}:${q}`).join(', ');
        return `• <b>${p.name}</b> (${p.sku}): <b>${total}</b> / min ${p.reorderLevel || 0}${byWh ? ` [${byWh}]` : ''}`;
      }).join('\n');
      await this.sendMessage(`<b>⚠️ Low Stock Alert (${lowProducts.length})</b>\n\n${lines}`, cfg, 'default');
    } catch (_) {}
  },

  async notifyDailyClosing(closing) {
    try {
      const cfg = await this.getConfig();
      const targetId = resolveTargetChatId(cfg, 'default');
      if (!cfg.enabled || !cfg.onDailyClosing || !cfg.botToken || !targetId) return;
      const msg = [
        `<b>📊 Daily Cash Closing (${closing.date})</b>`,
        `Opening: ${Utils.formatMoney(closing.openingCash || 0)}`,
        `Cash In: +${Utils.formatMoney(closing.cashIn || 0)}`,
        `Cash Out: -${Utils.formatMoney(closing.cashOut || 0)}`,
        `Expected: <b>${Utils.formatMoney(closing.expectedCash || 0)}</b>`,
        `Counted: <b>${Utils.formatMoney(closing.countedCash || 0)}</b>`,
        `Variance: <b>${Utils.formatMoney(closing.variance || 0)}</b>`
      ].join('\n');
      await this.sendMessage(msg, cfg, 'default');
    } catch (_) {}
  }
};
// === END OF telegram.js ===
