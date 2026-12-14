import { DB } from './db.js';
import { Utils } from './utils.js';

const ALL_COLLECTIONS = [
  'settings', 'employees', 'warehouses', 'warehouseBins', 'wmsLogs',
  'productCategories', 'expenseCategories', 'paymentMethods', 'taxTiers',
  'paymentTerms', 'customerTiers', 'promotions', 'products', 'customers',
  'suppliers', 'sales', 'purchases', 'quotations', 'picklists', 'deliveries',
  'returns', 'productions', 'transfers', 'adjustments', 'payments',
  'expenses', 'fifoLayers', 'cashbookEntries', 'cashClosings', 'serials',
  'consignments', 'pointsLedger', 'telegramConfig', 'auditLogs'
];

export const BackupTool = {
  async exportAllJSON() {
    try {
      const payload = {
        app: 'SmartBiz ERP',
        version: '2.2',
        exportedAt: new Date().toISOString(),
        collections: {}
      };
      for (const col of ALL_COLLECTIONS) {
        payload.collections[col] = await DB.getAll(col).catch(() => []);
      }
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `SmartBiz_ERP_v2.2_Backup_${Utils.today()}.json`;
      a.click();
      Utils.toast('Full v2.2 JSON Backup (with WMS) downloaded!');
    } catch (err) {
      Utils.toast('Backup export failed: ' + err.message, 'error');
    }
  },

  async importAllJSON(file, onDone = null) {
    if (!file) return;
    if (!confirm('Restore data from this JSON backup? Existing records with matching IDs will be updated.')) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const cols = parsed.collections || parsed;
      let count = 0;

      for (const [col, rows] of Object.entries(cols)) {
        if (!Array.isArray(rows)) continue;
        for (const row of rows) {
          if (row && typeof row === 'object') {
            await DB.save(col, row);
            count++;
          }
        }
      }
      await DB.clearCache?.();
      Utils.toast(`Restored ${count} record(s) successfully!`);
      if (typeof onDone === 'function') onDone();
    } catch (err) {
      Utils.toast('Backup restore failed: ' + err.message, 'error');
    }
  }
};
// === END OF backup.js ===