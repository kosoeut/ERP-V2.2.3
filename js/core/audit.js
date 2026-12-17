import { DB } from './db.js';
import { Utils } from './utils.js';

export const Audit = {
  async log(action, module, details = '') {
    const emp = window.ERP?.currentEmployee;
    await DB.save('auditLogs', {
      timestamp: Utils.nowLocal(),
      employeeId: emp?.id || 'system',
      employeeName: emp?.name || 'System',
      action,
      module,
      details
    });
  }
};
// === END OF audit.js ===
