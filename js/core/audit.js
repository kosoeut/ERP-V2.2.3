import { DB } from './db.js';

export const Audit = {
  async log(action, module, details = '') {
    const emp = window.ERP?.currentEmployee;
    await DB.save('auditLogs', {
      timestamp: new Date().toISOString(),
      employeeId: emp?.id || 'system',
      employeeName: emp?.name || 'System',
      action,
      module,
      details
    });
  }
};