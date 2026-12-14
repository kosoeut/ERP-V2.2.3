import { DB } from './db.js';

export const CreditGuard = {
  getCustomerDue(customer, sales = []) {
    if (!customer) return 0;
    const cid = String(customer.id || '');
    const cname = String(customer.name || '').trim().toLowerCase();
    return sales.reduce((sum, s) => {
      const due = Math.max(0, Number(s.dueAmount || 0));
      if (!due) return sum;
      const matchId = cid && String(s.customerId || '') === cid;
      const matchName = !s.customerId && cname && String(s.customerName || '').trim().toLowerCase() === cname;
      return (matchId || matchName) ? sum + due : sum;
    }, 0);
  },

  async getCustomerSummary(customerId, excludeSaleId = null) {
    if (!customerId) {
      return { hasLimit: false, creditLimit: 0, currentDue: 0, available: Infinity };
    }
    const [customers, allSales] = await Promise.all([
      DB.getAll('customers'),
      DB.getAll('sales')
    ]);
    const customer = customers.find(c => String(c.id) === String(customerId));
    const creditLimit = Math.max(0, Number(customer?.creditLimit || 0));
    const sales = excludeSaleId ? allSales.filter(s => s.id !== excludeSaleId) : allSales;
    const currentDue = this.getCustomerDue(customer, sales);
    const hasLimit = creditLimit > 0;

    return {
      hasLimit,
      creditLimit,
      currentDue,
      available: hasLimit ? Math.max(0, creditLimit - currentDue) : Infinity
    };
  },

  async checkOrder({ customerId, newDueAmount = 0, excludeSaleId = null }) {
    const info = await this.getCustomerSummary(customerId, excludeSaleId);
    const added = Math.max(0, Number(newDueAmount || 0));
    const projectedDue = info.currentDue + added;
    const exceededBy = info.hasLimit ? Math.max(0, projectedDue - info.creditLimit) : 0;
    const emp = window.ERP?.currentEmployee;
    const isAdmin = !emp || (emp.permissions || []).includes('all');

    return {
      allowed: !info.hasLimit || projectedDue <= info.creditLimit,
      hasLimit: info.hasLimit,
      creditLimit: info.creditLimit,
      currentDue: info.currentDue,
      projectedDue,
      exceededBy,
      isAdmin
    };
  },

  async checkCustomerCredit(customerId, newDueAmount = 0, excludeSaleId = null) {
    return this.checkOrder({ customerId, newDueAmount, excludeSaleId });
  }
};

export const CreditEngine = CreditGuard;
// === END OF credit.js ===