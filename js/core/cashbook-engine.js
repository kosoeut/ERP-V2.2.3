import { DB } from './db.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';
import { TelegramAlert } from './telegram.js';

export const CashbookEngine = {
  async loadLedger(filters = {}) {
    const [payMethods, payments, expenses, manualEntries, closings] = await Promise.all([
      DB.getAll('paymentMethods'),
      DB.getAll('payments'),
      DB.getAll('expenses'),
      DB.getAll('cashbookEntries'),
      DB.getAll('cashClosings')
    ]);

    const accounts = payMethods
      .filter(m => m.active !== false && String(m.type || '').toLowerCase() !== 'credit')
      .map(m => m.name);

    const rows = [];

    for (const p of payments) {
      const acc = p.method || 'Cash';
      if (String(acc).toLowerCase().includes('credit')) continue;
      if (!accounts.includes(acc)) accounts.push(acc);
      const amt = Math.abs(Number(p.amount || 0));
      const isIn = p.direction === 'IN';
      rows.push({
        date: p.date || Utils.today(),
        refNo: p.refNo || p.id,
        account: acc,
        source: isIn ? 'Payment Receipt' : 'Supplier / Outgoing Payment',
        description: [p.partyName, p.note].filter(Boolean).join(' • ') || '-',
        inAmt: isIn ? amt : 0,
        outAmt: isIn ? 0 : amt,
        removable: false,
        rawId: p.id
      });
    }

    for (const e of expenses) {
      const acc = e.paymentMethod || e.method || 'Cash';
      if (String(acc).toLowerCase().includes('credit')) continue;
      if (!accounts.includes(acc)) accounts.push(acc);
      rows.push({
        date: e.date || Utils.today(),
        refNo: e.voucherNo || e.id,
        account: acc,
        source: `Expense (${e.category || 'General'})`,
        description: e.note || e.description || '-',
        inAmt: 0,
        outAmt: Math.abs(Number(e.amount || 0)),
        removable: false,
        rawId: e.id
      });
    }

    for (const m of manualEntries) {
      const acc = m.account || 'Cash';
      if (!accounts.includes(acc)) accounts.push(acc);
      const amt = Math.abs(Number(m.amount || 0));
      const isIn = m.direction === 'IN';
      rows.push({
        date: m.date || Utils.today(),
        refNo: m.refNo || m.id,
        account: acc,
        source: m.entryType || 'Manual Entry',
        description: m.note || '-',
        inAmt: isIn ? amt : 0,
        outAmt: isIn ? 0 : amt,
        removable: true,
        rawId: m.id
      });
    }

    rows.sort((a, b) => (a.date || '').localeCompare(b.date || '') || String(a.refNo).localeCompare(String(b.refNo)));

    const accountTotals = {};
    accounts.forEach(a => { accountTotals[a] = { inAmt: 0, outAmt: 0, balance: 0 }; });

    let running = 0;
    const filteredLedger = [];
    let totalIn = 0;
    let totalOut = 0;

    for (const r of rows) {
      const at = accountTotals[r.account] || (accountTotals[r.account] = { inAmt: 0, outAmt: 0, balance: 0 });
      at.inAmt += r.inAmt;
      at.outAmt += r.outAmt;
      at.balance = at.inAmt - at.outAmt;

      const matchFrom = !filters.fromDate || r.date >= filters.fromDate;
      const matchTo = !filters.toDate || r.date <= filters.toDate;
      const matchAcc = !filters.account || r.account === filters.account;

      if (matchFrom && matchTo && matchAcc) {
        running += (r.inAmt - r.outAmt);
        totalIn += r.inAmt;
        totalOut += r.outAmt;
        filteredLedger.push({ ...r, runningBalance: running });
      }
    }

    const grandBalance = Object.values(accountTotals).reduce((s, a) => s + a.balance, 0);

    return {
      accounts,
      accountTotals,
      ledger: filteredLedger,
      closings: closings.slice().reverse(),
      summary: { totalIn, totalOut, netFlow: totalIn - totalOut, grandBalance }
    };
  },

  async addManualEntry({ date, account, direction = 'IN', entryType = 'Manual', amount, note = '' }) {
    const amt = Math.abs(Number(amount || 0));
    if (amt <= 0) throw new Error('Amount must be greater than 0');
    const refNo = Utils.genDocNo('CB');
    const rec = await DB.save('cashbookEntries', {
      refNo,
      date: date || Utils.today(),
      account: account || 'Cash',
      direction,
      entryType,
      amount: amt,
      note: String(note || '').trim()
    });
    await Audit.log('CASHBOOK_ENTRY', 'cashbook', `${refNo} (${direction} ${amt} on ${rec.account})`);
    return rec;
  },

  async transferBetweenAccounts({ date, fromAccount, toAccount, amount, note = '' }) {
    if (!fromAccount || !toAccount || fromAccount === toAccount) {
      throw new Error('From Account and To Account must be different.');
    }
    const amt = Math.abs(Number(amount || 0));
    if (amt <= 0) throw new Error('Enter valid transfer amount.');
    const refNo = Utils.genDocNo('CTR');
    const dt = date || Utils.today();
    const remark = String(note || '').trim();

    await DB.save('cashbookEntries', {
      refNo: `${refNo}-OUT`, date: dt, account: fromAccount, direction: 'OUT',
      entryType: 'Account Transfer', amount: amt, note: `To ${toAccount}${remark ? ' • ' + remark : ''}`
    });
    await DB.save('cashbookEntries', {
      refNo: `${refNo}-IN`, date: dt, account: toAccount, direction: 'IN',
      entryType: 'Account Transfer', amount: amt, note: `From ${fromAccount}${remark ? ' • ' + remark : ''}`
    });
    await Audit.log('CASHBOOK_TRANSFER', 'cashbook', `${refNo}: ${fromAccount} -> ${toAccount} (${amt})`);
    return true;
  },

  async saveDailyClosing({ date, account, systemBalance, actualCounted, note = '' }) {
    const sys = Number(systemBalance || 0);
    const act = Number(actualCounted || 0);
    const variance = act - sys;
    const closingNo = Utils.genDocNo('CLS');
    const rec = await DB.save('cashClosings', {
      closingNo,
      date: date || Utils.today(),
      account: account || 'Cash',
      systemBalance: sys,
      actualCounted: act,
      variance,
      note: String(note || '').trim()
    });
    await Audit.log('DAILY_CLOSING', 'cashbook', `${closingNo} (${rec.account}): Var ${variance}`);
    TelegramAlert.sendMessage?.(
      `<b>Daily Cash Closing</b>\nRef: <code>${closingNo}</code>\nAccount: ${rec.account}\nSystem: ${Utils.formatMoney(sys)}\nActual: ${Utils.formatMoney(act)}\nVariance: <b>${Utils.formatMoney(variance)}</b>`
    ).catch(() => {});
    return rec;
  }
};
// === END OF cashbook-engine.js ===