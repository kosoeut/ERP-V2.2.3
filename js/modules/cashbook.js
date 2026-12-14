import { DB } from '../core/db.js';
import { CashbookEngine } from '../core/cashbook-engine.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';

const canEdit = () => (window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true);

export async function renderCashbook(container) {
  let state = {
    fromDate: '',
    toDate: '',
    account: ''
  };
  let latestLedger = [];

  container.innerHTML = `
    <div id="cb-kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <div class="card p-3.5 mb-4 flex flex-wrap gap-3 justify-between items-end">
      <div class="flex flex-wrap gap-2.5 items-end">
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-400 block">From Date</label>
          <input id="cb-from" type="date" class="input-field text-xs py-1.5" />
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-400 block">To Date</label>
          <input id="cb-to" type="date" class="input-field text-xs py-1.5" />
        </div>
        <div>
          <label class="text-[10px] font-bold uppercase text-slate-400 block">Account</label>
          <select id="cb-acc" class="input-field text-xs py-1.5 w-40">
            <option value="">All Accounts</option>
          </select>
        </div>
        <button id="cb-clear" class="btn-secondary text-xs py-1.5">Reset</button>
      </div>

      <div class="flex flex-wrap gap-2">
        <button id="cb-exp-excel" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        <button id="cb-add-entry" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Cash / Bank Entry</button>
        <button id="cb-transfer" class="btn-secondary text-xs"><i class="fa-solid fa-right-left text-blue-600"></i> Transfer</button>
        <button id="cb-closing" class="btn-secondary text-xs"><i class="fa-solid fa-clipboard-check text-emerald-600"></i> Daily Closing</button>
      </div>
    </div>

    <div id="cb-accounts-grid" class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <div class="grid grid-cols-1 lg:grid-cols-3 gap-4">
      <div class="card overflow-hidden lg:col-span-2">
        <div class="px-4 py-2.5 bg-slate-50 border-b flex justify-between items-center">
          <span class="text-xs font-bold text-slate-700"><i class="fa-solid fa-list-ul text-blue-600 mr-1.5"></i>Cashbook Ledger</span>
          <span id="cb-row-count" class="text-[11px] text-slate-400"></span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50/70 border-b text-slate-500">
              <tr>
                <th class="p-2.5">Date / Ref</th>
                <th class="p-2.5">Account</th>
                <th class="p-2.5">Type / Note</th>
                <th class="p-2.5 text-right">Cash In</th>
                <th class="p-2.5 text-right">Cash Out</th>
                <th class="p-2.5 text-right">Balance</th>
                <th class="p-2.5 text-center">Action</th>
              </tr>
            </thead>
            <tbody id="cb-ledger-body" class="divide-y"></tbody>
          </table>
        </div>
      </div>

      <div class="card overflow-hidden">
        <div class="px-4 py-2.5 bg-slate-50 border-b">
          <span class="text-xs font-bold text-slate-700"><i class="fa-solid fa-clock-rotate-left text-emerald-600 mr-1.5"></i>Daily Closing History</span>
        </div>
        <div id="cb-closings-list" class="divide-y text-xs max-h-[460px] overflow-y-auto"></div>
      </div>
    </div>
  `;

  const refresh = async () => {
    const data = await CashbookEngine.loadLedger(state);
    latestLedger = data.ledger || [];

    const accSel = document.getElementById('cb-acc');
    const prevAcc = state.account;
    accSel.innerHTML = '<option value="">All Accounts</option>' +
      data.accounts.map(a => `<option value="${a}" ${a === prevAcc ? 'selected' : ''}>${a}</option>`).join('');

    const { totalIn, totalOut, netFlow, grandBalance } = data.summary;
    document.getElementById('cb-kpis').innerHTML = `
      <div class="kpi-card">
        <p class="text-[11px] text-slate-500 font-semibold">Total Cash / Bank Balance</p>
        <p class="text-lg font-extrabold text-slate-800 mt-0.5">${Utils.formatMoney(grandBalance)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">All non-credit accounts</p>
      </div>
      <div class="kpi-card">
        <p class="text-[11px] text-slate-500 font-semibold">Period Inflow</p>
        <p class="text-lg font-extrabold text-emerald-600 mt-0.5">${Utils.formatMoney(totalIn)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">Receipts &amp; deposits</p>
      </div>
      <div class="kpi-card">
        <p class="text-[11px] text-slate-500 font-semibold">Period Outflow</p>
        <p class="text-lg font-extrabold text-rose-600 mt-0.5">${Utils.formatMoney(totalOut)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">Payments &amp; expenses</p>
      </div>
      <div class="kpi-card">
        <p class="text-[11px] text-slate-500 font-semibold">Period Net Flow</p>
        <p class="text-lg font-extrabold ${netFlow >= 0 ? 'text-blue-600' : 'text-rose-600'} mt-0.5">${Utils.formatMoney(netFlow)}</p>
        <p class="text-[10px] text-slate-400 mt-0.5">Inflow minus outflow</p>
      </div>
    `;

    document.getElementById('cb-accounts-grid').innerHTML = !data.accounts.length
      ? '<div class="card p-3 text-xs text-slate-400 col-span-full">No cash/bank payment methods configured yet.</div>'
      : data.accounts.map(acc => {
          const t = data.accountTotals[acc] || { balance: 0, inAmt: 0, outAmt: 0 };
          return `
            <div class="card p-3 flex justify-between items-center">
              <div class="min-w-0">
                <div class="text-xs font-bold text-slate-700 truncate">${acc}</div>
                <div class="text-[10px] text-slate-400">In: ${Utils.formatMoney(t.inAmt)} • Out: ${Utils.formatMoney(t.outAmt)}</div>
              </div>
              <div class="text-sm font-extrabold ${t.balance >= 0 ? 'text-blue-600' : 'text-rose-600'} shrink-0 ml-2">${Utils.formatMoney(t.balance)}</div>
            </div>`;
        }).join('');

    document.getElementById('cb-row-count').textContent = `${data.ledger.length} transaction(s)`;

    document.getElementById('cb-ledger-body').innerHTML = !data.ledger.length
      ? '<tr><td colspan="7" class="p-6 text-center text-slate-400">No cashbook entries found.</td></tr>'
      : data.ledger.slice().reverse().map(r => `
          <tr class="hover:bg-slate-50">
            <td class="p-2.5"><div class="font-semibold text-slate-800">${r.date}</div><div class="text-[10px] font-mono text-slate-400">${r.refNo}</div></td>
            <td class="p-2.5"><span class="badge bg-slate-100 text-slate-700">${r.account}</span></td>
            <td class="p-2.5"><div class="font-semibold text-slate-700">${r.source}</div><div class="text-[10px] text-slate-400 truncate max-w-xs">${r.description}</div></td>
            <td class="p-2.5 text-right font-semibold text-emerald-600">${r.inAmt > 0 ? Utils.formatMoney(r.inAmt) : '-'}</td>
            <td class="p-2.5 text-right font-semibold text-rose-600">${r.outAmt > 0 ? Utils.formatMoney(r.outAmt) : '-'}</td>
            <td class="p-2.5 text-right font-bold text-slate-800">${Utils.formatMoney(r.runningBalance)}</td>
            <td class="p-2.5 text-center">
              ${r.removable && canEdit()
                ? `<button type="button" data-cb-del="${r.rawId}" class="text-rose-600 hover:underline text-[11px] font-semibold">Delete</button>`
                : `<span class="text-[10px] text-slate-300">-</span>`}
            </td>
          </tr>`).join('');

    document.querySelectorAll('[data-cb-del]').forEach(btn => {
      btn.onclick = async () => {
        if (!confirm('Delete this manual cashbook entry?')) return;
        await DB.remove('cashbookEntries', btn.dataset.cbDel);
        Utils.toast('Entry deleted');
        refresh();
      };
    });

    document.getElementById('cb-closings-list').innerHTML = !data.closings.length
      ? '<div class="p-6 text-center text-slate-400">No daily closings recorded yet.</div>'
      : data.closings.map(c => {
          const v = Number(c.variance || 0);
          return `
            <div class="p-3">
              <div class="flex justify-between items-center">
                <span class="font-mono font-bold text-slate-800">${c.closingNo || c.date}</span>
                <span class="text-[11px] text-slate-400">${c.date}</span>
              </div>
              <div class="text-[11px] font-semibold text-blue-700 mt-0.5">${c.account}</div>
              <div class="grid grid-cols-3 gap-1 text-[10px] text-slate-500 mt-1">
                <div>Sys: <b>${Utils.formatMoney(c.systemBalance)}</b></div>
                <div>Actual: <b>${Utils.formatMoney(c.actualCounted)}</b></div>
                <div class="${v === 0 ? 'text-emerald-600' : 'text-rose-600'}">Var: <b>${Utils.formatMoney(v)}</b></div>
              </div>
              ${c.note ? `<div class="text-[10px] text-slate-400 mt-1">${c.note}</div>` : ''}
            </div>`;
        }).join('');

    Utils.enableTableSort?.(container);
    return data;
  };

  document.getElementById('cb-from').onchange = (e) => { state.fromDate = e.target.value; refresh(); };
  document.getElementById('cb-to').onchange = (e) => { state.toDate = e.target.value; refresh(); };
  document.getElementById('cb-acc').onchange = (e) => { state.account = e.target.value; refresh(); };
  document.getElementById('cb-clear').onclick = () => {
    state = { fromDate: '', toDate: '', account: '' };
    document.getElementById('cb-from').value = '';
    document.getElementById('cb-to').value = '';
    document.getElementById('cb-acc').value = '';
    refresh();
  };

  document.getElementById('cb-exp-excel').onclick = () => {
    const rows = latestLedger.map(r => ({
      Date: r.date,
      RefNo: r.refNo,
      Account: r.account,
      Source: r.source,
      Description: r.description,
      CashIn: r.inAmt || 0,
      CashOut: r.outAmt || 0,
      RunningBalance: r.runningBalance || 0
    }));
    ExcelTool.exportJSON(rows, `Cashbook_${Utils.today()}.xlsx`, 'Cashbook');
  };

  document.getElementById('cb-add-entry').onclick = async () => {
    const data = await CashbookEngine.loadLedger();
    const accOpts = (data.accounts.length ? data.accounts : ['Cash', 'KBZ Pay', 'Bank']).map(a => `<option value="${a}">${a}</option>`).join('');
    Utils.openModal('New Cash / Bank Entry', `
      <form id="cb-entry-form" class="space-y-3 text-xs">
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-bold block mb-1">Date</label><input name="date" type="date" value="${Utils.today()}" class="input-field" required /></div>
          <div><label class="font-bold block mb-1">Account</label><select name="account" class="input-field">${accOpts}</select></div>
        </div>
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-bold block mb-1">Direction</label><select name="direction" class="input-field"><option value="IN">Cash / Bank In (+)</option><option value="OUT">Cash / Bank Out (-)</option></select></div>
          <div><label class="font-bold block mb-1">Type</label><select name="entryType" class="input-field"><option value="Opening Balance">Opening Balance</option><option value="Deposit">Deposit</option><option value="Withdrawal">Withdrawal</option><option value="Manual">Manual Adjustment</option></select></div>
        </div>
        <div><label class="font-bold block mb-1">Amount</label><input name="amount" type="number" step="any" min="0.01" class="input-field" required /></div>
        <div><label class="font-bold block mb-1">Note</label><input name="note" class="input-field" placeholder="Description or reference..." /></div>
        <div class="flex justify-end gap-2 pt-2">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
          <button type="submit" class="btn-primary">Save Entry</button>
        </div>
      </form>
    `, 'md');

    document.getElementById('cb-entry-form').onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      await CashbookEngine.addManualEntry(Object.fromEntries(fd.entries()));
      Utils.closeModal();
      Utils.toast('Cashbook entry saved!');
      refresh();
    };
  };

  document.getElementById('cb-transfer').onclick = async () => {
    const data = await CashbookEngine.loadLedger();
    const accs = data.accounts.length ? data.accounts : ['Cash', 'KBZ Pay', 'Bank'];
    const opts = accs.map(a => `<option value="${a}">${a}</option>`).join('');
    Utils.openModal('Inter-Account Cash / Bank Transfer', `
      <form id="cb-trf-form" class="space-y-3 text-xs">
        <div><label class="font-bold block mb-1">Date</label><input name="date" type="date" value="${Utils.today()}" class="input-field" required /></div>
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-bold block mb-1">From Account</label><select name="fromAccount" class="input-field">${opts}</select></div>
          <div><label class="font-bold block mb-1">To Account</label><select name="toAccount" class="input-field">${opts}</select></div>
        </div>
        <div><label class="font-bold block mb-1">Amount</label><input name="amount" type="number" step="any" min="0.01" class="input-field" required /></div>
        <div><label class="font-bold block mb-1">Note</label><input name="note" class="input-field" placeholder="Transfer note..." /></div>
        <div class="flex justify-end gap-2 pt-2">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
          <button type="submit" class="btn-primary">Record Transfer</button>
        </div>
      </form>
    `, 'md');

    document.getElementById('cb-trf-form').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const fd = new FormData(e.target);
        await CashbookEngine.transferBetweenAccounts(Object.fromEntries(fd.entries()));
        Utils.closeModal();
        Utils.toast('Account transfer recorded!');
        refresh();
      } catch (err) {
        Utils.toast(err.message, 'error');
      }
    };
  };

  document.getElementById('cb-closing').onclick = async () => {
    const data = await CashbookEngine.loadLedger();
    const accs = data.accounts.length ? data.accounts : ['Cash'];
    Utils.openModal('Daily Cash / Bank Closing', `
      <form id="cb-cls-form" class="space-y-3 text-xs">
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-bold block mb-1">Date</label><input name="date" type="date" value="${Utils.today()}" class="input-field" required /></div>
          <div><label class="font-bold block mb-1">Account</label><select id="cls-acc" name="account" class="input-field">${accs.map(a => `<option value="${a}">${a}</option>`).join('')}</select></div>
        </div>
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-bold block mb-1">System Balance</label><input id="cls-sys" name="systemBalance" type="number" step="any" class="input-field bg-slate-50" readonly /></div>
          <div><label class="font-bold block mb-1">Actual Counted</label><input id="cls-act" name="actualCounted" type="number" step="any" class="input-field" required /></div>
        </div>
        <div id="cls-var-box" class="p-2.5 rounded-lg bg-slate-50 font-bold text-slate-700">Variance: 0</div>
        <div><label class="font-bold block mb-1">Note</label><input name="note" class="input-field" placeholder="Closing remarks..." /></div>
        <div class="flex justify-end gap-2 pt-2">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
          <button type="submit" class="btn-primary">Save Closing</button>
        </div>
      </form>
    `, 'md');

    const accSel = document.getElementById('cls-acc');
    const sysInp = document.getElementById('cls-sys');
    const actInp = document.getElementById('cls-act');
    const varBox = document.getElementById('cls-var-box');

    const syncSys = () => {
      const bal = Number(data.accountTotals?.[accSel.value]?.balance || 0);
      sysInp.value = bal;
      const v = (Number(actInp.value || 0)) - bal;
      varBox.textContent = `Variance: ${Utils.formatMoney(v)}`;
      varBox.className = `p-2.5 rounded-lg font-bold ${v === 0 ? 'bg-emerald-50 text-emerald-700' : 'bg-rose-50 text-rose-700'}`;
    };

    accSel.onchange = syncSys;
    actInp.oninput = syncSys;
    syncSys();

    document.getElementById('cb-cls-form').onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      await CashbookEngine.saveDailyClosing(Object.fromEntries(fd.entries()));
      Utils.closeModal();
      Utils.toast('Daily closing saved!');
      refresh();
    };
  };

  await refresh();
}
// === END OF cashbook.js ===