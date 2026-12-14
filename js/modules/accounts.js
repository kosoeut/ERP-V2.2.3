import { DB } from '../core/db.js';
import { Utils } from '../core/utils.js';
import { Audit } from '../core/audit.js';
import { TelegramAlert } from '../core/telegram.js';
import { ExcelTool } from '../core/excel.js';

const canEdit = () => (window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true);

function buildPaymentRow(p, isAr) {
  const due = Math.max(0, Number(p.dueAmount || 0));
  const total = Number(p.grandTotal || p.total || 0);
  const paid = Math.max(0, total - due);
  const stCls = due <= 0
    ? 'bg-emerald-100 text-emerald-700'
    : paid > 0
      ? 'bg-amber-100 text-amber-800'
      : 'bg-rose-100 text-rose-700';
  const stText = due <= 0 ? 'Paid' : paid > 0 ? 'Partial' : 'Unpaid';

  return `
    <tr class="hover:bg-slate-50">
      <td class="p-2.5">
        <div class="font-mono font-bold text-slate-800">${p.invoiceNo || p.poNo || p.id}</div>
        <div class="text-[10px] text-slate-400">${p.date || '-'}</div>
      </td>
      <td class="p-2.5 font-semibold text-slate-700">${isAr ? (p.customerName || '-') : (p.supplierName || '-')}</td>
      <td class="p-2.5 text-right font-semibold text-slate-700">${Utils.formatMoney(total)}</td>
      <td class="p-2.5 text-right font-semibold text-emerald-600">${Utils.formatMoney(paid)}</td>
      <td class="p-2.5 text-right font-bold ${due > 0 ? 'text-rose-600' : 'text-emerald-600'}">${Utils.formatMoney(due)}</td>
      <td class="p-2.5"><span class="badge ${stCls}">${stText}</span></td>
      <td class="p-2.5 text-center">
        ${due > 0
          ? `<button type="button" data-settle-type="${isAr ? 'sales' : 'purchases'}" data-settle-id="${p.id}" class="btn-primary text-[11px] py-1 px-2.5">Record Payment</button>`
          : `<span class="text-[10px] text-slate-400">Settled</span>`}
      </td>
    </tr>
  `;
}

export async function renderPayments(container) {
  let activeTab = 'ar';
  let searchQ = '';
  let latestRows = [];

  container.innerHTML = `
    <div id="acc-pay-kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <div class="card p-3.5 mb-4 flex flex-wrap gap-3 justify-between items-center">
      <div class="flex gap-2">
        <button type="button" id="tab-ar" class="btn-primary text-xs">A/R (Customers Due)</button>
        <button type="button" id="tab-ap" class="btn-secondary text-xs">A/P (Suppliers Due)</button>
      </div>
      <div class="flex flex-wrap gap-2 items-center">
        <input id="acc-pay-search" class="input-field text-xs py-1.5 w-56" placeholder="Search invoice, PO, party..." />
        <button type="button" id="acc-pay-exp" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-500">
            <tr>
              <th class="p-2.5">Doc No. / Date</th>
              <th class="p-2.5">Party</th>
              <th class="p-2.5 text-right">Total</th>
              <th class="p-2.5 text-right">Paid</th>
              <th class="p-2.5 text-right">Balance Due</th>
              <th class="p-2.5">Status</th>
              <th class="p-2.5 text-center">Action</th>
            </tr>
          </thead>
          <tbody id="acc-pay-tbody" class="divide-y"></tbody>
        </table>
      </div>
    </div>
  `;

  const refresh = async () => {
    const [sales, purchases, payMethods] = await Promise.all([
      DB.getAll('sales'),
      DB.getAll('purchases'),
      DB.getAll('paymentMethods')
    ]);

    const arTotal = sales.reduce((s, x) => s + Math.max(0, Number(x.dueAmount || 0)), 0);
    const apTotal = purchases.reduce((s, x) => s + Math.max(0, Number(x.dueAmount || 0)), 0);
    const arOpenCount = sales.filter(x => Number(x.dueAmount || 0) > 0).length;
    const apOpenCount = purchases.filter(x => Number(x.dueAmount || 0) > 0).length;

    document.getElementById('acc-pay-kpis').innerHTML = `
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Total A/R Receivable</p><p class="text-lg font-extrabold text-amber-600 mt-0.5">${Utils.formatMoney(arTotal)}</p><p class="text-[10px] text-slate-400 mt-0.5">${arOpenCount} open invoice(s)</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Total A/P Payable</p><p class="text-lg font-extrabold text-rose-600 mt-0.5">${Utils.formatMoney(apTotal)}</p><p class="text-[10px] text-slate-400 mt-0.5">${apOpenCount} open PO(s)</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Net Working A/R - A/P</p><p class="text-lg font-extrabold ${(arTotal - apTotal) >= 0 ? 'text-blue-600' : 'text-rose-600'} mt-0.5">${Utils.formatMoney(arTotal - apTotal)}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Payment Methods</p><p class="text-lg font-extrabold text-slate-800 mt-0.5">${payMethods.length}</p></div>
    `;

    const isAr = activeTab === 'ar';
    document.getElementById('tab-ar').className = isAr ? 'btn-primary text-xs' : 'btn-secondary text-xs';
    document.getElementById('tab-ap').className = !isAr ? 'btn-primary text-xs' : 'btn-secondary text-xs';

    const q = searchQ.trim().toLowerCase();
    const sourceList = (isAr ? sales : purchases).filter(item => {
      if (!q) return true;
      const hay = [item.invoiceNo, item.poNo, item.customerName, item.supplierName, item.date].join(' ').toLowerCase();
      return hay.includes(q);
    });
    latestRows = sourceList;

    document.getElementById('acc-pay-tbody').innerHTML = !sourceList.length
      ? '<tr><td colspan="7" class="p-8 text-center text-slate-400">No records found.</td></tr>'
      : sourceList.slice().reverse().map(item => buildPaymentRow(item, isAr)).join('');

    const activeMethods = payMethods.filter(m => m.active !== false);
    const methodOpts = (activeMethods.length ? activeMethods.map(m => m.name) : ['Cash', 'KBZ Pay', 'Bank'])
      .map(name => `<option value="${name}">${name}</option>`).join('');

    document.querySelectorAll('[data-settle-id]').forEach(btn => {
      btn.onclick = () => {
        const colName = btn.dataset.settleType;
        const docId = btn.dataset.settleId;
        const rec = (colName === 'sales' ? sales : purchases).find(x => x.id === docId);
        if (!rec) return;
        const maxDue = Math.max(0, Number(rec.dueAmount || 0));

        Utils.openModal(colName === 'sales' ? 'Record Customer Receipt (A/R)' : 'Record Supplier Payment (A/P)', `
          <form id="acc-settle-form" class="space-y-3 text-xs">
            <div class="p-2.5 rounded-lg bg-slate-50 flex justify-between">
              <div><b>${rec.invoiceNo || rec.poNo || rec.id}</b> • ${rec.customerName || rec.supplierName || '-'}</div>
              <div class="font-bold text-rose-600">Due: ${Utils.formatMoney(maxDue)}</div>
            </div>
            <div class="grid grid-cols-2 gap-2.5">
              <div><label class="font-bold block mb-1">Payment Date</label><input name="date" type="date" value="${Utils.today()}" class="input-field" required /></div>
              <div><label class="font-bold block mb-1">Method</label><select name="method" class="input-field">${methodOpts}</select></div>
            </div>
            <div class="grid grid-cols-2 gap-2.5">
              <div><label class="font-bold block mb-1">Amount</label><input name="amount" type="number" step="any" min="0.01" max="${maxDue}" value="${maxDue}" class="input-field" required /></div>
              <div><label class="font-bold block mb-1">Reference No.</label><input name="refNo" class="input-field" placeholder="Optional ref..." /></div>
            </div>
            <div><label class="font-bold block mb-1">Note</label><input name="note" class="input-field" placeholder="Payment remark..." /></div>
            <div class="flex justify-end gap-2 pt-2">
              <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
              <button type="submit" class="btn-primary">Save Payment</button>
            </div>
          </form>
        `, 'md');

        document.getElementById('acc-settle-form').onsubmit = async (e) => {
          e.preventDefault();
          const fd = new FormData(e.target);
          const amt = Math.min(maxDue, Math.max(0, Number(fd.get('amount') || 0)));
          if (amt <= 0) return Utils.toast('Enter valid payment amount', 'error');

          const newDue = Math.max(0, maxDue - amt);
          rec.dueAmount = newDue;
          rec.paymentStatus = newDue <= 0 ? 'Paid' : 'Partial';
          await DB.save(colName, rec);

          await DB.save('payments', {
            date: String(fd.get('date') || Utils.today()),
            direction: colName === 'sales' ? 'IN' : 'OUT',
            method: String(fd.get('method') || 'Cash'),
            amount: amt,
            refNo: String(fd.get('refNo') || rec.invoiceNo || rec.poNo || '').trim(),
            partyName: rec.customerName || rec.supplierName || '-',
            note: String(fd.get('note') || '').trim()
          });

          await Audit.log(colName === 'sales' ? 'AR_PAYMENT' : 'AP_PAYMENT', 'accounts', `${rec.invoiceNo || rec.poNo}: ${Utils.formatMoney(amt)}`);
          Utils.closeModal();
          Utils.toast('Payment recorded & Cashbook updated!');
          refresh();
        };
      };
    });

    Utils.enableTableSort?.(container);
  };

  document.getElementById('tab-ar').onclick = () => { activeTab = 'ar'; refresh(); };
  document.getElementById('tab-ap').onclick = () => { activeTab = 'ap'; refresh(); };
  document.getElementById('acc-pay-search').oninput = (e) => { searchQ = e.target.value; refresh(); };
  document.getElementById('acc-pay-exp').onclick = () => {
    const isAr = activeTab === 'ar';
    const rows = latestRows.map(p => {
      const total = Number(p.grandTotal || p.total || 0);
      const due = Math.max(0, Number(p.dueAmount || 0));
      return {
        DocNo: p.invoiceNo || p.poNo || p.id,
        Date: p.date || '',
        Party: isAr ? (p.customerName || '') : (p.supplierName || ''),
        Total: total,
        Paid: Math.max(0, total - due),
        BalanceDue: due,
        Status: p.paymentStatus || (due <= 0 ? 'Paid' : 'Unpaid')
      };
    });
    ExcelTool.exportJSON(rows, `${isAr ? 'AR_Receivables' : 'AP_Payables'}_${Utils.today()}.xlsx`, isAr ? 'AR' : 'AP');
  };

  await refresh();
}

export async function renderExpenses(container) {
  let searchQ = '';
  let latestExpenses = [];

  container.innerHTML = `
    <div id="acc-exp-kpis" class="grid grid-cols-1 sm:grid-cols-3 gap-3 mb-4"></div>

    <div class="card p-3.5 mb-4 flex flex-wrap gap-3 justify-between items-center">
      <input id="acc-exp-search" class="input-field text-xs py-1.5 w-60" placeholder="Search expense category, note, voucher..." />
      <div class="flex flex-wrap gap-2">
        <button type="button" id="acc-exp-export" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="acc-exp-import" accept=".xlsx,.csv" class="hidden" /></label>
        <button id="acc-exp-add" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Record Expense</button>
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-500">
            <tr>
              <th class="p-2.5">Date / Voucher</th>
              <th class="p-2.5">Category</th>
              <th class="p-2.5">Method</th>
              <th class="p-2.5">Note</th>
              <th class="p-2.5 text-right">Amount</th>
              <th class="p-2.5 text-center">Action</th>
            </tr>
          </thead>
          <tbody id="acc-exp-tbody" class="divide-y"></tbody>
        </table>
      </div>
    </div>
  `;

  const refresh = async () => {
    const [expenses, expCats, payMethods] = await Promise.all([
      DB.getAll('expenses'),
      DB.getAll('expenseCategories'),
      DB.getAll('paymentMethods')
    ]);
    latestExpenses = expenses;

    const today = Utils.today();
    const monthPrefix = today.slice(0, 7);
    const totalAll = expenses.reduce((s, x) => s + Number(x.amount || 0), 0);
    const totalMonth = expenses.filter(x => (x.date || '').startsWith(monthPrefix)).reduce((s, x) => s + Number(x.amount || 0), 0);

    document.getElementById('acc-exp-kpis').innerHTML = `
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">This Month Expenses</p><p class="text-lg font-extrabold text-rose-600 mt-0.5">${Utils.formatMoney(totalMonth)}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Cumulative Expenses</p><p class="text-lg font-extrabold text-slate-800 mt-0.5">${Utils.formatMoney(totalAll)}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Expense Vouchers</p><p class="text-lg font-extrabold text-blue-600 mt-0.5">${expenses.length}</p></div>
    `;

    const q = searchQ.trim().toLowerCase();
    const filtered = expenses.filter(x => {
      if (!q) return true;
      return [x.category, x.note, x.description, x.voucherNo, x.date].join(' ').toLowerCase().includes(q);
    });

    document.getElementById('acc-exp-tbody').innerHTML = !filtered.length
      ? '<tr><td colspan="6" class="p-8 text-center text-slate-400">No expense records found.</td></tr>'
      : filtered.slice().reverse().map(x => `
          <tr class="hover:bg-slate-50">
            <td class="p-2.5"><div class="font-semibold text-slate-800">${x.date || '-'}</div><div class="text-[10px] font-mono text-slate-400">${x.voucherNo || x.id}</div></td>
            <td class="p-2.5"><span class="badge bg-slate-100 text-slate-700">${x.category || 'General'}</span></td>
            <td class="p-2.5 text-slate-600">${x.paymentMethod || x.method || 'Cash'}</td>
            <td class="p-2.5 text-slate-600">${x.note || x.description || '-'}</td>
            <td class="p-2.5 text-right font-bold text-rose-600">${Utils.formatMoney(x.amount || 0)}</td>
            <td class="p-2.5 text-center">
              ${canEdit()
                ? `<button type="button" data-exp-del="${x.id}" class="text-rose-600 hover:underline font-semibold">Delete</button>`
                : `<span class="text-[10px] text-slate-300">-</span>`}
            </td>
          </tr>
        `).join('');

    document.querySelectorAll('[data-exp-del]').forEach(btn => {
      btn.onclick = async () => {
        if (!confirm('Delete this expense voucher?')) return;
        await DB.remove('expenses', btn.dataset.expDel);
        Utils.toast('Expense deleted');
        refresh();
      };
    });

    const catOpts = (expCats.length ? expCats.map(c => c.name) : ['Utilities', 'Salary', 'Rent', 'Transport', 'Office Supply'])
      .map(c => `<option value="${c}">${c}</option>`).join('');
    const methodOpts = (payMethods.filter(m => m.active !== false).map(m => m.name).length
      ? payMethods.filter(m => m.active !== false).map(m => m.name)
      : ['Cash', 'KBZ Pay', 'Bank']).map(m => `<option value="${m}">${m}</option>`).join('');

    document.getElementById('acc-exp-add').onclick = () => {
      Utils.openModal('New Operating Expense', `
        <form id="acc-exp-form" class="space-y-3 text-xs">
          <div class="grid grid-cols-2 gap-2.5">
            <div><label class="font-bold block mb-1">Date</label><input name="date" type="date" value="${today}" class="input-field" required /></div>
            <div><label class="font-bold block mb-1">Category</label><select name="category" class="input-field">${catOpts}</select></div>
          </div>
          <div class="grid grid-cols-2 gap-2.5">
            <div><label class="font-bold block mb-1">Payment Method</label><select name="paymentMethod" class="input-field">${methodOpts}</select></div>
            <div><label class="font-bold block mb-1">Amount</label><input name="amount" type="number" step="any" min="0.01" class="input-field" required /></div>
          </div>
          <div><label class="font-bold block mb-1">Note / Description</label><input name="note" class="input-field" placeholder="Expense details..." /></div>
          <div class="flex justify-end gap-2 pt-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
            <button type="submit" class="btn-primary">Save Expense</button>
          </div>
        </form>
      `, 'md');

      document.getElementById('acc-exp-form').onsubmit = async (e) => {
        e.preventDefault();
        const fd = new FormData(e.target);
        const voucherNo = Utils.genDocNo('EXP');
        await DB.save('expenses', {
          voucherNo,
          date: String(fd.get('date') || today),
          category: String(fd.get('category') || 'General'),
          paymentMethod: String(fd.get('paymentMethod') || 'Cash'),
          amount: Math.abs(Number(fd.get('amount') || 0)),
          note: String(fd.get('note') || '').trim()
        });
        await Audit.log('EXPENSE_CREATED', 'accounts', `${voucherNo}: ${Utils.formatMoney(fd.get('amount'))}`);
        TelegramAlert.sendMessage?.(`<b>Expense Recorded</b>\nVoucher: <code>${voucherNo}</code>\nCategory: ${fd.get('category')}\nAmount: <b>${Utils.formatMoney(fd.get('amount'))}</b>`).catch(() => {});
        Utils.closeModal();
        Utils.toast('Expense saved & Cashbook updated!');
        refresh();
      };
    };

    Utils.enableTableSort?.(container);
  };

  document.getElementById('acc-exp-search').oninput = (e) => { searchQ = e.target.value; refresh(); };
  document.getElementById('acc-exp-export').onclick = () => {
    const rows = latestExpenses.map(x => ({
      Date: x.date || '',
      VoucherNo: x.voucherNo || x.id,
      Category: x.category || 'General',
      PaymentMethod: x.paymentMethod || x.method || 'Cash',
      Amount: Number(x.amount || 0),
      Note: x.note || x.description || ''
    }));
    ExcelTool.exportJSON(rows, `Expenses_${Utils.today()}.xlsx`, 'Expenses');
  };
  document.getElementById('acc-exp-import').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const amount = Math.abs(Number(r.Amount || r.amount || 0));
      if (!amount) continue;
      await DB.save('expenses', {
        voucherNo: String(r.VoucherNo || r.voucherNo || Utils.genDocNo('EXP')).trim(),
        date: String(r.Date || r.date || Utils.today()).trim(),
        category: String(r.Category || r.category || 'General').trim(),
        paymentMethod: String(r.PaymentMethod || r.paymentMethod || 'Cash').trim(),
        amount,
        note: String(r.Note || r.note || '').trim()
      });
    }
    Utils.toast('Expenses imported!');
    refresh();
  });

  await refresh();
}

export const renderAccounts = renderPayments;
// === END OF accounts.js ===