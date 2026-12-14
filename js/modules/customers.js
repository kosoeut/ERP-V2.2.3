import { DB } from '../core/db.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { LoyaltyEngine } from '../core/loyalty-engine.js';

function getMemberPortalUrl(memberCode = '') {
  try {
    const base = new URL('./member.html', window.location.href).href;
    return memberCode ? `${base}?code=${encodeURIComponent(memberCode)}` : base;
  } catch (_) {
    return `./member.html${memberCode ? '?code=' + encodeURIComponent(memberCode) : ''}`;
  }
}

function tierBadgeClass(tierName = '') {
  const t = String(tierName).toLowerCase();
  if (t.includes('plat')) return 'bg-indigo-100 text-indigo-800';
  if (t.includes('gold')) return 'bg-amber-100 text-amber-800';
  if (t.includes('silv')) return 'bg-slate-200 text-slate-700';
  return 'bg-orange-100 text-orange-800';
}

export async function renderCustomers(container) {
  let query = '';
  let latestCustomers = [];

  container.innerHTML = `
    <div id="cus-kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4"></div>

    <div class="card p-3.5 mb-4 flex flex-wrap gap-3 justify-between items-center">
      <input id="cus-search" class="input-field text-xs py-1.5 w-64" placeholder="Search name, phone, member code, address..." />
      <div class="flex flex-wrap gap-2">
        <a href="./member.html" target="_blank" class="btn-secondary text-xs text-indigo-700 border-indigo-200 bg-indigo-50/70">
          <i class="fa-solid fa-mobile-screen-button"></i> Customer Member App
        </a>
        <button id="cus-exp-btn" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="cus-imp-file" accept=".xlsx,.csv" class="hidden" /></label>
        <button id="cus-add-btn" class="btn-primary text-xs"><i class="fa-solid fa-user-plus"></i> Add Customer</button>
      </div>
    </div>

    <div class="card overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-500">
            <tr>
              <th class="p-2.5">Customer &amp; Address</th>
              <th class="p-2.5">Contact</th>
              <th class="p-2.5">Member &amp; Points</th>
              <th class="p-2.5">Price Tier</th>
              <th class="p-2.5 text-right">Credit Limit</th>
              <th class="p-2.5 text-right">Current Due (A/R)</th>
              <th class="p-2.5 text-center">Actions</th>
            </tr>
          </thead>
          <tbody id="cus-tbody" class="divide-y"></tbody>
        </table>
      </div>
    </div>
  `;

  const openEditor = async (existing = null) => {
    const [tiers, settingsList] = await Promise.all([
      DB.getAll('customerTiers').catch(() => []),
      DB.getAll('settings').catch(() => [])
    ]);
    const cfg = LoyaltyEngine.getConfig(settingsList[0] || {});
    const fallbackTiers = tiers.length ? tiers : await DB.getAll('priceTiers').catch(() => []);
    const tierOpts = `<option value="">Standard / Default</option>` +
      fallbackTiers.map(t => `<option value="${t.name}" ${existing?.priceTier === t.name ? 'selected' : ''}>${t.name}</option>`).join('');

    const initMember = existing
      ? LoyaltyEngine.ensureMemberFields(existing, cfg)
      : { isMember: true, memberCode: LoyaltyEngine.generateMemberCode(), memberPin: '', pointsBalance: 0 };

    Utils.openModal(existing ? 'Edit Customer & Member' : 'Add New Customer / Member', `
      <form id="cus-form" class="space-y-3 text-xs">
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
          <div><label class="font-bold block mb-1">Customer Name *</label><input name="name" value="${existing?.name || ''}" class="input-field" required /></div>
          <div><label class="font-bold block mb-1">Phone</label><input id="cus-f-phone" name="phone" value="${existing?.phone || ''}" class="input-field" /></div>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
          <div><label class="font-bold block mb-1">Email</label><input name="email" type="email" value="${existing?.email || ''}" class="input-field" /></div>
          <div><label class="font-bold block mb-1">Price Tier</label><select name="priceTier" class="input-field">${tierOpts}</select></div>
        </div>
        <div>
          <label class="font-bold block mb-1">Credit Limit (0 = Unlimited)</label>
          <input name="creditLimit" type="number" min="0" step="any" value="${existing?.creditLimit ?? 0}" class="input-field" />
        </div>

        <div class="p-3 bg-indigo-50/70 rounded-xl border border-indigo-200 space-y-2.5">
          <div class="flex justify-between items-center">
            <span class="font-bold text-indigo-900"><i class="fa-solid fa-crown mr-1 text-amber-500"></i>Membership &amp; Loyalty App Access</span>
            <label class="flex items-center gap-1.5 font-semibold text-indigo-800">
              <input type="checkbox" name="isMember" ${initMember.isMember !== false ? 'checked' : ''} /> Active Member
            </label>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            <div>
              <label class="font-semibold block mb-1 text-[11px]">Member Code</label>
              <input name="memberCode" value="${initMember.memberCode}" class="input-field font-mono" />
            </div>
            <div>
              <label class="font-semibold block mb-1 text-[11px]">App Login PIN (4-8 digits)</label>
              <input name="memberPin" value="${existing?.memberPin || ''}" class="input-field font-mono" placeholder="Auto: last 4 digits of phone" />
            </div>
          </div>
        </div>

        <div>
          <label class="font-bold block mb-1">Full Address (Paragraph)</label>
          <textarea name="address" rows="3" class="input-field" placeholder="No., Street, Township, City...">${existing?.address || ''}</textarea>
        </div>
        <div>
          <label class="font-bold block mb-1">Note / Remarks</label>
          <textarea name="note" rows="2" class="input-field" placeholder="Optional delivery or payment notes...">${existing?.note || ''}</textarea>
        </div>
        <div class="flex justify-end gap-2 pt-2">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
          <button type="submit" class="btn-primary">Save Customer</button>
        </div>
      </form>
    `, 'md');

    document.getElementById('cus-form').onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const phone = String(fd.get('phone') || '').trim();
      const rawPin = String(fd.get('memberPin') || '').trim();
      const basePayload = {
        ...(existing || {}),
        name: String(fd.get('name') || '').trim(),
        phone,
        email: String(fd.get('email') || '').trim(),
        priceTier: String(fd.get('priceTier') || '').trim(),
        creditLimit: Math.max(0, Number(fd.get('creditLimit') || 0)),
        isMember: fd.get('isMember') === 'on',
        memberCode: String(fd.get('memberCode') || '').trim() || LoyaltyEngine.generateMemberCode(),
        memberPin: rawPin || LoyaltyEngine.defaultPinFromPhone(phone),
        address: String(fd.get('address') || '').trim(),
        note: String(fd.get('note') || '').trim()
      };
      const payload = LoyaltyEngine.ensureMemberFields(basePayload, cfg);
      await DB.save('customers', payload);
      Utils.closeModal();
      Utils.toast('Customer & member profile saved!');
      refresh();
    };
  };

  const openPointsModal = async (cust) => {
    const [settingsList, ledger] = await Promise.all([
      DB.getAll('settings'),
      DB.getAll('pointsLedger').catch(() => [])
    ]);
    const settings = settingsList[0] || {};
    const cfg = LoyaltyEngine.getConfig(settings);
    const m = LoyaltyEngine.ensureMemberFields(cust, cfg);
    const tier = LoyaltyEngine.resolveTier(m.lifetimePoints, cfg);
    const appLink = getMemberPortalUrl(m.memberCode);
    const myLogs = ledger.filter(x => x.customerId === m.id).slice(-12).reverse();

    Utils.openModal(`Member Card & Points — ${m.name}`, `
      <div class="space-y-4 text-xs">
        <div class="p-4 rounded-2xl bg-gradient-to-r from-slate-900 via-blue-900 to-indigo-800 text-white flex flex-wrap justify-between items-center gap-3">
          <div>
            <div class="text-[10px] uppercase opacity-75">Member Code • PIN: <span class="font-mono font-bold">${m.memberPin}</span></div>
            <div class="text-base font-extrabold">${m.name}</div>
            <div class="font-mono text-xs opacity-90">${m.memberCode} • ${m.phone || '-'}</div>
          </div>
          <div class="text-right">
            <span class="px-2.5 py-0.5 rounded-full bg-white/20 text-[11px] font-bold">${tier.name} (${tier.multiplier}x)</span>
            <div class="text-2xl font-extrabold mt-1">${m.pointsBalance.toLocaleString()} <span class="text-xs font-normal">pts</span></div>
            <div class="text-[11px] text-amber-200">Value: ${Utils.formatMoney(m.pointsBalance * cfg.pointValue)}</div>
          </div>
        </div>

        <div class="p-3 bg-slate-50 rounded-xl border flex flex-wrap items-center justify-between gap-2">
          <div class="min-w-0 flex-1">
            <div class="font-bold text-slate-700">Customer Mobile App Link</div>
            <div class="font-mono text-[11px] text-blue-700 truncate">${appLink}</div>
          </div>
          <div class="flex gap-1.5 shrink-0">
            <button type="button" id="cus-copy-link" class="btn-secondary text-xs"><i class="fa-solid fa-copy"></i> Copy Link</button>
            <a href="${appLink}" target="_blank" class="btn-primary text-xs"><i class="fa-solid fa-arrow-up-right-from-square"></i> Open</a>
          </div>
        </div>

        <div class="text-center p-2 bg-white border rounded-xl">
          <svg id="cus-mbr-bc" class="mx-auto"></svg>
        </div>

        <form id="cus-pts-adj-form" class="p-3 bg-amber-50/70 rounded-xl border border-amber-200 space-y-2.5">
          <div class="font-bold text-amber-900"><i class="fa-solid fa-sliders mr-1"></i>Manual Points Adjust / Bonus</div>
          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <select id="cpa-dir" class="input-field text-xs">
              <option value="ADD">Add Bonus Points (+)</option>
              <option value="SUB">Deduct Points (-)</option>
            </select>
            <input id="cpa-pts" type="number" min="1" class="input-field text-xs" placeholder="Points qty" required />
            <input id="cpa-reason" class="input-field text-xs" placeholder="Reason (e.g. Birthday Bonus)" required />
          </div>
          <div class="flex justify-end">
            <button type="submit" class="btn-primary text-xs">Apply Points</button>
          </div>
        </form>

        <div class="card overflow-hidden">
          <div class="px-3 py-2 bg-slate-50 border-b font-bold text-slate-700">Recent Points History (${myLogs.length})</div>
          <div class="max-h-48 overflow-y-auto divide-y">
            ${!myLogs.length
              ? '<div class="p-4 text-center text-slate-400">No points activity yet.</div>'
              : myLogs.map(l => `
                  <div class="p-2.5 flex justify-between items-center">
                    <div>
                      <div class="font-semibold text-slate-800">${l.note || l.type}</div>
                      <div class="text-[10px] text-slate-400">${l.date} • ${l.refNo || '-'}</div>
                    </div>
                    <div class="text-right">
                      <span class="font-bold ${Number(l.points) >= 0 ? 'text-emerald-600' : 'text-rose-600'}">${Number(l.points) >= 0 ? '+' : ''}${l.points} pts</span>
                      <div class="text-[10px] text-slate-400">Bal: ${l.balanceAfter}</div>
                    </div>
                  </div>`).join('')}
          </div>
        </div>
      </div>
    `, 'lg');

    if (window.JsBarcode) {
      try { JsBarcode('#cus-mbr-bc', m.memberCode, { format: 'CODE128', width: 1.6, height: 36, fontSize: 11 }); } catch (_) {}
    }

    document.getElementById('cus-copy-link').onclick = async () => {
      try {
        await navigator.clipboard.writeText(appLink);
        Utils.toast('Member App link copied! Send it to the customer.');
      } catch (_) {
        prompt('Copy Member App link:', appLink);
      }
    };

    document.getElementById('cus-pts-adj-form').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const dir = document.getElementById('cpa-dir').value;
        const pts = Math.abs(Number(document.getElementById('cpa-pts').value || 0));
        const reason = document.getElementById('cpa-reason').value.trim();
        const delta = dir === 'SUB' ? -pts : pts;
        const res = await LoyaltyEngine.manualAdjustPoints({ customerId: m.id, delta, reason, settings });
        Utils.toast(`Points updated! New balance: ${res.customer.pointsBalance} pts`);
        refresh();
        openPointsModal(res.customer);
      } catch (err) {
        Utils.toast(err.message, 'error');
      }
    };
  };

  const refresh = async () => {
    const [customers, sales, settingsList] = await Promise.all([
      DB.getAll('customers'),
      DB.getAll('sales'),
      DB.getAll('settings')
    ]);
    const cfg = LoyaltyEngine.getConfig(settingsList[0] || {});
    latestCustomers = customers;

    const dueByCus = {};
    sales.forEach(s => {
      const due = Math.max(0, Number(s.dueAmount || 0));
      if (!due) return;
      if (s.customerId) dueByCus[s.customerId] = (dueByCus[s.customerId] || 0) + due;
      if (s.customerName) dueByCus['name:' + s.customerName.toLowerCase()] = (dueByCus['name:' + s.customerName.toLowerCase()] || 0) + due;
    });

    const getDue = (c) => Number(dueByCus[c.id] || dueByCus['name:' + String(c.name || '').toLowerCase()] || 0);

    const totalDue = customers.reduce((s, c) => s + getDue(c), 0);
    const activeMembers = customers.filter(c => c.isMember !== false).length;
    const totalPoints = customers.reduce((s, c) => s + Number(c.pointsBalance || 0), 0);

    document.getElementById('cus-kpis').innerHTML = `
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Total Customers / Members</p><p class="text-lg font-extrabold text-slate-800 mt-0.5">${customers.length} <span class="text-xs text-indigo-600">(${activeMembers} Members)</span></p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Active Loyalty Points</p><p class="text-lg font-extrabold text-indigo-600 mt-0.5">${totalPoints.toLocaleString()} pts</p><p class="text-[10px] text-slate-400 mt-0.5">Liability: ${Utils.formatMoney(totalPoints * cfg.pointValue)}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Total A/R Receivable</p><p class="text-lg font-extrabold text-amber-600 mt-0.5">${Utils.formatMoney(totalDue)}</p></div>
      <div class="kpi-card"><p class="text-[11px] text-slate-500 font-semibold">Total Sales Invoices</p><p class="text-lg font-extrabold text-blue-600 mt-0.5">${sales.length}</p></div>
    `;

    const q = query.trim().toLowerCase();
    const list = customers.filter(c => !q || [c.name, c.phone, c.email, c.address, c.memberCode, c.memberTier].join(' ').toLowerCase().includes(q));

    document.getElementById('cus-tbody').innerHTML = !list.length
      ? '<tr><td colspan="7" class="p-8 text-center text-slate-400">No customers found.</td></tr>'
      : list.map(c => {
          const m = LoyaltyEngine.ensureMemberFields(c, cfg);
          const due = getDue(c);
          const limit = Number(c.creditLimit || 0);
          const overLimit = limit > 0 && due > limit;
          return `
            <tr class="hover:bg-slate-50">
              <td class="p-2.5 max-w-xs"><div class="font-bold text-slate-800">${c.name}</div><div class="text-[11px] text-slate-500 whitespace-pre-line mt-0.5">${c.address || ''}</div></td>
              <td class="p-2.5"><div class="text-slate-700">${c.phone || '-'}</div><div class="text-[10px] text-slate-400">${c.email || ''}</div></td>
              <td class="p-2.5">
                ${c.isMember !== false
                  ? `<div class="flex items-center gap-1.5"><span class="badge ${tierBadgeClass(m.memberTier)}">${m.memberTier}</span><span class="font-extrabold text-indigo-700">${m.pointsBalance.toLocaleString()} pts</span></div><div class="font-mono text-[10px] text-slate-400 mt-0.5">${m.memberCode}</div>`
                  : `<span class="badge bg-slate-100 text-slate-400">Non-Member</span>`}
              </td>
              <td class="p-2.5"><span class="badge bg-slate-100 text-slate-700">${c.priceTier || 'Standard'}</span></td>
              <td class="p-2.5 text-right font-semibold text-slate-700">${limit > 0 ? Utils.formatMoney(limit) : 'Unlimited'}</td>
              <td class="p-2.5 text-right font-bold ${overLimit ? 'text-rose-600' : due > 0 ? 'text-amber-600' : 'text-emerald-600'}">${Utils.formatMoney(due)}</td>
              <td class="p-2.5 text-center space-x-2 whitespace-nowrap">
                <button type="button" data-cus-pts="${c.id}" class="text-indigo-600 hover:underline font-semibold" title="Member Card & Points"><i class="fa-solid fa-crown mr-0.5"></i>Card</button>
                <button type="button" data-cus-edit="${c.id}" class="text-blue-600 hover:underline font-semibold">Edit</button>
                <button type="button" data-cus-del="${c.id}" class="text-rose-600 hover:underline font-semibold">Delete</button>
              </td>
            </tr>`;
        }).join('');

    document.querySelectorAll('[data-cus-pts]').forEach(btn => {
      btn.onclick = () => {
        const hit = customers.find(x => x.id === btn.dataset.cusPts);
        if (hit) openPointsModal(hit);
      };
    });

    document.querySelectorAll('[data-cus-edit]').forEach(btn => {
      btn.onclick = () => {
        const hit = customers.find(x => x.id === btn.dataset.cusEdit);
        if (hit) openEditor(hit);
      };
    });

    document.querySelectorAll('[data-cus-del]').forEach(btn => {
      btn.onclick = async () => {
        if (!confirm('Delete this customer?')) return;
        await DB.remove('customers', btn.dataset.cusDel);
        Utils.toast('Customer deleted');
        refresh();
      };
    });

    Utils.enableTableSort?.(container);
  };

  document.getElementById('cus-search').oninput = (e) => { query = e.target.value; refresh(); };
  document.getElementById('cus-add-btn').onclick = () => openEditor(null);
  document.getElementById('cus-exp-btn').onclick = () => ExcelTool.exportJSON(latestCustomers, `Customers_Members_${Utils.today()}.xlsx`, 'Customers');
  document.getElementById('cus-imp-file').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    const settingsList = await DB.getAll('settings').catch(() => []);
    const cfg = LoyaltyEngine.getConfig(settingsList[0] || {});
    for (const r of rows) {
      const name = String(r.Name || r.name || '').trim();
      if (!name) continue;
      const phone = String(r.Phone || r.phone || '').trim();
      const payload = LoyaltyEngine.ensureMemberFields({
        name,
        phone,
        email: String(r.Email || r.email || '').trim(),
        priceTier: String(r.PriceTier || r.priceTier || '').trim(),
        creditLimit: Math.max(0, Number(r.CreditLimit || r.creditLimit || 0)),
        isMember: r.IsMember !== false && r.IsMember !== 'No',
        memberCode: String(r.MemberCode || r.memberCode || '').trim() || LoyaltyEngine.generateMemberCode(),
        memberPin: String(r.MemberPin || r.memberPin || '').trim() || LoyaltyEngine.defaultPinFromPhone(phone),
        pointsBalance: Math.max(0, Number(r.PointsBalance || r.pointsBalance || 0)),
        lifetimePoints: Math.max(0, Number(r.LifetimePoints || r.lifetimePoints || r.PointsBalance || 0)),
        address: String(r.Address || r.address || '').trim(),
        note: String(r.Note || r.note || '').trim()
      }, cfg);
      await DB.save('customers', payload);
    }
    Utils.toast('Customers & members imported!');
    refresh();
  });

  await refresh();
}
// === END OF customers.js ===