import { DB, DEFAULT_DOC_NO_CONFIG } from '../core/db.js';
import { Auth } from '../core/auth.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { BackupTool } from '../core/backup.js';
import { BarcodeTool } from '../core/barcode.js';
import { Audit } from '../core/audit.js';
import { TelegramAlert } from '../core/telegram.js';
import { LoyaltyEngine } from '../core/loyalty-engine.js';

const ALL_PERMS = [
  'dashboard', 'reports', 'sales', 'quotations', 'deliveries', 'customers',
  'purchases', 'suppliers', 'wms', 'inventory', 'bom', 'consignment', 'accounts', 'settings'
];

const DEMO_COLLECTIONS = [
  'products', 'sales', 'salesReturns', 'quotations', 'picklists', 'deliveries',
  'purchases', 'purchaseReturns', 'customers', 'suppliers',
  'expenses', 'payments', 'cashbookEntries', 'cashClosings',
  'serials', 'bom', 'consignments', 'transfers', 'adjustments', 'returns',
  'productions', 'pointsLedger', 'warehouseBins', 'wmsLogs', 'auditLogs'
];

const BRAND_CACHE_KEY = 'smartbiz_brand_cache';

export async function renderSettings(container, initialTab = 'company') {
  const [settingsList, employees, categories, expCats, payMethods, taxTiers, payTerms, custTiers, promos, warehouses, logs] = await Promise.all([
    DB.getAll('settings'), DB.getAll('employees'), DB.getAll('productCategories'),
    DB.getAll('expenseCategories'), DB.getAll('paymentMethods'), DB.getAll('taxTiers'),
    DB.getAll('paymentTerms'), DB.getAll('customerTiers'), DB.getAll('promotions'),
    DB.getAll('warehouses'), DB.getAll('auditLogs')
  ]);
  const s = settingsList[0] || { id: 'main', currencies: [], printConfig: {}, barcodeConfig: {}, docNoConfig: {} };
  if (!Array.isArray(s.currencies) || !s.currencies.length) {
    s.currencies = [
      { code: 'MMK', symbol: 'Ks', rate: 1 },
      { code: 'USD', symbol: '$', rate: 4500 },
      { code: 'THB', symbol: '฿', rate: 130 }
    ];
  }
  const pc = s.printConfig || {};

  const TABS = [
    { id: 'company', label: i18n.t('set_company') || 'Company', icon: 'fa-building' },
    { id: 'doc_numbers', label: i18n.t('set_doc_numbers') || 'Document No.', icon: 'fa-hashtag' },
    { id: 'users', label: i18n.t('set_users') || 'Users', icon: 'fa-user-shield' },
    { id: 'telegram', label: i18n.t('set_telegram') || 'Telegram', icon: 'fa-paper-plane' },
    { id: 'categories', label: i18n.t('set_categories') || 'Categories', icon: 'fa-sitemap' },
    { id: 'exp_cats', label: i18n.t('set_exp_cats') || 'Exp. Categories', icon: 'fa-folder-tree' },
    { id: 'payments', label: i18n.t('set_payments') || 'Payments', icon: 'fa-credit-card' },
    { id: 'tax', label: i18n.t('set_tax') || 'Tax', icon: 'fa-percent' },
    { id: 'terms', label: i18n.t('set_terms') || 'Terms', icon: 'fa-calendar-check' },
    { id: 'tiers', label: i18n.t('set_tiers') || 'Tiers', icon: 'fa-medal' },
    { id: 'loyalty', label: i18n.t('set_loyalty') || 'Loyalty', icon: 'fa-crown' },
    { id: 'promotions', label: i18n.t('set_promotions') || 'Promotions', icon: 'fa-tags' },
    { id: 'warehouses', label: i18n.t('set_warehouses') || 'Warehouses', icon: 'fa-map-location-dot' },
    { id: 'print', label: i18n.t('set_print') || 'Print & Barcode', icon: 'fa-print' },
    { id: 'activity', label: i18n.t('set_activity') || 'Activity Log', icon: 'fa-clock-rotate-left' },
    { id: 'backup', label: i18n.t('set_backup') || 'Backup', icon: 'fa-database' }
  ];

  container.innerHTML = `
    <div class="card p-2 mb-4 flex gap-1.5 overflow-x-auto">
      ${TABS.map(t => `
        <button data-stab="${t.id}" class="tab-btn ${initialTab === t.id ? 'active' : ''}">
          <i class="fa-solid ${t.icon} mr-1"></i>${t.label}
        </button>`).join('')}
    </div>
    <div id="settings-panel"></div>
  `;

  container.querySelectorAll('[data-stab]').forEach(btn => {
    btn.onclick = () => renderSettings(container, btn.dataset.stab);
  });

  const panel = document.getElementById('settings-panel');

  // 1. COMPANY & LOGO SETUP
  if (initialTab === 'company') {
    panel.innerHTML = `
      <form id="f-company" class="card p-5 max-w-3xl space-y-4">
        <h3 class="font-bold text-base border-b pb-2">Company Profile &amp; Branding Logo</h3>
        <div class="flex flex-wrap items-center gap-4 p-4 bg-slate-50 rounded-xl border">
          <div id="logo-preview-box" class="w-24 h-20 rounded-lg bg-white border flex items-center justify-center overflow-hidden p-1">
            ${s.logoUrl ? `<img src="${s.logoUrl}" class="max-h-full max-w-full object-contain">` : `<i class="fa-solid fa-image text-slate-300 text-2xl"></i>`}
          </div>
          <div class="flex-1 min-w-[200px] space-y-2">
            <label class="text-xs font-semibold block">Company Logo (Transparent PNG recommended for Waybill &amp; App)</label>
            <div class="flex flex-wrap gap-2">
              <label class="btn-secondary text-xs cursor-pointer">
                <i class="fa-solid fa-upload"></i> Upload Logo
                <input type="file" id="co-logo-file" accept="image/*" class="hidden" />
              </label>
              <button type="button" id="co-logo-clear" class="btn-secondary text-xs text-rose-600">Remove</button>
            </div>
            <input id="co-logo-url" class="input-field text-xs" value="${s.logoUrl || ''}" placeholder="Or paste image URL (https://...)" />
          </div>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Company Name *</label><input id="co-name" class="input-field" value="${s.companyName || ''}" required></div>
          <div><label class="text-xs font-semibold">Tax / Registration ID</label><input id="co-taxid" class="input-field" value="${s.taxId || ''}"></div>
          <div><label class="text-xs font-semibold">Phone</label><input id="co-phone" class="input-field" value="${s.phone || ''}"></div>
          <div><label class="text-xs font-semibold">Email</label><input id="co-email" class="input-field" value="${s.email || ''}"></div>
        </div>
        <div><label class="text-xs font-semibold">Company Address (Paragraph)</label><textarea id="co-addr" rows="3" class="input-field">${s.address || ''}</textarea></div>
        <div><label class="text-xs font-semibold">Bank &amp; Payment Accounts (Paragraph)</label><textarea id="co-bank" rows="3" class="input-field">${s.bankInfo || ''}</textarea></div>
        <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Company &amp; Logo</button>
      </form>
    `;
    document.getElementById('co-logo-file').onchange = async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const data = Utils.compressImage ? await Utils.compressImage(file, 360, 0.85) : await new Promise(res => {
        const r = new FileReader(); r.onload = () => res(r.result); r.readAsDataURL(file);
      });
      document.getElementById('co-logo-url').value = data;
      document.getElementById('logo-preview-box').innerHTML = `<img src="${data}" class="max-h-full max-w-full object-contain">`;
    };
    document.getElementById('co-logo-clear').onclick = () => {
      document.getElementById('co-logo-url').value = '';
      document.getElementById('logo-preview-box').innerHTML = `<i class="fa-solid fa-image text-slate-300 text-2xl"></i>`;
    };
    document.getElementById('f-company').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const updated = {
          ...s,
          companyName: document.getElementById('co-name').value.trim(),
          taxId: document.getElementById('co-taxid').value.trim(),
          phone: document.getElementById('co-phone').value.trim(),
          email: document.getElementById('co-email').value.trim(),
          address: document.getElementById('co-addr').value.trim(),
          bankInfo: document.getElementById('co-bank').value.trim(),
          logoUrl: document.getElementById('co-logo-url').value.trim()
        };
        await DB.save('settings', updated);
        try {
          localStorage.setItem(BRAND_CACHE_KEY, JSON.stringify({ companyName: updated.companyName, logoUrl: updated.logoUrl }));
        } catch (_) {}
        Utils.applyBrandIdentity?.(updated);
        window.ERP?.refreshHeader?.();
        await Audit.log('COMPANY_UPDATED', 'settings', 'Updated company profile & logo');
        Utils.toast('Company profile & logo saved!');
      } catch (err) { Utils.toast('Save failed: ' + err.message, 'error'); }
    };
  }

  // 1B. SEQUENTIAL DOCUMENT NUMBERING SETUP (PREFIX + RUNNING NO.)
  else if (initialTab === 'doc_numbers') {
    const docCfg = DB.getMergedDocNoConfig ? DB.getMergedDocNoConfig(s.docNoConfig || {}) : { ...DEFAULT_DOC_NO_CONFIG, ...(s.docNoConfig || {}) };
    const docKeys = Object.keys(DEFAULT_DOC_NO_CONFIG);

    panel.innerHTML = `
      <form id="f-docno" class="card p-5 max-w-4xl space-y-4 text-xs">
        <div class="flex flex-wrap justify-between items-start gap-3 border-b pb-3">
          <div>
            <h3 class="font-bold text-base"><i class="fa-solid fa-hashtag text-blue-600 mr-1.5"></i>Sequential Document Numbering Setup</h3>
            <p class="text-slate-500 mt-0.5">Configure <strong>Prefix + Sequential No.</strong> (no dates) so missing vouchers can be spotted immediately.</p>
          </div>
          <button type="button" id="btn-docno-sync" class="btn-secondary text-xs text-indigo-700 border-indigo-200 bg-indigo-50/70">
            <i class="fa-solid fa-arrows-rotate mr-1"></i>Sync Next No. from Existing Records
          </button>
        </div>

        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr>
                <th class="p-3">Document Type</th>
                <th class="p-3 w-36">Prefix</th>
                <th class="p-3 w-32 text-center">Next Number</th>
                <th class="p-3 w-28 text-center">Digits</th>
                <th class="p-3 text-right">Next Preview</th>
              </tr>
            </thead>
            <tbody class="divide-y">
              ${docKeys.map(k => {
                const row = docCfg[k] || DEFAULT_DOC_NO_CONFIG[k];
                const preview = `${row.prefix}${String(row.nextNo).padStart(row.digits, '0')}`;
                return `
                  <tr class="hover:bg-slate-50">
                    <td class="p-2.5">
                      <div class="font-bold text-slate-800">${row.label}</div>
                      <div class="font-mono text-[10px] text-slate-400">Key: ${k}</div>
                    </td>
                    <td class="p-2.5">
                      <input type="text" data-dn-prefix="${k}" class="input-field font-mono text-xs py-1 uppercase" value="${row.prefix}" placeholder="${k}-" />
                    </td>
                    <td class="p-2.5">
                      <input type="number" min="1" step="1" data-dn-next="${k}" class="input-field font-mono text-xs py-1 text-center font-bold" value="${row.nextNo}" />
                    </td>
                    <td class="p-2.5">
                      <select data-dn-digits="${k}" class="input-field text-xs py-1 text-center">
                        ${[1, 3, 4, 5, 6].map(d => `<option value="${d}" ${Number(row.digits) === d ? 'selected' : ''}>${d} (${String(1).padStart(d, '0')})</option>`).join('')}
                      </select>
                    </td>
                    <td class="p-2.5 text-right">
                      <span id="dn-prev-${k}" class="badge bg-blue-50 text-blue-700 border border-blue-200 font-mono font-extrabold text-xs">${preview}</span>
                    </td>
                  </tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Document No. Setup</button>
        </div>
      </form>
    `;

    const updatePreview = (k) => {
      const p = document.querySelector(`[data-dn-prefix="${k}"]`)?.value ?? '';
      const n = Math.max(1, Number(document.querySelector(`[data-dn-next="${k}"]`)?.value || 1));
      const d = Math.max(1, Number(document.querySelector(`[data-dn-digits="${k}"]`)?.value || 4));
      const el = document.getElementById(`dn-prev-${k}`);
      if (el) el.textContent = `${p}${String(n).padStart(d, '0')}`;
    };

    docKeys.forEach(k => {
      document.querySelector(`[data-dn-prefix="${k}"]`)?.addEventListener('input', () => updatePreview(k));
      document.querySelector(`[data-dn-next="${k}"]`)?.addEventListener('input', () => updatePreview(k));
      document.querySelector(`[data-dn-digits="${k}"]`)?.addEventListener('change', () => updatePreview(k));
    });

    document.getElementById('btn-docno-sync').onclick = async () => {
      const [allSales, allQuotes, allPOs, allPicks, allDels, allRets, allTrfs, allAdjs, allProds] = await Promise.all([
        DB.getAll('sales').catch(() => []),
        DB.getAll('quotations').catch(() => []),
        DB.getAll('purchases').catch(() => []),
        DB.getAll('picklists').catch(() => []),
        DB.getAll('deliveries').catch(() => []),
        DB.getAll('returns').catch(() => []),
        DB.getAll('transfers').catch(() => []),
        DB.getAll('adjustments').catch(() => []),
        DB.getAll('productions').catch(() => [])
      ]);

      const docStrings = [
        ...allSales.map(x => x.invoiceNo),
        ...allQuotes.map(x => x.quoteNo),
        ...allPOs.map(x => x.poNo),
        ...allPOs.flatMap(x => (x.receipts || []).map(r => r.grnNo)),
        ...allPicks.map(x => x.pickNo),
        ...allDels.map(x => x.deliveryNo),
        ...allRets.map(x => x.returnNo),
        ...allTrfs.map(x => x.transferNo),
        ...allAdjs.map(x => x.adjNo),
        ...allProds.map(x => x.batchNo)
      ].filter(Boolean);

      docKeys.forEach(k => {
        const p = document.querySelector(`[data-dn-prefix="${k}"]`)?.value ?? '';
        if (!p) return;
        let maxNum = 0;
        for (const str of docStrings) {
          if (String(str).startsWith(p)) {
            const tail = String(str).slice(p.length);
            if (/^\d+$/.test(tail)) {
              maxNum = Math.max(maxNum, Number(tail));
            }
          }
        }
        if (maxNum > 0) {
          const inp = document.querySelector(`[data-dn-next="${k}"]`);
          if (inp) inp.value = maxNum + 1;
          updatePreview(k);
        }
      });
      Utils.toast('Updated!');
    };

    document.getElementById('f-docno').onsubmit = async (e) => {
      e.preventDefault();
      const nextCfg = {};
      docKeys.forEach(k => {
        nextCfg[k] = {
          label: DEFAULT_DOC_NO_CONFIG[k].label,
          prefix: document.querySelector(`[data-dn-prefix="${k}"]`)?.value ?? `${k}-`,
          nextNo: Math.max(1, Number(document.querySelector(`[data-dn-next="${k}"]`)?.value || 1)),
          digits: Math.min(8, Math.max(1, Number(document.querySelector(`[data-dn-digits="${k}"]`)?.value || 4)))
        };
      });
      await DB.persistDocNoConfig(nextCfg);
      await Audit.log('DOCNO_CONFIG_UPDATED', 'settings', 'Updated sequential document numbering setup');
      Utils.toast('Document No. setup saved!');
    };
  }

  // 2. USERS, AUTO-LOGIN, BRANCH ACCESS & GRANULAR FINANCIAL RIGHTS
  else if (initialTab === 'users') {
    panel.innerHTML = `
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div class="flex flex-wrap gap-2">
          <button id="btn-add-usr" class="btn-primary text-xs"><i class="fa-solid fa-user-plus"></i> Add User + Auto Login</button>
          <button id="btn-exp-usr" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
          <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="imp-usr" accept=".xlsx,.csv" class="hidden"></label>
        </div>
        <span class="text-xs text-slate-500"><i class="fa-solid fa-circle-info text-blue-600 mr-1"></i>Firebase Auth passwords/accounts require Firebase Console or Reset Email</span>
      </div>
      <div class="card overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">User / Login Email</th><th class="p-3">Tier / Dept</th><th class="p-3">Branches</th><th class="p-3">Comm %</th>
              <th class="p-3">Financial Visibility Rights</th><th class="p-3">Module Access</th><th class="p-3">Status</th><th class="p-3 text-right">Actions</th>
            </tr>
          </thead>
          <tbody class="divide-y">
            ${employees.map(u => {
              const isAll = (u.permissions || []).includes('all');
              const isAllWh = !Array.isArray(u.allowedWarehouses) || !u.allowedWarehouses.length || u.allowedWarehouses.includes('all');
              const whText = isAllWh ? 'All Branches' : u.allowedWarehouses.map(id => warehouses.find(w => w.id === id)?.name || id).join(', ');
              return `
                <tr class="hover:bg-slate-50">
                  <td class="p-3"><strong>${u.name}</strong><div class="text-slate-400">${u.email || '-'} • ${u.phone || ''}</div></td>
                  <td class="p-3"><span class="badge bg-indigo-100 text-indigo-700">${u.tier}</span><div class="text-[10px] text-slate-400 mt-0.5">${u.department || ''}</div></td>
                  <td class="p-3 text-slate-600">${whText}</td>
                  <td class="p-3 font-semibold">${u.commissionPct || 0}%</td>
                  <td class="p-3 space-x-1 whitespace-nowrap">
                    <span class="badge ${isAll || u.viewCostPrice ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-50 text-rose-500'}">Cost: ${isAll || u.viewCostPrice ? 'Yes' : 'Hide'}</span>
                    <span class="badge ${isAll || u.viewPnL ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-50 text-rose-500'}">P&amp;L: ${isAll || u.viewPnL ? 'Yes' : 'Hide'}</span>
                    <span class="badge ${isAll || u.viewGPMargin ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-50 text-rose-500'}">GP/GM: ${isAll || u.viewGPMargin ? 'Yes' : 'Hide'}</span>
                  </td>
                  <td class="p-3 max-w-[190px] text-slate-500">${isAll ? 'Full Admin Access' : (u.permissions || []).join(', ')}</td>
                  <td class="p-3"><span class="badge ${u.active !== false ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-100 text-rose-700'}">${u.active !== false ? 'Active' : 'Disabled'}</span></td>
                  <td class="p-3 text-right whitespace-nowrap space-x-2">
                    <button data-ed-u="${u.id}" class="text-blue-600 font-semibold">Edit</button>
                    ${u.email ? `<button data-rst-u="${u.id}" class="text-amber-700 font-semibold">Reset PW</button>` : ''}
                    <button data-dl-u="${u.id}" class="text-rose-600">Disable / Del</button>
                  </td>
                </tr>`;
            }).join('')}
          </tbody>
        </table>
      </div>
    `;

    const openUserModal = (u = null) => {
      const isEdit = !!u;
      const user = u || {
        name: '', email: '', phone: '', tier: 'Sales Staff', department: 'Sales',
        commissionPct: 2, active: true, canEditDelete: false,
        viewCostPrice: false, viewPnL: false, viewGPMargin: false,
        allowedWarehouses: ['all'],
        permissions: ['dashboard', 'sales', 'quotations', 'deliveries', 'customers']
      };
      const isAll = (user.permissions || []).includes('all');
      const allowedWh = user.allowedWarehouses || ['all'];
      const isAllWh = !allowedWh.length || allowedWh.includes('all');

      Utils.openModal(isEdit ? `Edit User & Rights: ${user.name}` : 'Create User / Employee + Login Setup', `
        <form id="f-usr" class="space-y-3" novalidate>
          <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
            <div><label class="text-xs font-semibold">Full Name *</label><input id="u-name" class="input-field" value="${user.name}" required></div>
            <div><label class="text-xs font-semibold">Login Email *</label><input id="u-email" type="email" class="input-field" value="${user.email || ''}" ${isEdit ? 'readonly' : ''} required></div>
            <div><label class="text-xs font-semibold">Phone</label><input id="u-phone" class="input-field" value="${user.phone || ''}"></div>
            <div><label class="text-xs font-semibold">User Tier / Role *</label><input id="u-tier" class="input-field" value="${user.tier}" placeholder="e.g. Location Owner, Sales Staff" required></div>
            <div><label class="text-xs font-semibold">Department</label><input id="u-dept" class="input-field" value="${user.department || ''}"></div>
            <div><label class="text-xs font-semibold">Sales Commission %</label><input id="u-comm" type="number" step="0.5" class="input-field" value="${user.commissionPct || 0}"></div>
          </div>

          <div class="p-3 bg-blue-50 rounded-xl border border-blue-200 space-y-2">
            <label class="flex items-center gap-2 text-xs font-bold text-blue-900 cursor-pointer">
              <input id="u-mk-login" type="checkbox" ${!isEdit ? 'checked' : ''} />
              ${isEdit ? 'Provision Login Account (if not created in Firebase Auth yet)' : 'Create Login Credentials Automatically Now'}
            </label>
            <div id="u-pw-wrap" class="${isEdit ? 'hidden' : ''} grid grid-cols-1 md:grid-cols-2 gap-2">
              <div>
                <label class="text-[11px] font-semibold text-blue-800">Initial Login Password (min 6 chars)</label>
                <input id="u-pw" type="password" class="input-field text-xs" placeholder="e.g. Staff@123" />
              </div>
              <div class="flex items-end text-[11px] text-blue-700 pb-1">To change existing Auth password later, use "Reset PW" or Firebase Console.</div>
            </div>
          </div>

          <div class="p-3 bg-slate-50 rounded-xl border space-y-2 text-xs">
            <div class="flex justify-between items-center">
              <span class="font-bold text-slate-700">Allowed Warehouses / Branches (WMS Scope)</span>
              <label class="flex items-center gap-1.5 font-semibold text-blue-700"><input id="u-wh-all" type="checkbox" ${isAllWh ? 'checked' : ''}> All Branches</label>
            </div>
            <div id="u-wh-list" class="grid grid-cols-2 md:grid-cols-3 gap-1.5 ${isAllWh ? 'opacity-50' : ''}">
              ${warehouses.map(w => `<label class="flex items-center gap-1.5 bg-white border rounded px-2 py-1"><input type="checkbox" name="uwh" value="${w.id}" ${isAllWh || allowedWh.includes(String(w.id)) ? 'checked' : ''} ${isAllWh ? 'disabled' : ''}> <span class="truncate">${w.name}</span></label>`).join('')}
            </div>
          </div>

          <div class="p-3 bg-amber-50/70 rounded-xl border border-amber-200 space-y-2">
            <div class="text-xs font-bold text-amber-900"><i class="fa-solid fa-eye-slash mr-1"></i> Sensitive Financial &amp; Action Rights</div>
            <div class="grid grid-cols-2 md:grid-cols-3 gap-2 text-xs font-semibold">
              <label class="flex items-center gap-1.5"><input id="u-cost" type="checkbox" ${isAll || user.viewCostPrice ? 'checked' : ''}> View Cost Price &amp; FIFO</label>
              <label class="flex items-center gap-1.5"><input id="u-pnl" type="checkbox" ${isAll || user.viewPnL ? 'checked' : ''}> View P&amp;L Statement</label>
              <label class="flex items-center gap-1.5"><input id="u-gp" type="checkbox" ${isAll || user.viewGPMargin ? 'checked' : ''}> View GP &amp; GM %</label>
              <label class="flex items-center gap-1.5"><input id="u-ced" type="checkbox" ${user.canEditDelete !== false ? 'checked' : ''}> Allow Edit &amp; Delete</label>
              <label class="flex items-center gap-1.5"><input id="u-act" type="checkbox" ${user.active !== false ? 'checked' : ''}> Active Account</label>
              <label class="flex items-center gap-1.5 text-blue-700"><input id="u-all" type="checkbox" ${isAll ? 'checked' : ''}> Full Admin (All)</label>
            </div>
          </div>

          <div class="grid grid-cols-2 md:grid-cols-4 gap-2 p-3 bg-slate-50 rounded-xl border text-xs">
            ${ALL_PERMS.map(p => `<label class="flex items-center gap-1.5 ${p === 'wms' ? 'font-bold text-indigo-700' : ''}"><input type="checkbox" name="uperm" value="${p}" ${isAll || (user.permissions || []).includes(p) ? 'checked' : ''}> ${p === 'wms' ? 'wms (Location WMS)' : p}</label>`).join('')}
          </div>

          <button type="submit" id="btn-usr-submit" class="btn-primary w-full justify-center">Save User &amp; Permissions</button>
        </form>
      `);

      const mkLogin = document.getElementById('u-mk-login');
      const pwWrap = document.getElementById('u-pw-wrap');
      const pwInput = document.getElementById('u-pw');
      mkLogin.onchange = () => { pwWrap.classList.toggle('hidden', !mkLogin.checked); };

      const whAllChk = document.getElementById('u-wh-all');
      const whListEl = document.getElementById('u-wh-list');
      whAllChk.onchange = () => {
        const dis = whAllChk.checked;
        whListEl.classList.toggle('opacity-50', dis);
        whListEl.querySelectorAll('input[name="uwh"]').forEach(c => {
          c.checked = dis ? true : c.checked;
          c.disabled = dis;
        });
      };

      const allChk = document.getElementById('u-all');
      const rightIds = ['u-cost', 'u-pnl', 'u-gp', 'u-ced', 'u-act'];
      const permChks = [...document.querySelectorAll('input[name="uperm"]')];

      const setAllBoxes = (checked) => {
        rightIds.forEach(id => { document.getElementById(id).checked = checked; });
        permChks.forEach(c => { c.checked = checked; });
      };
      allChk.onchange = () => setAllBoxes(allChk.checked);
      [...rightIds.map(id => document.getElementById(id)), ...permChks].forEach(el => {
        el.onchange = () => {
          if (!el.checked) allChk.checked = false;
          else if (rightIds.every(id => document.getElementById(id).checked) && permChks.every(c => c.checked)) allChk.checked = true;
        };
      });
      if (allChk.checked) setAllBoxes(true);

      document.getElementById('f-usr').onsubmit = async (e) => {
        e.preventDefault();
        const name = document.getElementById('u-name').value.trim();
        const email = document.getElementById('u-email').value.trim();
        if (!name || !email) return Utils.toast('Enter Name and Email', 'error');
        const password = pwInput.value;
        const submitBtn = document.getElementById('btn-usr-submit');

        if (mkLogin.checked) {
          if (!password || password.length < 6) return Utils.toast('Password must be at least 6 characters', 'error');
          submitBtn.disabled = true;
          submitBtn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Provisioning Login...`;
          try {
            const createFn = Auth.createEmployeeLogin || Auth.provisionUser;
            if (createFn) await createFn.call(Auth, email, password);
            Utils.toast(`Login created for ${email}!`, 'info');
          } catch (err) {
            submitBtn.disabled = false;
            submitBtn.innerHTML = 'Save User & Permissions';
            if (!String(err.message).includes('email-already-in-use')) {
              return Utils.toast(`Login setup failed: ${err.message}`, 'error');
            }
            Utils.toast('Email already exists in Auth — updating profile & rights.', 'warning');
          }
        }

        const isAdmin = document.getElementById('u-all').checked;
        const perms = isAdmin ? ['all'] : [...document.querySelectorAll('input[name="uperm"]:checked')].map(c => c.value);
        const selWh = whAllChk.checked ? ['all'] : [...document.querySelectorAll('input[name="uwh"]:checked')].map(c => c.value);

        await DB.save('employees', {
          ...user, name, email,
          phone: document.getElementById('u-phone').value.trim(),
          tier: document.getElementById('u-tier').value.trim() || 'Staff',
          department: document.getElementById('u-dept').value.trim(),
          commissionPct: Number(document.getElementById('u-comm').value) || 0,
          active: document.getElementById('u-act').checked,
          canEditDelete: isAdmin || document.getElementById('u-ced').checked,
          viewCostPrice: isAdmin || document.getElementById('u-cost').checked,
          viewPnL: isAdmin || document.getElementById('u-pnl').checked,
          viewGPMargin: isAdmin || document.getElementById('u-gp').checked,
          allowedWarehouses: selWh.length ? selWh : ['all'],
          permissions: perms
        });
        await Audit.log(isEdit ? 'USER_UPDATED' : 'USER_CREATED', 'settings', `${email}`);
        Utils.closeModal(); Utils.toast('User & Rights saved!'); renderSettings(container, 'users');
      };
    };

    document.getElementById('btn-add-usr').onclick = () => openUserModal();
    document.getElementById('btn-exp-usr').onclick = () => ExcelTool.exportJSON(employees, 'Users_Access_List.xlsx', 'Users');
    document.getElementById('imp-usr').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
      for (const r of rows) if (r.Name && r.Email) {
        await DB.save('employees', { name: r.Name, email: r.Email, phone: r.Phone || '', tier: r.Tier || 'Staff', department: r.Department || '', commissionPct: Number(r.CommissionPct) || 0, active: true, canEditDelete: false, viewCostPrice: false, viewPnL: false, viewGPMargin: false, allowedWarehouses: ['all'], permissions: ['dashboard', 'sales'] });
      }
      renderSettings(container, 'users');
    });
    panel.querySelectorAll('[data-ed-u]').forEach(b => b.onclick = () => openUserModal(employees.find(x => x.id === b.dataset.edU)));
    panel.querySelectorAll('[data-rst-u]').forEach(b => b.onclick = async () => {
      const u = employees.find(x => x.id === b.dataset.rstU);
      if (!u?.email || !confirm(`Send password reset email to ${u.email}?`)) return;
      try {
        const resetFn = Auth.sendPasswordReset || Auth.resetPassword;
        if (resetFn) await resetFn.call(Auth, u.email);
        else {
          const { getAuth, sendPasswordResetEmail } = await import('https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js');
          await sendPasswordResetEmail(getAuth(), u.email);
        }
        Utils.toast(`Password reset email sent to ${u.email}!`);
      } catch (err) {
        Utils.toast(`Reset failed: ${err.message} (Or reset directly in Firebase Console -> Authentication)`, 'error');
      }
    });
    panel.querySelectorAll('[data-dl-u]').forEach(b => b.onclick = async () => {
      const u = employees.find(x => x.id === b.dataset.dlU);
      if (!u) return;
      if (!confirm(`Disable ERP access & remove profile for "${u.name}" (${u.email || '-'})?\n\nNote: To permanently delete the Auth account itself, also remove it in Firebase Console -> Authentication.`)) return;
      await DB.save('employees', { ...u, active: false });
      await DB.remove('employees', u.id);
      await Audit.log('USER_DELETED', 'settings', `${u.email || u.name}`);
      Utils.toast('User profile removed & access disabled.');
      renderSettings(container, 'users');
    });
  }

  // 2B. TELEGRAM BOT ALERTS (SEPARATE SALES & WMS CHAT IDS)
  else if (initialTab === 'telegram') {
    const cfg = await TelegramAlert.getConfig();
    panel.innerHTML = `
      <form id="f-tg-tab" class="card p-5 max-w-2xl space-y-4 text-xs">
        <div class="border-b pb-2">
          <h3 class="font-bold text-base"><i class="fa-solid fa-paper-plane text-sky-600 mr-1.5"></i>Telegram Bot Alerts</h3>
          <p class="text-slate-500 mt-0.5">Route Sales Orders to a Sales group and WMS In/Out to a Warehouse group (blank uses Default Chat ID).</p>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="font-semibold block mb-1">Bot Token</label><input name="botToken" value="${cfg.botToken}" class="input-field font-mono" placeholder="123456789:ABCdef..." /></div>
          <div><label class="font-semibold block mb-1">Default / Owner Chat ID</label><input name="chatId" value="${cfg.chatId}" class="input-field font-mono" placeholder="-1001234567890" /></div>
          <div><label class="font-semibold block mb-1 text-blue-800">Sales Team Chat / Group ID (Optional)</label><input name="salesChatId" value="${cfg.salesChatId || ''}" class="input-field font-mono" placeholder="Leave blank to use Default ID" /></div>
          <div><label class="font-semibold block mb-1 text-indigo-800">WMS / WH Group Chat ID (Optional)</label><input name="wmsChatId" value="${cfg.wmsChatId || ''}" class="input-field font-mono" placeholder="Leave blank to use Default ID" /></div>
        </div>
        <div class="p-3 bg-slate-50 rounded-xl border space-y-2 font-semibold">
          <label class="flex items-center gap-2"><input type="checkbox" name="enabled" ${cfg.enabled ? 'checked' : ''} /> Enable Telegram Notifications</label>
          <label class="flex items-center gap-2 text-blue-800"><input type="checkbox" name="onNewSale" ${cfg.onNewSale ? 'checked' : ''} /> Alert on New Sales Order (→ Sales Group)</label>
          <label class="flex items-center gap-2 text-indigo-800"><input type="checkbox" name="onWmsInOut" ${cfg.onWmsInOut !== false ? 'checked' : ''} /> Alert on WMS Inbound / Outbound / Dispatch (→ WMS Group)</label>
          <label class="flex items-center gap-2"><input type="checkbox" name="onLowStock" ${cfg.onLowStock ? 'checked' : ''} /> Alert on Low Stock (→ Default)</label>
          <label class="flex items-center gap-2"><input type="checkbox" name="onDailyClosing" ${cfg.onDailyClosing ? 'checked' : ''} /> Alert on Daily Cash Closing (→ Default)</label>
        </div>
        <div class="flex flex-wrap gap-2 pt-1">
          <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Telegram Settings</button>
          <button type="button" id="btn-tg-test" class="btn-secondary"><i class="fa-solid fa-paper-plane text-sky-600"></i> Test Default</button>
          <button type="button" id="btn-tg-test-sales" class="btn-secondary text-blue-700"><i class="fa-solid fa-receipt"></i> Test Sales</button>
          <button type="button" id="btn-tg-test-wms" class="btn-secondary text-indigo-700"><i class="fa-solid fa-boxes-packing"></i> Test WMS</button>
        </div>
      </form>
    `;

    const form = document.getElementById('f-tg-tab');
    const readTg = () => {
      const fd = new FormData(form);
      return {
        botToken: String(fd.get('botToken') || '').trim(),
        chatId: String(fd.get('chatId') || '').trim(),
        salesChatId: String(fd.get('salesChatId') || '').trim(),
        wmsChatId: String(fd.get('wmsChatId') || '').trim(),
        enabled: fd.get('enabled') === 'on',
        onNewSale: fd.get('onNewSale') === 'on',
        onWmsInOut: fd.get('onWmsInOut') === 'on',
        onLowStock: fd.get('onLowStock') === 'on',
        onDailyClosing: fd.get('onDailyClosing') === 'on'
      };
    };

    document.getElementById('btn-tg-test').onclick = async () => {
      try {
        await TelegramAlert.sendMessage(`<b>SmartBiz ERP v2.2</b>\nDefault test alert at ${new Date().toLocaleString()}.`, { ...readTg(), enabled: true }, 'default');
        Utils.toast('Default test message sent!');
      } catch (err) { Utils.toast('Telegram test failed: ' + err.message, 'error'); }
    };
    document.getElementById('btn-tg-test-sales').onclick = async () => {
      try {
        await TelegramAlert.sendMessage(`<b>🧾 Sales Channel Test</b>\nNew SO alerts route here at ${new Date().toLocaleString()}.`, { ...readTg(), enabled: true }, 'sales');
        Utils.toast('Sales test message sent!');
      } catch (err) { Utils.toast('Sales test failed: ' + err.message, 'error'); }
    };
    document.getElementById('btn-tg-test-wms').onclick = async () => {
      try {
        await TelegramAlert.sendMessage(`<b>📦 WMS Channel Test</b>\nInbound / Outbound alerts route here at ${new Date().toLocaleString()}.`, { ...readTg(), enabled: true }, 'wms');
        Utils.toast('WMS test message sent!');
      } catch (err) { Utils.toast('WMS test failed: ' + err.message, 'error'); }
    };

    form.onsubmit = async (e) => {
      e.preventDefault();
      await TelegramAlert.saveConfig(readTg());
      await Audit.log('TELEGRAM_UPDATED', 'settings', 'Updated Telegram Bot alert settings (Sales & WMS channels)');
      Utils.toast('Telegram settings saved!');
    };
  }

  // 3. 3-LAYER PRODUCT CATEGORY SETUP
  else if (initialTab === 'categories') {
    const getPath = (c) => {
      if (c.level === 1) return c.name;
      const p1 = categories.find(x => x.id === c.parentId);
      if (c.level === 2) return `${p1?.name || '?'} > ${c.name}`;
      const p0 = categories.find(x => x.id === p1?.parentId);
      return `${p0?.name || '?'} > ${p1?.name || '?'} > ${c.name}`;
    };

    panel.innerHTML = `
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div class="flex flex-wrap gap-2">
          <button id="btn-add-cat" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add Category (L1 / L2 / L3)</button>
          <button id="btn-exp-cat" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
          <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="imp-cat" accept=".xlsx,.csv" class="hidden"></label>
        </div>
        <span class="text-xs text-slate-500">Layer 1 (Main) → Layer 2 (Sub) → Layer 3 (Child)</span>
      </div>
      <div class="card overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Layer</th><th class="p-3">Category Name</th><th class="p-3">Full 3-Layer Path</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody class="divide-y">
            ${categories.sort((a, b) => a.level - b.level || getPath(a).localeCompare(getPath(b))).map(c => `
              <tr class="hover:bg-slate-50">
                <td class="p-3"><span class="badge ${c.level === 1 ? 'bg-blue-100 text-blue-800' : c.level === 2 ? 'bg-indigo-100 text-indigo-700' : 'bg-emerald-100 text-emerald-700'}">Layer ${c.level}</span></td>
                <td class="p-3 font-bold">${c.name}</td>
                <td class="p-3 text-slate-600">${getPath(c)}</td>
                <td class="p-3 text-right space-x-2 whitespace-nowrap">
                  <button data-ed-cat="${c.id}" class="text-blue-600 font-semibold">Edit</button>
                  <button data-dl-cat="${c.id}" class="text-rose-600">Delete</button>
                </td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>
    `;

    const openCatModal = (existing = null) => {
      const c = existing || { name: '', level: 1, parentId: '' };
      Utils.openModal(existing ? 'Edit Category' : 'Add 3-Layer Product Category', `
        <form id="f-cat" class="space-y-3">
          <div>
            <label class="text-xs font-semibold">Category Layer</label>
            <select id="cat-lvl" class="input-field">
              <option value="1" ${c.level === 1 ? 'selected' : ''}>Layer 1 — Main Category</option>
              <option value="2" ${c.level === 2 ? 'selected' : ''}>Layer 2 — Sub Category (Under L1)</option>
              <option value="3" ${c.level === 3 ? 'selected' : ''}>Layer 3 — Child Category (Under L2)</option>
            </select>
          </div>
          <div id="cat-parent-wrap" class="${c.level === 1 ? 'hidden' : ''}">
            <label class="text-xs font-semibold">Parent Category</label>
            <select id="cat-par" class="input-field"></select>
          </div>
          <div><label class="text-xs font-semibold">Category Name *</label><input id="cat-name" class="input-field" value="${c.name}" required></div>
          <button type="submit" class="btn-primary w-full justify-center">Save Category</button>
        </form>
      `, 'md');

      const fillParents = () => {
        const lvl = Number(document.getElementById('cat-lvl').value);
        const wrap = document.getElementById('cat-parent-wrap');
        const sel = document.getElementById('cat-par');
        wrap.classList.toggle('hidden', lvl === 1);
        if (lvl > 1) {
          const parents = categories.filter(x => x.level === lvl - 1 && x.id !== c.id);
          sel.innerHTML = parents.map(p => `<option value="${p.id}" ${p.id === c.parentId ? 'selected' : ''}>${getPath(p)}</option>`).join('');
        }
      };
      document.getElementById('cat-lvl').onchange = fillParents;
      fillParents();

      document.getElementById('f-cat').onsubmit = async (e) => {
        e.preventDefault();
        const level = Number(document.getElementById('cat-lvl').value);
        const parentId = level === 1 ? '' : document.getElementById('cat-par').value;
        if (level > 1 && !parentId) return Utils.toast(`Create a Layer ${level - 1} category first`, 'error');
        await DB.save('productCategories', { ...c, name: document.getElementById('cat-name').value.trim(), level, parentId });
        Utils.closeModal(); Utils.toast('Category saved!'); renderSettings(container, 'categories');
      };
    };

    document.getElementById('btn-add-cat').onclick = () => openCatModal();
    document.getElementById('btn-exp-cat').onclick = () => ExcelTool.exportJSON(categories.map(c => ({ ID: c.id, Layer: c.level, Name: c.name, Path: getPath(c) })), 'Product_Categories_3Layer.xlsx', 'Categories');
    document.getElementById('imp-cat').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
      let current = await DB.getAll('productCategories');
      const ensure = async (name, level, parentId) => {
        let found = current.find(x => x.level === level && x.parentId === parentId && x.name.toLowerCase() === name.toLowerCase());
        if (!found) { found = await DB.save('productCategories', { name, level, parentId }); current.push(found); }
        return found;
      };
      for (const r of rows) {
        if (r.Layer1) {
          const l1 = await ensure(String(r.Layer1).trim(), 1, '');
          if (r.Layer2) {
            const l2 = await ensure(String(r.Layer2).trim(), 2, l1.id);
            if (r.Layer3) await ensure(String(r.Layer3).trim(), 3, l2.id);
          }
        } else if (r.Name) await ensure(String(r.Name).trim(), Number(r.Layer) || 1, '');
      }
      renderSettings(container, 'categories');
    });
    panel.querySelectorAll('[data-ed-cat]').forEach(b => b.onclick = () => openCatModal(categories.find(x => x.id === b.dataset.edCat)));
    panel.querySelectorAll('[data-dl-cat]').forEach(b => b.onclick = async () => { if (confirm('Delete category?')) { await DB.remove('productCategories', b.dataset.dlCat); renderSettings(container, 'categories'); } });
  }

  // 4. EXPENSE CATEGORIES SETUP
  else if (initialTab === 'exp_cats') {
    renderSimpleCrud(panel, {
      title: 'Expense Categories Setup', col: 'expenseCategories', list: expCats, tab: 'exp_cats', container,
      columns: ['Code', 'Expense Category Name', 'Description / Note', 'Status'],
      rowFn: x => `<td class="p-3 font-mono font-bold">${x.code || '-'}</td><td class="p-3 font-semibold">${x.name}</td><td class="p-3 text-slate-500">${x.note || '-'}</td><td class="p-3"><span class="badge bg-emerald-100 text-emerald-700">Active</span></td>`,
      fields: [
        { id: 'code', label: 'Category Code (e.g. EXP-RENT)', req: true },
        { id: 'name', label: 'Expense Category Name *', req: true },
        { id: 'note', label: 'Description / Remark', type: 'textarea', def: '' }
      ]
    });
  }

  // 5-8. PAYMENT METHODS, TAX, TERMS, PRICE TIERS
  else if (initialTab === 'payments') {
    renderSimpleCrud(panel, {
      title: 'Payment Methods Setup', col: 'paymentMethods', list: payMethods, tab: 'payments', container,
      columns: ['Name', 'Type', 'Account No', 'Status'],
      rowFn: x => `<td class="p-3 font-semibold">${x.name}</td><td class="p-3">${x.type}</td><td class="p-3 font-mono">${x.accountNo || '-'}</td><td class="p-3"><span class="badge ${x.active !== false ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-200'}">${x.active !== false ? 'Active' : 'Disabled'}</span></td>`,
      fields: [
        { id: 'name', label: 'Method Name (e.g. KBZPay)', req: true },
        { id: 'type', label: 'Category (Cash / Bank / Mobile Wallet / Credit)', def: 'Mobile Wallet' },
        { id: 'accountNo', label: 'Account / Phone Number', def: '' }
      ]
    });
  } else if (initialTab === 'tax') {
    panel.innerHTML = `
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div>
          <h3 class="font-bold text-sm">Tax Tiers Setup (Inclusive / Exclusive &amp; Default)</h3>
          <p class="text-[11px] text-slate-400">Default Tax Tier will be auto-selected on new Sales &amp; Purchase Orders.</p>
        </div>
        <button id="tx-add" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add Tax Tier</button>
      </div>
      <div class="card overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Tax Name</th><th class="p-3">Rate %</th><th class="p-3">Mode</th><th class="p-3">Default</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody class="divide-y">
            ${taxTiers.map(x => `
              <tr class="hover:bg-slate-50">
                <td class="p-3 font-semibold">${x.name}</td>
                <td class="p-3 font-bold text-blue-600">${x.rate}%</td>
                <td class="p-3"><span class="badge ${x.inclusive ? 'bg-purple-100 text-purple-700' : 'bg-slate-100 text-slate-700'}">${x.inclusive ? 'Tax Inclusive' : 'Tax Exclusive'}</span></td>
                <td class="p-3">${x.isDefault ? '<span class="badge bg-emerald-100 text-emerald-700 font-bold">Default ✓</span>' : `<button type="button" data-tx-def="${x.id}" class="text-indigo-600 font-semibold hover:underline">Set Default</button>`}</td>
                <td class="p-3 text-right space-x-2 whitespace-nowrap">
                  <button type="button" data-tx-ed="${x.id}" class="text-blue-600 font-semibold">Edit</button>
                  <button type="button" data-tx-dl="${x.id}" class="text-rose-600">Delete</button>
                </td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>`;

    const openTaxModal = (existing = null) => {
      const t = existing || { name: '', rate: 5, inclusive: false, isDefault: !taxTiers.some(x => x.isDefault) };
      Utils.openModal(existing ? `Edit Tax Tier: ${t.name}` : 'Add Tax Tier', `
        <form id="f-tax-tier" class="space-y-3 text-xs">
          <div><label class="font-semibold block mb-1">Tax Tier Name *</label><input id="tx-name" class="input-field" value="${t.name}" placeholder="e.g. Commercial Tax 5%" required></div>
          <div class="grid grid-cols-2 gap-3">
            <div><label class="font-semibold block mb-1">Tax Rate % *</label><input id="tx-rate" type="number" min="0" max="100" step="any" class="input-field" value="${t.rate}" required></div>
            <div><label class="font-semibold block mb-1">Calculation Mode</label>
              <select id="tx-mode" class="input-field">
                <option value="exclusive" ${!t.inclusive ? 'selected' : ''}>Tax Exclusive (Add on top)</option>
                <option value="inclusive" ${t.inclusive ? 'selected' : ''}>Tax Inclusive (Included in price)</option>
              </select>
            </div>
          </div>
          <label class="flex items-center gap-2 font-semibold text-emerald-800 pt-1">
            <input id="tx-def" type="checkbox" ${t.isDefault ? 'checked' : ''} /> Set as Default Tax Tier for new Orders
          </label>
          <div class="flex justify-end gap-2 pt-2 border-t">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
            <button type="submit" class="btn-primary">Save Tax Tier</button>
          </div>
        </form>`, 'sm');

      document.getElementById('f-tax-tier').onsubmit = async (e) => {
        e.preventDefault();
        const isDefault = document.getElementById('tx-def').checked;
        if (isDefault) {
          for (const other of taxTiers) {
            if (other.id !== t.id && other.isDefault) {
              await DB.save('taxTiers', { ...other, isDefault: false });
            }
          }
        }
        await DB.save('taxTiers', {
          ...t,
          name: document.getElementById('tx-name').value.trim(),
          rate: Math.max(0, Number(document.getElementById('tx-rate').value || 0)),
          inclusive: document.getElementById('tx-mode').value === 'inclusive',
          isDefault
        });
        await Audit.log('TAX_TIER_SAVED', 'settings', document.getElementById('tx-name').value.trim());
        Utils.closeModal();
        Utils.toast('Tax Tier saved!');
        renderSettings(container, 'tax');
      };
    };

    document.getElementById('tx-add').onclick = () => openTaxModal();
    panel.querySelectorAll('[data-tx-ed]').forEach(b => b.onclick = () => openTaxModal(taxTiers.find(x => x.id === b.dataset.txEd)));
    panel.querySelectorAll('[data-tx-def]').forEach(b => b.onclick = async () => {
      const targetId = b.dataset.txDef;
      for (const x of taxTiers) {
        const shouldDef = x.id === targetId;
        if (Boolean(x.isDefault) !== shouldDef) {
          await DB.save('taxTiers', { ...x, isDefault: shouldDef });
        }
      }
      Utils.toast('Default Tax Tier updated!');
      renderSettings(container, 'tax');
    });
    panel.querySelectorAll('[data-tx-dl]').forEach(b => b.onclick = async () => {
      if (confirm('Delete this Tax Tier?')) {
        await DB.remove('taxTiers', b.dataset.txDl);
        renderSettings(container, 'tax');
      }
    });
  } else if (initialTab === 'terms') {
    renderSimpleCrud(panel, {
      title: 'Payment Terms Setup', col: 'paymentTerms', list: payTerms, tab: 'terms', container,
      columns: ['Term Name', 'Credit Days', 'Note'],
      rowFn: x => `<td class="p-3 font-semibold">${x.name}</td><td class="p-3 font-bold">${x.days} Days</td><td class="p-3 text-slate-500">${x.note || ''}</td>`,
      fields: [
        { id: 'name', label: 'Term Name (e.g. Net 30 Days)', req: true },
        { id: 'days', label: 'Due Days', type: 'number', def: 15, req: true },
        { id: 'note', label: 'Terms Note / Remarks', type: 'textarea', def: '' }
      ]
    });
  } else if (initialTab === 'tiers') {
    renderSimpleCrud(panel, {
      title: 'Customer Price Tiers & Discounts', col: 'customerTiers', list: custTiers, tab: 'tiers', container,
      columns: ['Tier Name', 'Default Discount %', 'Min Spend Auto-Upgrade'],
      rowFn: x => `<td class="p-3 font-semibold">${x.name}</td><td class="p-3 font-bold text-emerald-600">-${x.discountPct}%</td><td class="p-3">${Utils.formatMoney(x.minSpend)}</td>`,
      fields: [
        { id: 'name', label: 'Tier Name', req: true },
        { id: 'discountPct', label: 'Default Discount %', type: 'number', def: 5, req: true },
        { id: 'minSpend', label: 'Min Lifetime Spend (Base)', type: 'number', def: 0 }
      ]
    });
  }

  // 9. MEMBER & LOYALTY POINTS PROGRAM SETUP
  else if (initialTab === 'loyalty') {
    const lc = LoyaltyEngine.getConfig(s);
    let tierRows = JSON.parse(JSON.stringify(lc.tiers));
    const portalUrl = new URL('./member.html', window.location.href).href;

    panel.innerHTML = `
      <form id="f-loyalty" class="card p-5 max-w-3xl space-y-4 text-xs">
        <div class="flex flex-wrap justify-between items-center gap-2 border-b pb-3">
          <div>
            <h3 class="font-bold text-base"><i class="fa-solid fa-crown text-amber-500 mr-1.5"></i>Member &amp; Loyalty Points Configuration</h3>
            <p class="text-slate-500 mt-0.5">Configure earning rate, points redemption value, and automatic member tiers.</p>
          </div>
          <label class="flex items-center gap-2 font-bold text-indigo-700 bg-indigo-50 px-3 py-1.5 rounded-lg border border-indigo-200 cursor-pointer">
            <input id="lc-en" type="checkbox" ${lc.enabled ? 'checked' : ''} /> Loyalty Program Active
          </label>
        </div>

        <div class="p-3 bg-blue-50/70 rounded-xl border border-blue-200 flex flex-wrap justify-between items-center gap-2">
          <div class="min-w-0 flex-1">
            <div class="font-bold text-blue-900">Customer Mobile App URL (PWA)</div>
            <div class="font-mono text-[11px] text-blue-700 truncate">${portalUrl}</div>
          </div>
          <div class="flex gap-1.5 shrink-0">
            <button type="button" id="lc-copy-url" class="btn-secondary text-xs"><i class="fa-solid fa-copy"></i> Copy Link</button>
            <a href="./member.html" target="_blank" class="btn-primary text-xs"><i class="fa-solid fa-mobile-screen-button"></i> Open App</a>
          </div>
        </div>

        <div class="grid grid-cols-2 md:grid-cols-5 gap-3">
          <div><label class="font-semibold block mb-1">Spend Amount (Base)</label><input id="lc-per" type="number" min="1" class="input-field" value="${lc.earnPerAmount}" required /></div>
          <div><label class="font-semibold block mb-1">Earn Points</label><input id="lc-ep" type="number" min="0" step="any" class="input-field" value="${lc.earnPoints}" required /></div>
          <div><label class="font-semibold block mb-1">1 Pt Value (MMK)</label><input id="lc-val" type="number" min="0" step="any" class="input-field" value="${lc.pointValue}" required /></div>
          <div><label class="font-semibold block mb-1">Min Redeem Pts</label><input id="lc-min" type="number" min="0" class="input-field" value="${lc.minRedeemPoints}" required /></div>
          <div><label class="font-semibold block mb-1">Max Bill Redeem %</label><input id="lc-maxpct" type="number" min="0" max="100" class="input-field" value="${lc.maxRedeemPct}" required /></div>
        </div>

        <div class="space-y-2 pt-2 border-t">
          <div class="flex justify-between items-center">
            <span class="font-bold text-slate-700">Member Tiers &amp; Points Multipliers</span>
            <button type="button" id="lc-add-tier" class="btn-secondary text-xs py-1">+ Add Tier</button>
          </div>
          <div class="border rounded-xl overflow-x-auto">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-600">
                <tr><th class="p-2">Tier Name</th><th class="p-2">Min Lifetime Pts</th><th class="p-2">Earn Multiplier (x)</th><th class="p-2 w-10"></th></tr>
              </thead>
              <tbody id="lc-tiers-body" class="divide-y"></tbody>
            </table>
          </div>
        </div>

        <div class="flex justify-end pt-2 border-t">
          <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Loyalty Settings</button>
        </div>
      </form>
    `;

    const drawTiers = () => {
      const tbody = document.getElementById('lc-tiers-body');
      tbody.innerHTML = tierRows.map((t, idx) => `
        <tr>
          <td class="p-1.5"><input data-lt-name="${idx}" class="input-field text-xs py-1" value="${t.name}" required /></td>
          <td class="p-1.5"><input data-lt-min="${idx}" type="number" min="0" class="input-field text-xs py-1" value="${t.minPoints}" required /></td>
          <td class="p-1.5"><input data-lt-mult="${idx}" type="number" min="1" step="0.1" class="input-field text-xs py-1" value="${t.multiplier}" required /></td>
          <td class="p-1.5 text-center">${tierRows.length > 1 ? `<button type="button" data-lt-rm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button>` : ''}</td>
        </tr>`).join('');
      tbody.querySelectorAll('[data-lt-name]').forEach(el => el.oninput = () => { tierRows[el.dataset.ltName].name = el.value; });
      tbody.querySelectorAll('[data-lt-min]').forEach(el => el.oninput = () => { tierRows[el.dataset.ltMin].minPoints = Math.max(0, Number(el.value) || 0); });
      tbody.querySelectorAll('[data-lt-mult]').forEach(el => el.oninput = () => { tierRows[el.dataset.ltMult].multiplier = Math.max(1, Number(el.value) || 1); });
      tbody.querySelectorAll('[data-lt-rm]').forEach(el => el.onclick = () => { tierRows.splice(Number(el.dataset.ltRm), 1); drawTiers(); });
    };
    drawTiers();

    document.getElementById('lc-add-tier').onclick = () => {
      tierRows.push({ id: `mt_${Date.now()}`, name: 'VIP', minPoints: 10000, multiplier: 2.5, color: '#4f46e5' });
      drawTiers();
    };
    document.getElementById('lc-copy-url').onclick = async () => {
      try { await navigator.clipboard.writeText(portalUrl); Utils.toast('Customer App link copied!'); }
      catch (_) { prompt('Copy Customer App link:', portalUrl); }
    };
    document.getElementById('f-loyalty').onsubmit = async (e) => {
      e.preventDefault();
      const cleanTiers = tierRows
        .filter(t => String(t.name || '').trim())
        .map(t => ({ ...t, name: String(t.name).trim(), minPoints: Math.max(0, Number(t.minPoints || 0)), multiplier: Math.max(1, Number(t.multiplier || 1)) }))
        .sort((a, b) => a.minPoints - b.minPoints);
      const loyaltyConfig = {
        enabled: document.getElementById('lc-en').checked,
        earnPerAmount: Math.max(1, Number(document.getElementById('lc-per').value) || 1000),
        earnPoints: Math.max(0, Number(document.getElementById('lc-ep').value) || 0),
        pointValue: Math.max(0, Number(document.getElementById('lc-val').value) || 0),
        minRedeemPoints: Math.max(0, Number(document.getElementById('lc-min').value) || 0),
        maxRedeemPct: Math.min(100, Math.max(0, Number(document.getElementById('lc-maxpct').value) || 50)),
        tiers: cleanTiers
      };
      await DB.save('settings', { ...s, loyaltyConfig });
      await Audit.log('LOYALTY_CONFIG_UPDATED', 'settings', `Earn ${loyaltyConfig.earnPoints}pt/${loyaltyConfig.earnPerAmount}, 1pt=${loyaltyConfig.pointValue}`);
      Utils.toast('Member & Loyalty settings saved!');
    };
  }

  // 10. PROMOTIONS & POINTS CAMPAIGNS
  else if (initialTab === 'promotions') {
    renderSimpleCrud(panel, {
      title: 'Promotions & Points Campaigns Setup', col: 'promotions', list: promos, tab: 'promotions', container,
      columns: ['Code', 'Campaign Name', 'Discount', 'Points Boost (Promo)', 'Min Spend', 'Validity'],
      rowFn: x => {
        const mult = Number(x.pointsMultiplier || 1);
        const bonus = Number(x.bonusPoints || 0);
        const ptsBadges = [
          mult > 1 ? `<span class="badge bg-blue-100 text-blue-700">${mult}x Pts</span>` : '',
          bonus > 0 ? `<span class="badge bg-indigo-100 text-indigo-700">+${bonus} Pts</span>` : '',
          x.targetTier ? `<span class="badge bg-amber-100 text-amber-800">${x.targetTier}</span>` : ''
        ].filter(Boolean).join(' ') || '<span class="text-slate-400">-</span>';
        return `
          <td class="p-3 font-mono font-bold text-purple-700">${x.code}</td>
          <td class="p-3 font-semibold">${x.name}</td>
          <td class="p-3">${Number(x.value || 0) > 0 ? (x.type === 'percent' ? x.value + '%' : Utils.formatMoney(x.value)) : '-'}</td>
          <td class="p-3 space-x-1">${ptsBadges}</td>
          <td class="p-3">${Utils.formatMoney(x.minSpend)}</td>
          <td class="p-3 text-[11px]">${x.startDate} → ${x.endDate}</td>`;
      },
      fields: [
        { id: 'code', label: 'Promo Code (e.g. DOUBLEPTS)', req: true },
        { id: 'name', label: 'Campaign Name *', req: true },
        { id: 'type', label: 'Discount Type (percent or fixed)', def: 'percent' },
        { id: 'value', label: 'Cash / % Discount Value (0 if Points-only)', type: 'number', def: 0, req: true },
        { id: 'pointsMultiplier', label: 'Points Multiplier (e.g. 2 for 2x Points, 1 = normal)', type: 'number', def: 1 },
        { id: 'bonusPoints', label: 'Extra Bonus Points (e.g. 50 pts)', type: 'number', def: 0 },
        { id: 'targetTier', label: 'Target Member Tier (Optional: Bronze / Silver / Gold / Platinum)', def: '' },
        { id: 'minSpend', label: 'Min Spend', type: 'number', def: 0 },
        { id: 'startDate', label: 'Start Date', type: 'date', def: Utils.today() },
        { id: 'endDate', label: 'End Date', type: 'date', def: '2026-12-31' }
      ]
    });
  } else if (initialTab === 'warehouses') {
    renderSimpleCrud(panel, {
      title: 'Multi-Locations / Warehouses Setup', col: 'warehouses', list: warehouses, tab: 'warehouses', container,
      columns: ['Code', 'Warehouse / Branch Name', 'Address', 'Phone'],
      rowFn: x => `<td class="p-3 font-mono font-bold">${x.code || '-'}</td><td class="p-3 font-semibold">${x.name}</td><td class="p-3 text-slate-600">${Utils.nl2br ? Utils.nl2br(x.location) : (x.location || '')}</td><td class="p-3">${x.phone || ''}</td>`,
      fields: [
        { id: 'code', label: 'Location Code (e.g. YGN-HQ)', req: true },
        { id: 'name', label: 'Location / Warehouse Name', req: true },
        { id: 'location', label: 'Full Address (Paragraph)', type: 'textarea', def: '' },
        { id: 'phone', label: 'Branch Phone', def: '' }
      ]
    });
  }

  // 11. DETAILED LETTERHEAD PRINT SETUP
  else if (initialTab === 'print') {
    const bc = BarcodeTool.defaultConfig(s.barcodeConfig || {});
    const lhMode = pc.letterheadMode || 'standard';
    const paperSize = pc.paperSize || 'A4';
    const delDocType = pc.deliveryDocType || 'waybill';

    panel.innerHTML = `
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <form id="f-print" class="card p-5 space-y-3.5 text-xs">
          <div class="flex justify-between items-center border-b pb-2">
            <div>
              <h3 class="font-bold text-sm"><i class="fa-solid fa-file-invoice text-blue-600 mr-1"></i>Document Print &amp; Letterhead Setup</h3>
              <p class="text-[11px] text-slate-400">Letterhead on top, adjustable divider line, invoice info below line &amp; signature spacing</p>
            </div>
            <button type="button" id="btn-test-print" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Test Print</button>
          </div>

          <div class="grid grid-cols-2 md:grid-cols-3 gap-2.5">
            <div><label class="font-semibold block mb-0.5">Default Layout</label>
              <select id="pc-layout" class="input-field text-xs">
                <option value="a4_modern" ${pc.layout !== 'thermal' ? 'selected' : ''}>Standard Sheet (A4/A5/Custom)</option>
                <option value="thermal" ${pc.layout === 'thermal' ? 'selected' : ''}>80mm Thermal Receipt</option>
              </select>
            </div>
            <div><label class="font-semibold block mb-0.5">Paper Size</label>
              <select id="pc-paper" class="input-field text-xs">
                <option value="A4" ${paperSize === 'A4' ? 'selected' : ''}>A4 (210 × 297 mm)</option>
                <option value="A5" ${paperSize === 'A5' ? 'selected' : ''}>A5 (148 × 210 mm)</option>
                <option value="Letter" ${paperSize === 'Letter' ? 'selected' : ''}>US Letter</option>
                <option value="Custom" ${paperSize === 'Custom' ? 'selected' : ''}>Custom (mm)</option>
              </select>
            </div>
            <div><label class="font-semibold block mb-0.5">Delivery Print Style</label>
              <select id="pc-del-doctype" class="input-field text-xs font-semibold text-blue-800">
                <option value="waybill" ${delDocType === 'waybill' ? 'selected' : ''}>Waybill (DHL Style)</option>
                <option value="delivery_note" ${delDocType === 'delivery_note' ? 'selected' : ''}>Delivery Note (Letterhead)</option>
              </select>
            </div>
          </div>

          <div id="pc-custom-paper-wrap" class="${paperSize === 'Custom' ? '' : 'hidden'} grid grid-cols-2 gap-2.5 p-2.5 bg-blue-50/60 rounded-xl border border-blue-200">
            <div><label class="font-semibold block mb-0.5">Custom Width (mm)</label><input id="pc-cw" type="number" min="50" max="500" step="0.5" class="input-field text-xs" value="${pc.customPaperWidthMm || 210}"></div>
            <div><label class="font-semibold block mb-0.5">Custom Height (mm)</label><input id="pc-ch" type="number" min="50" max="600" step="0.5" class="input-field text-xs" value="${pc.customPaperHeightMm || 297}"></div>
          </div>

          <div class="grid grid-cols-4 gap-2">
            <div><label class="font-semibold block mb-0.5">Top (mm)</label><input id="pc-mt" type="number" min="0" max="80" step="0.5" class="input-field text-xs" value="${pc.marginTopMm ?? 8}"></div>
            <div><label class="font-semibold block mb-0.5">Right (mm)</label><input id="pc-mr" type="number" min="0" max="50" step="0.5" class="input-field text-xs" value="${pc.marginRightMm ?? 10}"></div>
            <div><label class="font-semibold block mb-0.5">Bottom (mm)</label><input id="pc-mb" type="number" min="0" max="80" step="0.5" class="input-field text-xs" value="${pc.marginBottomMm ?? 8}"></div>
            <div><label class="font-semibold block mb-0.5">Left (mm)</label><input id="pc-ml" type="number" min="0" max="50" step="0.5" class="input-field text-xs" value="${pc.marginLeftMm ?? 10}"></div>
          </div>

          <div class="p-3 bg-indigo-50/60 rounded-xl border border-indigo-200 space-y-2.5">
            <div>
              <label class="font-bold text-indigo-950 block mb-1"><i class="fa-solid fa-heading mr-1"></i>Top Letterhead Style</label>
              <select id="pc-lh-mode" class="input-field text-xs font-semibold">
                <option value="standard" ${lhMode === 'standard' ? 'selected' : ''}>Standard (Company Logo + Name + Address)</option>
                <option value="preprinted" ${lhMode === 'preprinted' ? 'selected' : ''}>Pre-Printed Letterhead Paper (Leave Blank Space on Top)</option>
                <option value="banner" ${lhMode === 'banner' ? 'selected' : ''}>Custom Full-Width Letterhead Banner Image</option>
              </select>
            </div>

            <div id="pc-lh-preprinted-wrap" class="${lhMode === 'preprinted' ? '' : 'hidden'} grid grid-cols-2 gap-2.5 items-center">
              <div>
                <label class="font-semibold text-indigo-900 block mb-0.5">Blank Top Space Height (mm)</label>
                <input id="pc-lh-blank" type="number" min="0" max="150" step="1" class="input-field text-xs" value="${pc.letterheadBlankTopMm ?? 35}">
              </div>
              <div class="text-[11px] text-indigo-800 pt-4">Leaves exact empty space at top so your pre-printed letterhead isn't overlapped.</div>
            </div>

            <div id="pc-lh-banner-wrap" class="${lhMode === 'banner' ? '' : 'hidden'} space-y-2">
              <div class="flex flex-wrap items-center gap-2">
                <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-upload"></i> Upload Letterhead Image<input type="file" id="pc-lh-file" accept="image/*" class="hidden" /></label>
                <button type="button" id="pc-lh-clear" class="btn-secondary text-xs text-rose-600">Remove</button>
                <div class="flex items-center gap-1 ml-auto">
                  <span class="font-semibold">Height (mm):</span>
                  <input id="pc-lh-bh" type="number" min="10" max="100" step="1" class="input-field text-xs w-20 py-1" value="${pc.letterheadBannerHeightMm ?? 32}">
                </div>
              </div>
              <input id="pc-lh-url" class="input-field text-xs" value="${pc.letterheadBannerUrl || ''}" placeholder="Or paste Letterhead Banner image URL..." />
              <div id="pc-lh-preview" class="bg-white border rounded-lg p-1.5 text-center ${pc.letterheadBannerUrl ? '' : 'hidden'}">
                ${pc.letterheadBannerUrl ? `<img src="${pc.letterheadBannerUrl}" class="max-h-20 mx-auto object-contain" />` : ''}
              </div>
            </div>
          </div>

          <div class="grid grid-cols-2 sm:grid-cols-3 gap-2.5">
            <div><label class="font-semibold block mb-0.5">Brand Accent</label><input id="pc-color" type="color" class="input-field h-9 p-1" value="${pc.accentColor || '#1e40af'}"></div>
            <div><label class="font-semibold block mb-0.5">Divider Line (px, 0=Hide)</label><input id="pc-linepx" type="number" min="0" max="8" step="0.5" class="input-field text-xs" value="${pc.headerLinePx ?? 2}"></div>
            <div><label class="font-semibold block mb-0.5">Signature Top Gap (px)</label><input id="pc-siggap" type="number" min="20" max="180" step="4" class="input-field text-xs" value="${pc.signatureGapPx ?? 68}"></div>
            <div><label class="font-semibold block mb-0.5">Font Size (px)</label><input id="pc-font" type="number" min="9" max="16" class="input-field text-xs" value="${pc.fontSize || 12}"></div>
            <div><label class="font-semibold block mb-0.5">Logo Height (px)</label><input id="pc-logoh" type="number" min="24" max="100" class="input-field text-xs" value="${pc.logoHeight || 54}"></div>
            <div><label class="font-semibold block mb-0.5">Logo Align</label>
              <select id="pc-logoalign" class="input-field text-xs">
                <option value="left" ${pc.logoAlign !== 'center' ? 'selected' : ''}>Left</option>
                <option value="center" ${pc.logoAlign === 'center' ? 'selected' : ''}>Center</option>
              </select>
            </div>
          </div>

          <div class="grid grid-cols-2 sm:grid-cols-3 gap-2 font-semibold p-3 bg-slate-50 rounded-xl border">
            <label class="flex items-center gap-1.5"><input id="pc-slogo" type="checkbox" ${pc.showLogo !== false ? 'checked' : ''}> Show Logo</label>
            <label class="flex items-center gap-1.5"><input id="pc-saddr" type="checkbox" ${pc.showCompanyAddress !== false ? 'checked' : ''}> Show Address</label>
            <label class="flex items-center gap-1.5"><input id="pc-scon" type="checkbox" ${pc.showCompanyContact !== false ? 'checked' : ''}> Show Contact</label>
            <label class="flex items-center gap-1.5"><input id="pc-stax" type="checkbox" ${pc.showTaxId !== false ? 'checked' : ''}> Show Tax ID</label>
            <label class="flex items-center gap-1.5"><input id="pc-sbank" type="checkbox" ${pc.showBankInfo !== false ? 'checked' : ''}> Show Bank Info</label>
            <label class="flex items-center gap-1.5"><input id="pc-ssign" type="checkbox" ${pc.showSignatures !== false ? 'checked' : ''}> Signature Lines</label>
          </div>

          <div><label class="font-semibold block mb-0.5">Header Note</label><textarea id="pc-head" rows="2" class="input-field text-xs">${pc.headerNote || ''}</textarea></div>
          <div><label class="font-semibold block mb-0.5">Footer Note</label><textarea id="pc-foot" rows="2" class="input-field text-xs">${pc.footerNote || ''}</textarea></div>
          <div><label class="font-semibold block mb-0.5">Terms &amp; Conditions (Paragraph)</label><textarea id="pc-terms" rows="3" class="input-field text-xs">${pc.termsText || ''}</textarea></div>
          <button type="submit" class="btn-primary w-full justify-center"><i class="fa-solid fa-floppy-disk"></i> Save Document &amp; Letterhead Setup</button>
        </form>

        <form id="f-bc-cfg" class="card p-5 space-y-3.5 h-fit text-xs">
          <div class="flex justify-between items-center border-b pb-2">
            <div>
              <h3 class="font-bold text-sm"><i class="fa-solid fa-barcode text-blue-600 mr-1"></i>Barcode Paper &amp; Sticker Setup (mm)</h3>
              <p class="text-[11px] text-slate-400">Custom paper width/height (mm), sticker dimensions, gaps &amp; format</p>
            </div>
            <button type="button" id="btn-test-bc" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Test Barcode</button>
          </div>

          <div>
            <label class="font-semibold block mb-0.5">Paper Size Preset</label>
            <select id="bc-preset" class="input-field text-xs font-semibold text-blue-800">
              ${BarcodeTool.PAPER_PRESETS.map(p => `<option value="${p.id}" ${bc.paperPreset === p.id ? 'selected' : ''}>${p.name}</option>`).join('')}
            </select>
          </div>

          <div class="grid grid-cols-2 gap-2.5 p-3 bg-blue-50/60 rounded-xl border border-blue-200">
            <div><label class="font-bold text-blue-900 block mb-0.5">Paper Width (mm)</label><input id="bc-pw" type="number" min="20" max="450" step="0.5" class="input-field text-xs" value="${bc.paperWidthMm}"></div>
            <div><label class="font-bold text-blue-900 block mb-0.5">Paper Height (mm)</label><input id="bc-ph" type="number" min="15" max="450" step="0.5" class="input-field text-xs" value="${bc.paperHeightMm}"></div>
          </div>

          <div class="grid grid-cols-2 md:grid-cols-3 gap-2.5">
            <div><label class="font-semibold block mb-0.5">Sticker Width (mm)</label><input id="bc-w" type="number" min="15" max="200" step="0.5" class="input-field text-xs" value="${bc.labelWidthMm}"></div>
            <div><label class="font-semibold block mb-0.5">Sticker Height (mm)</label><input id="bc-h" type="number" min="10" max="150" step="0.5" class="input-field text-xs" value="${bc.labelHeightMm}"></div>
            <div><label class="font-semibold block mb-0.5">Columns / Row</label><input id="bc-cols" type="number" min="1" max="8" class="input-field text-xs" value="${bc.columns}"></div>
            <div><label class="font-semibold block mb-0.5">Gap X (mm)</label><input id="bc-gx" type="number" min="0" max="30" step="0.5" class="input-field text-xs" value="${bc.gapXMm}"></div>
            <div><label class="font-semibold block mb-0.5">Gap Y (mm)</label><input id="bc-gy" type="number" min="0" max="30" step="0.5" class="input-field text-xs" value="${bc.gapYMm}"></div>
            <div><label class="font-semibold block mb-0.5">Top Margin (mm)</label><input id="bc-mt" type="number" min="0" max="40" step="0.5" class="input-field text-xs" value="${bc.pageMarginTopMm}"></div>
            <div><label class="font-semibold block mb-0.5">Left Margin (mm)</label><input id="bc-ml" type="number" min="0" max="40" step="0.5" class="input-field text-xs" value="${bc.pageMarginLeftMm}"></div>
            <div><label class="font-semibold block mb-0.5">Barcode Format</label>
              <select id="bc-fmt" class="input-field text-xs">
                <option value="QR" ${bc.barcodeFormat === 'QR' ? 'selected' : ''}>QR Code (Phone Scan — Recommended)</option>
                <option value="CODE128" ${bc.barcodeFormat === 'CODE128' ? 'selected' : ''}>CODE128 Barcode</option>
                <option value="CODE39" ${bc.barcodeFormat === 'CODE39' ? 'selected' : ''}>CODE39 Barcode</option>
                <option value="EAN13" ${bc.barcodeFormat === 'EAN13' ? 'selected' : ''}>EAN13 (13 digits)</option>
              </select>
            </div>
            <div><label class="font-semibold block mb-0.5">Bar Width (px)</label><input id="bc-bw" type="number" min="0.8" max="3" step="0.1" class="input-field text-xs" value="${bc.barWidth}"></div>
            <div><label class="font-semibold block mb-0.5">Barcode Height (px)</label><input id="bc-bh" type="number" min="16" max="80" class="input-field text-xs" value="${bc.barcodeHeightPx}"></div>
            <div><label class="font-semibold block mb-0.5">Label Font (px)</label><input id="bc-fs" type="number" min="7" max="16" class="input-field text-xs" value="${bc.fontSizePx}"></div>
          </div>

          <div class="grid grid-cols-2 sm:grid-cols-3 gap-2 p-3 bg-slate-50 rounded-xl border font-semibold">
            <label class="flex items-center gap-1.5"><input id="bc-sco" type="checkbox" ${bc.showCompany ? 'checked' : ''}> Company</label>
            <label class="flex items-center gap-1.5"><input id="bc-sname" type="checkbox" ${bc.showName ? 'checked' : ''}> Product Name</label>
            <label class="flex items-center gap-1.5"><input id="bc-stxt" type="checkbox" ${bc.showBarcodeText ? 'checked' : ''}> Barcode Digits</label>
            <label class="flex items-center gap-1.5"><input id="bc-ssku" type="checkbox" ${bc.showSku ? 'checked' : ''}> SKU</label>
            <label class="flex items-center gap-1.5"><input id="bc-spr" type="checkbox" ${bc.showPrice ? 'checked' : ''}> Price</label>
            <label class="flex items-center gap-1.5"><input id="bc-sbdr" type="checkbox" ${bc.showBorder ? 'checked' : ''}> Cut Border</label>
          </div>

          <button type="submit" class="btn-primary w-full justify-center"><i class="fa-solid fa-floppy-disk"></i> Save Barcode Paper &amp; Sticker Setup</button>
        </form>
      </div>
    `;

    document.getElementById('pc-paper').onchange = (e) => {
      document.getElementById('pc-custom-paper-wrap').classList.toggle('hidden', e.target.value !== 'Custom');
    };
    document.getElementById('pc-lh-mode').onchange = (e) => {
      document.getElementById('pc-lh-preprinted-wrap').classList.toggle('hidden', e.target.value !== 'preprinted');
      document.getElementById('pc-lh-banner-wrap').classList.toggle('hidden', e.target.value !== 'banner');
    };
    document.getElementById('pc-lh-file').onchange = async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const data = await Utils.compressImage(file, 1200, 0.85);
      document.getElementById('pc-lh-url').value = data;
      const prev = document.getElementById('pc-lh-preview');
      prev.classList.remove('hidden');
      prev.innerHTML = `<img src="${data}" class="max-h-20 mx-auto object-contain" />`;
    };
    document.getElementById('pc-lh-clear').onclick = () => {
      document.getElementById('pc-lh-url').value = '';
      const prev = document.getElementById('pc-lh-preview');
      prev.classList.add('hidden');
      prev.innerHTML = '';
    };

    const readPC = () => ({
      layout: document.getElementById('pc-layout').value,
      paperSize: document.getElementById('pc-paper').value,
      deliveryDocType: document.getElementById('pc-del-doctype').value,
      customPaperWidthMm: Number(document.getElementById('pc-cw').value) || 210,
      customPaperHeightMm: Number(document.getElementById('pc-ch').value) || 297,
      marginTopMm: Number(document.getElementById('pc-mt').value ?? 8),
      marginRightMm: Number(document.getElementById('pc-mr').value ?? 10),
      marginBottomMm: Number(document.getElementById('pc-mb').value ?? 8),
      marginLeftMm: Number(document.getElementById('pc-ml').value ?? 10),
      letterheadMode: document.getElementById('pc-lh-mode').value,
      letterheadBlankTopMm: Number(document.getElementById('pc-lh-blank').value ?? 35),
      letterheadBannerUrl: document.getElementById('pc-lh-url').value.trim(),
      letterheadBannerHeightMm: Number(document.getElementById('pc-lh-bh').value ?? 32),
      headerLinePx: Math.max(0, Number(document.getElementById('pc-linepx').value ?? 2)),
      signatureGapPx: Math.max(20, Number(document.getElementById('pc-siggap').value ?? 68)),
      accentColor: document.getElementById('pc-color').value,
      fontSize: Number(document.getElementById('pc-font').value) || 12,
      logoHeight: Number(document.getElementById('pc-logoh').value) || 54,
      logoAlign: document.getElementById('pc-logoalign').value,
      showLogo: document.getElementById('pc-slogo').checked,
      showCompanyAddress: document.getElementById('pc-saddr').checked,
      showCompanyContact: document.getElementById('pc-scon').checked,
      showTaxId: document.getElementById('pc-stax').checked,
      showBankInfo: document.getElementById('pc-sbank').checked,
      showSignatures: document.getElementById('pc-ssign').checked,
      headerNote: document.getElementById('pc-head').value,
      footerNote: document.getElementById('pc-foot').value,
      termsText: document.getElementById('pc-terms').value
    });

    const readBC = () => ({
      paperPreset: document.getElementById('bc-preset').value,
      paperWidthMm: Number(document.getElementById('bc-pw').value) || 210,
      paperHeightMm: Number(document.getElementById('bc-ph').value) || 297,
      labelWidthMm: Number(document.getElementById('bc-w').value) || 50,
      labelHeightMm: Number(document.getElementById('bc-h').value) || 30,
      columns: Math.max(1, Number(document.getElementById('bc-cols').value) || 1),
      gapXMm: Number(document.getElementById('bc-gx').value ?? 0),
      gapYMm: Number(document.getElementById('bc-gy').value ?? 0),
      pageMarginTopMm: Number(document.getElementById('bc-mt').value ?? 0),
      pageMarginLeftMm: Number(document.getElementById('bc-ml').value ?? 0),
      barcodeFormat: document.getElementById('bc-fmt').value,
      barWidth: Number(document.getElementById('bc-bw').value) || 1.3,
      barcodeHeightPx: Number(document.getElementById('bc-bh').value) || 32,
      fontSizePx: Number(document.getElementById('bc-fs').value) || 10,
      showCompany: document.getElementById('bc-sco').checked,
      showName: document.getElementById('bc-sname').checked,
      showBarcodeText: document.getElementById('bc-stxt').checked,
      showSku: document.getElementById('bc-ssku').checked,
      showPrice: document.getElementById('bc-spr').checked,
      showBorder: document.getElementById('bc-sbdr').checked
    });

    document.getElementById('bc-preset').onchange = (e) => {
      const p = BarcodeTool.PAPER_PRESETS.find(x => x.id === e.target.value);
      if (!p || p.id === 'CUSTOM') return;
      document.getElementById('bc-pw').value = p.w;
      document.getElementById('bc-ph').value = p.h;
      document.getElementById('bc-cols').value = p.cols;
      document.getElementById('bc-w').value = p.lw;
      document.getElementById('bc-h').value = p.lh;
      document.getElementById('bc-gx').value = p.gx;
      document.getElementById('bc-gy').value = p.gy;
      document.getElementById('bc-mt').value = p.mt;
      document.getElementById('bc-ml').value = p.ml;
    };

    document.getElementById('f-print').onsubmit = async (e) => {
      e.preventDefault();
      await DB.save('settings', { ...s, printConfig: readPC() });
      Utils.toast('Document Print & Letterhead settings saved!');
    };

    document.getElementById('f-bc-cfg').onsubmit = async (e) => {
      e.preventDefault();
      await DB.save('settings', { ...s, barcodeConfig: readBC() });
      Utils.toast('Barcode Paper & Sticker setup saved!');
    };

    document.getElementById('btn-test-print').onclick = () => Utils.printDocument({
      title: 'SAMPLE INVOICE', docNo: 'INV-0001', date: Utils.today(), dueDate: Utils.addDays(Utils.today(), 15), statusBadge: 'PAID',
      partyTitle: 'Bill To', partyName: 'Sample Enterprise Co., Ltd', partyMeta: 'Yangon, Myanmar • 09-5551234',
      bodyHTML: `<table><thead><tr><th>Description</th><th>Qty</th><th style="text-align:right;">Total</th></tr></thead><tbody><tr><td>Premium Coffee Beans (1kg)</td><td>2</td><td style="text-align:right;">${Utils.formatMoney(70000)}</td></tr></tbody></table>`,
      totalsHTML: `<div>Subtotal: ${Utils.formatMoney(70000)}</div><div style="font-size:15px;font-weight:800;margin-top:4px;">TOTAL: ${Utils.formatMoney(70000)}</div>`,
      settings: { ...s, printConfig: readPC() }
    });

    document.getElementById('btn-test-bc').onclick = () => {
      const cfg = readBC();
      BarcodeTool.printLabels(
        { name: 'Sample Product Item', sku: 'SKU-1001', barcode: '8851234567890', price: 25000 },
        Math.max(1, cfg.columns * 2),
        s.companyName || 'SmartBiz ERP',
        cfg
      );
    };
  }

  // 12. GROUP-FILTERED ACTIVITY LOG
  else if (initialTab === 'activity') {
    const modules = [...new Set(logs.map(l => l.module || 'other'))];
    const actors = [...new Set(logs.map(l => l.employeeName || 'System'))];
    panel.innerHTML = `
      <div class="card p-4 space-y-3">
        <div class="flex flex-wrap gap-2 items-end justify-between">
          <div class="flex flex-wrap gap-2 items-end">
            <div><label class="text-[11px] font-semibold block">Module Group</label><select id="al-mod" class="input-field text-xs w-36"><option value="">All Modules</option>${modules.map(m => `<option>${m}</option>`).join('')}</select></div>
            <div><label class="text-[11px] font-semibold block">User / Staff</label><select id="al-usr" class="input-field text-xs w-40"><option value="">All Users</option>${actors.map(a => `<option>${a}</option>`).join('')}</select></div>
            <div><label class="text-[11px] font-semibold block">From Date</label><input id="al-from" type="date" class="input-field text-xs w-36"></div>
            <div><label class="text-[11px] font-semibold block">Keyword</label><input id="al-q" class="input-field text-xs w-40" placeholder="Search..."></div>
          </div>
          <button id="btn-exp-al" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Log</button>
        </div>
        <div id="al-list" class="max-h-[460px] overflow-y-auto divide-y text-xs border rounded-xl"></div>
      </div>
    `;
    let filtered = [];
    const drawLogs = () => {
      const m = document.getElementById('al-mod').value;
      const u = document.getElementById('al-usr').value;
      const d = document.getElementById('al-from').value;
      const q = document.getElementById('al-q').value.toLowerCase();
      filtered = logs.filter(l => (!m || l.module === m) && (!u || l.employeeName === u) && (!d || (l.timestamp || '').slice(0, 10) >= d) && (!q || `${l.action} ${l.details}`.toLowerCase().includes(q))).slice().reverse();
      document.getElementById('al-list').innerHTML = !filtered.length
        ? `<p class="p-6 text-center text-slate-400">No matching activity logs.</p>`
        : filtered.map(l => `
            <div class="p-2.5 flex justify-between gap-3 hover:bg-slate-50">
              <div><span class="badge bg-blue-50 text-blue-700 mr-1">${l.module}</span><span class="badge bg-slate-100 text-slate-700 mr-1.5">${l.action}</span><strong>${l.employeeName}</strong>: ${l.details}</div>
              <span class="text-slate-400 font-mono whitespace-nowrap">${(l.timestamp || '').replace('T', ' ').slice(0, 16)}</span>
            </div>`).join('');
    };
    ['al-mod', 'al-usr', 'al-from', 'al-q'].forEach(id => document.getElementById(id).oninput = drawLogs);
    document.getElementById('btn-exp-al').onclick = () => ExcelTool.exportJSON(filtered, `Activity_Log_${Utils.today()}.xlsx`, 'ActivityLog');
    drawLogs();
  }

  // 13. BACKUP, CURRENCIES (EDIT + DELETE + BASE), PERFORMANCE CACHE & DEMO PURGE
  else if (initialTab === 'backup') {
    const baseCode = String(s.baseCurrency || s.currencies[0]?.code || 'MMK').toUpperCase();
    const cacheStats = DB.getCacheStats ? DB.getCacheStats() : { cachedCollections: 0, totalCachedDocs: 0, readsThisSession: 0, ttlMinutes: 10 };
    const canDeleteAnyCur = (s.currencies || []).length > 1;

    panel.innerHTML = `
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 mb-4">
        <div class="card p-5 space-y-3">
          <div class="flex justify-between items-center gap-2">
            <div>
              <h3 class="font-bold text-sm">Currencies &amp; Exchange Rates</h3>
              <p class="text-[11px] text-slate-400">Base Currency: <strong class="text-blue-700">${baseCode}</strong> • Edit rates or delete currencies</p>
            </div>
            <button id="btn-add-cur" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add Currency</button>
          </div>
          <div class="divide-y text-xs">
            ${(s.currencies || []).map((c, idx) => {
              const isBase = String(c.code || '').toUpperCase() === baseCode;
              return `
                <div class="py-2.5 flex flex-wrap justify-between items-center gap-2">
                  <div>
                    <strong class="text-sm text-slate-800">${c.code}</strong>
                    <span class="text-slate-500">(${c.symbol || c.code})</span>
                    ${isBase
                      ? `<span class="badge bg-blue-100 text-blue-700 ml-1">Base (1.0)</span>`
                      : `<span class="text-slate-600 ml-1">— 1 ${c.code} = <strong>${Number(c.rate).toLocaleString()}</strong> ${baseCode}</span>`}
                  </div>
                  <div class="flex items-center gap-1.5 shrink-0">
                    ${!isBase ? `<button type="button" data-base-cur="${idx}" class="btn-secondary text-[11px] py-1 px-2 text-indigo-700">Set Base</button>` : ''}
                    <button type="button" data-ed-cur="${idx}" class="btn-secondary text-[11px] py-1 px-2 text-blue-700"><i class="fa-solid fa-pen"></i> Edit</button>
                    ${canDeleteAnyCur ? `<button type="button" data-rm-cur="${idx}" class="btn-secondary text-[11px] py-1 px-2 text-rose-600 border-rose-200"><i class="fa-solid fa-trash"></i> Delete</button>` : ''}
                  </div>
                </div>`;
            }).join('')}
          </div>
        </div>

        <div class="card p-5 space-y-4">
          <div>
            <h3 class="font-bold text-sm">Database Backup &amp; Restore</h3>
            <p class="text-xs text-slate-500 mt-0.5">Full v2.2 JSON snapshot (including WMS Bins/Logs, FIFO layers, Loyalty Points, Picklists, Cashbook, Serials &amp; Consignments).</p>
            <div class="flex flex-wrap gap-2 mt-2.5">
              <button id="btn-bk-exp" class="btn-primary text-xs"><i class="fa-solid fa-cloud-arrow-down"></i> Download Backup</button>
              <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-cloud-arrow-up text-blue-600"></i> Restore JSON<input type="file" id="inp-bk-res" accept=".json" class="hidden"></label>
            </div>
          </div>

          <div class="pt-3 border-t space-y-2 text-xs">
            <div class="flex justify-between items-center">
              <h4 class="font-bold text-slate-700"><i class="fa-solid fa-gauge-high text-emerald-600 mr-1"></i>High-Speed Local Cache (IndexedDB)</h4>
              <span class="badge bg-emerald-100 text-emerald-700">${cacheStats.totalCachedDocs} docs cached</span>
            </div>
            <p class="text-[11px] text-slate-500">Keeps large product &amp; transaction lists fast while saving Firestore read quota. Press Sync in top bar anytime for instant cloud refresh.</p>
            <div class="flex flex-wrap items-center gap-2 pt-1">
              <label class="font-semibold">Cache Duration (mins):</label>
              <input id="inp-cache-ttl" type="number" min="0" max="1440" class="input-field text-xs w-24 py-1" value="${cacheStats.ttlMinutes}" />
              <button type="button" id="btn-save-ttl" class="btn-secondary text-xs py-1">Save TTL</button>
              <button type="button" id="btn-clr-cache" class="btn-secondary text-xs py-1 text-amber-700"><i class="fa-solid fa-broom"></i> Clear Cache</button>
            </div>
          </div>
        </div>
      </div>

      <div class="card p-5 border-rose-200 bg-rose-50/40 flex flex-wrap justify-between items-center gap-3">
        <div>
          <h3 class="font-bold text-sm text-rose-700"><i class="fa-solid fa-triangle-exclamation mr-1.5"></i>Delete All Demo Data Permanently</h3>
          <p class="text-xs text-rose-600">Removes all demo products, sales, purchases, customers, points, WMS bins/logs, picklists, cashbook, and serial records. Login &amp; company settings stay safe.</p>
        </div>
        <button type="button" id="btn-purge-demo" class="bg-rose-600 hover:bg-rose-700 text-white font-bold text-xs px-4 py-2 rounded-lg transition">
          <i class="fa-solid fa-trash-can mr-1.5"></i>Delete All Demo Data
        </button>
      </div>
    `;

    const openCurrencyModal = (editIdx = -1) => {
      const isEdit = editIdx >= 0;
      const cur = isEdit ? s.currencies[editIdx] : { code: '', symbol: '', rate: 1 };
      const isBase = isEdit && String(cur.code || '').toUpperCase() === baseCode;

      Utils.openModal(isEdit ? `Edit Currency — ${cur.code}` : 'Add New Currency', `
        <form id="f-cur" class="space-y-3 text-xs">
          <div>
            <label class="font-semibold block mb-1">Currency Code *</label>
            <input id="c-code" class="input-field uppercase font-mono" value="${cur.code || ''}" placeholder="e.g. USD, THB, SGD" ${isBase ? 'readonly' : ''} required>
          </div>
          <div>
            <label class="font-semibold block mb-1">Symbol *</label>
            <input id="c-sym" class="input-field" value="${cur.symbol || ''}" placeholder="e.g. $, ฿, Ks" required>
          </div>
          <div>
            <label class="font-semibold block mb-1">Exchange Rate (1 Unit = ? ${baseCode}) *</label>
            <input id="c-rate" type="number" step="any" min="0.0001" class="input-field" value="${isBase ? 1 : (cur.rate || '')}" ${isBase ? 'readonly' : ''} required>
          </div>
          <div class="flex justify-end gap-2 pt-2 border-t">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">Cancel</button>
            <button type="submit" class="btn-primary">${isEdit ? 'Update Currency' : 'Add Currency'}</button>
          </div>
        </form>
      `, 'sm');

      document.getElementById('f-cur').onsubmit = async (e) => {
        e.preventDefault();
        const code = document.getElementById('c-code').value.trim().toUpperCase();
        const symbol = document.getElementById('c-sym').value.trim() || code;
        const rate = isBase ? 1 : Number(document.getElementById('c-rate').value || 0);
        if (!code || rate <= 0) return Utils.toast('Enter valid code and exchange rate', 'error');

        s.currencies = s.currencies || [];
        const dupIdx = s.currencies.findIndex((x, i) => String(x.code).toUpperCase() === code && i !== editIdx);
        if (dupIdx >= 0) return Utils.toast(`Currency ${code} already exists`, 'error');

        if (isEdit) s.currencies[editIdx] = { code, symbol, rate };
        else s.currencies.push({ code, symbol, rate });

        await DB.save('settings', s);
        await Audit.log(isEdit ? 'CURRENCY_UPDATED' : 'CURRENCY_ADDED', 'settings', `${code} (${symbol}) = ${rate}`);
        Utils.closeModal();
        await (window.ERP.reloadHeader || window.ERP.refreshHeader)?.();
        Utils.toast(`Currency ${code} saved!`);
        renderSettings(container, 'backup');
      };
    };

    document.getElementById('btn-add-cur').onclick = () => openCurrencyModal(-1);
    panel.querySelectorAll('[data-ed-cur]').forEach(b => b.onclick = () => openCurrencyModal(Number(b.dataset.edCur)));
    panel.querySelectorAll('[data-base-cur]').forEach(b => b.onclick = async () => {
      const idx = Number(b.dataset.baseCur);
      const target = s.currencies[idx];
      if (!target || !confirm(`Set ${target.code} as the Base Currency?`)) return;
      s.baseCurrency = target.code;
      target.rate = 1;
      await DB.save('settings', s);
      await (window.ERP.reloadHeader || window.ERP.refreshHeader)?.();
      Utils.toast(`${target.code} is now the Base Currency!`);
      renderSettings(container, 'backup');
    });
    panel.querySelectorAll('[data-rm-cur]').forEach(b => b.onclick = async () => {
      const idx = Number(b.dataset.rmCur);
      const target = s.currencies[idx];
      if (!target) return;
      if ((s.currencies || []).length <= 1) return Utils.toast('At least one currency must remain', 'error');
      const isBase = String(target.code).toUpperCase() === baseCode;
      if (!confirm(isBase
        ? `Delete Base Currency ${target.code}? The next remaining currency will become the new Base Currency.`
        : `Delete currency ${target.code}?`)) return;
      s.currencies.splice(idx, 1);
      if (isBase && s.currencies[0]) {
        s.baseCurrency = s.currencies[0].code;
        s.currencies[0].rate = 1;
      }
      await DB.save('settings', s);
      await Audit.log('CURRENCY_DELETED', 'settings', `Deleted ${target.code}`);
      await (window.ERP.reloadHeader || window.ERP.refreshHeader)?.();
      Utils.toast(`Deleted currency ${target.code}`);
      renderSettings(container, 'backup');
    });

    document.getElementById('btn-bk-exp').onclick = () => BackupTool.exportAllJSON();
    document.getElementById('inp-bk-res').onchange = (e) => BackupTool.importAllJSON(e.target.files[0], () => window.location.reload());
    document.getElementById('btn-save-ttl').onclick = () => {
      const mins = Math.max(0, Number(document.getElementById('inp-cache-ttl').value || 0));
      DB.setCacheTtlMinutes?.(mins);
      Utils.toast(`Cache TTL updated to ${mins} minute(s)`);
    };
    document.getElementById('btn-clr-cache').onclick = async () => {
      await DB.clearCache();
      Utils.toast('Local & IndexedDB cache cleared — next view fetches fresh data');
      renderSettings(container, 'backup');
    };

    document.getElementById('btn-purge-demo').onclick = async () => {
      const ans = prompt('Demo data အားလုံးကို အပြီးဖျက်ရန် DELETE ဟု စာလုံးအကြီးဖြင့် ရိုက်ထည့်ပါ:');
      if (ans !== 'DELETE') return Utils.toast('Cancelled', 'info');
      const btn = document.getElementById('btn-purge-demo');
      btn.disabled = true;
      btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin mr-1.5"></i>Deleting...';
      try {
        let count = 0;
        for (const col of DEMO_COLLECTIONS) {
          const rows = await DB.getAll(col).catch(() => []);
          for (const row of rows) {
            if (row?.id) { await DB.remove(col, row.id).catch(() => {}); count++; }
          }
        }
        localStorage.setItem('erp_demo_seeded', 'disabled');
        await DB.clearCache?.();
        Utils.toast(`Deleted ${count} demo record(s)! Reloading...`);
        setTimeout(() => window.location.reload(), 900);
      } catch (err) {
        Utils.toast('Delete failed: ' + err.message, 'error');
        btn.disabled = false;
        btn.innerHTML = '<i class="fa-solid fa-trash-can mr-1.5"></i>Delete All Demo Data';
      }
    };
  }

  Utils.enableTableSort?.(panel);
}

function renderSimpleCrud(panel, { title, col, list, tab, container, columns, rowFn, fields }) {
  panel.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <h3 class="font-bold text-sm">${title}</h3>
      <div class="flex gap-2">
        <button id="sc-add" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add</button>
        <button id="sc-exp" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="sc-imp" accept=".xlsx,.csv" class="hidden"></label>
      </div>
    </div>
    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600"><tr>${columns.map(c => `<th class="p-3">${c}</th>`).join('')}<th class="p-3 text-right">Actions</th></tr></thead>
        <tbody class="divide-y">
          ${list.map(x => `<tr class="hover:bg-slate-50">${rowFn(x)}<td class="p-3 text-right space-x-2 whitespace-nowrap"><button data-sc-ed="${x.id}" class="text-blue-600 font-semibold">Edit</button><button data-sc-dl="${x.id}" class="text-rose-600">Delete</button></td></tr>`).join('')}
        </tbody>
      </table>
    </div>`;

  const openForm = (existing = null) => {
    Utils.openModal(existing ? `Edit ${title}` : `Add ${title}`, `
      <form id="sc-form" class="space-y-3">
        ${fields.map(f => `
          <div><label class="text-xs font-semibold">${f.label}</label>
            ${f.type === 'textarea'
              ? `<textarea id="scf-${f.id}" rows="3" class="input-field" ${f.req ? 'required' : ''}>${existing ? (existing[f.id] ?? '') : (f.def ?? '')}</textarea>`
              : `<input id="scf-${f.id}" type="${f.type || 'text'}" step="any" class="input-field" value="${existing ? (existing[f.id] ?? '') : (f.def ?? '')}" ${f.req ? 'required' : ''}>`}
          </div>`).join('')}
        <button type="submit" class="btn-primary w-full justify-center">Save</button>
      </form>`, 'md');
    document.getElementById('sc-form').onsubmit = async (e) => {
      e.preventDefault();
      const obj = { ...(existing || { active: true }) };
      fields.forEach(f => {
        const v = document.getElementById(`scf-${f.id}`).value;
        obj[f.id] = f.type === 'number' ? Number(v) : v.trim();
      });
      if (col === 'promotions') {
        if (obj.code) obj.code = obj.code.toUpperCase();
        obj.pointsMultiplier = Math.max(1, Number(obj.pointsMultiplier || 1));
        obj.bonusPoints = Math.max(0, Math.round(Number(obj.bonusPoints || 0)));
        obj.autoApplyPoints = true;
      }
      await DB.save(col, obj);
      await Audit.log('SETUP_SAVED', 'settings', `Saved ${col}: ${obj.name || obj.code}`);
      Utils.closeModal(); renderSettings(container, tab);
    };
  };

  document.getElementById('sc-add').onclick = () => openForm();
  document.getElementById('sc-exp').onclick = () => ExcelTool.exportJSON(list, `${col}.xlsx`, col);
  document.getElementById('sc-imp').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) await DB.save(col, { active: true, ...r });
    renderSettings(container, tab);
  });
  panel.querySelectorAll('[data-sc-ed]').forEach(b => b.onclick = () => openForm(list.find(x => x.id === b.dataset.scEd)));
  panel.querySelectorAll('[data-sc-dl]').forEach(b => b.onclick = async () => { if (confirm('Delete this record?')) { await DB.remove(col, b.dataset.scDl); renderSettings(container, tab); } });
}

export const renderCompanySettings = (c) => renderSettings(c, 'company');
export const renderDocNumberSettings = (c) => renderSettings(c, 'doc_numbers');
export const renderUsersTab = (c) => renderSettings(c, 'users');
export const renderTelegramSettings = (c) => renderSettings(c, 'telegram');
export const renderCategoriesSettings = (c) => renderSettings(c, 'categories');
export const renderExpenseCategories = (c) => renderSettings(c, 'exp_cats');
export const renderPaymentMethods = (c) => renderSettings(c, 'payments');
export const renderTaxTiers = (c) => renderSettings(c, 'tax');
export const renderPaymentTerms = (c) => renderSettings(c, 'terms');
export const renderPriceTiers = (c) => renderSettings(c, 'tiers');
export const renderLoyaltySettings = (c) => renderSettings(c, 'loyalty');
export const renderWarehouses = (c) => renderSettings(c, 'warehouses');
export const renderPromotions = (c) => renderSettings(c, 'promotions');
export const renderPrintSettings = (c) => renderSettings(c, 'print');
export const renderActivityLog = (c) => renderSettings(c, 'activity');
export const renderBackupAudit = (c) => renderSettings(c, 'backup');
// === END OF settings.js ===
