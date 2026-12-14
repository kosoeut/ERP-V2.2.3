import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;

async function launchScanInto(onCode) {
  try {
    const mod = await import('../core/scanner.js');
    const sc = mod.Scanner || mod.default;
    if (sc?.open) return sc.open(onCode);
    if (sc?.scan) return sc.scan(onCode);
    if (sc?.start) return sc.start(onCode);
    Utils.toast('Scanner module not configured', 'error');
  } catch (err) {
    Utils.toast('Scanner error: ' + err.message, 'error');
  }
}

function findProductByCode(products, code) {
  const q = String(code || '').trim().toLowerCase();
  if (!q) return null;
  return products.find(p =>
    String(p.barcode || '').trim().toLowerCase() === q ||
    String(p.sku || '').trim().toLowerCase() === q ||
    String(p.name || '').trim().toLowerCase() === q
  ) || null;
}

export async function renderConsignmentIn(container) {
  return renderConsignmentView(container, 'IN');
}

export async function renderConsignmentOut(container) {
  return renderConsignmentView(container, 'OUT');
}

export const renderConsignment = renderConsignmentView;

async function renderConsignmentView(container, mode = 'IN') {
  const isIn = mode === 'IN'; // IN = Vendor consigned to us | OUT = We consigned to Dealer/Customer
  const [allCons, suppliers, customers, products, allWarehouses, payMethods, settingsList] = await Promise.all([
    DB.getAll('consignments'), DB.getAll('suppliers'), DB.getAll('customers'),
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('paymentMethods'), DB.getAll('settings')
  ]);
  const warehouses = BranchGuard.filterWarehouses ? BranchGuard.filterWarehouses(allWarehouses) : allWarehouses;
  const scopedCons = BranchGuard.filterRecords ? BranchGuard.filterRecords(allCons) : allCons;
  const settings = settingsList[0] || {};
  const parties = isIn ? suppliers : customers;
  const list = scopedCons.filter(c => c.mode === mode);

  const openCount = list.filter(c => c.status !== 'Closed').length;
  const totalConsignedVal = list.reduce((s, c) => s + Number(c.totalValue || 0), 0);
  const totalSettled = list.reduce((s, c) => s + Number(c.settledAmount || 0), 0);
  const remValue = list.reduce((s, c) => s + (c.items || []).reduce((a, i) => a + (Math.max(0, Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0)) * Number(i.unitPrice || 0)), 0), 0);

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Active ${isIn ? 'Vendor' : 'Dealer'} Consignments</p><p class="text-xl font-bold text-blue-600">${openCount} <span class="text-xs text-slate-400">/ ${list.length}</span></p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Consigned Value</p><p class="text-xl font-bold text-slate-800">${Utils.formatMoney(totalConsignedVal)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Remaining Unsold Value</p><p class="text-xl font-bold text-amber-600">${Utils.formatMoney(remValue)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Settled (${isIn ? 'Paid' : 'Collected'})</p><p class="text-xl font-bold text-emerald-600">${Utils.formatMoney(totalSettled)}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-con" class="btn-primary"><i class="fa-solid fa-plus"></i> New Consignment ${isIn ? 'In (Receive)' : 'Out (Dispatch)'}</button>
        <button id="btn-exp-con" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-con" accept=".xlsx,.csv" class="hidden"></label>
      </div>
      <div class="flex flex-wrap gap-2">
        <select id="con-status-flt" class="input-field w-32 text-xs">
          <option value="">All Status</option>
          <option value="Open">Open</option>
          <option value="Partial">Partial</option>
          <option value="Closed">Closed</option>
        </select>
        <input id="con-search" class="input-field w-48 text-xs" placeholder="Search Ref, Party, WH..." />
      </div>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Consignment No (Click for 360° Status)</th><th class="p-3">Date / Due</th>
            <th class="p-3">${isIn ? 'Vendor / Supplier' : 'Dealer / Customer'}</th><th class="p-3">Warehouse</th>
            <th class="p-3">Progress (Sold / Ret / Rem)</th><th class="p-3 text-right">Settled / Value</th>
            <th class="p-3">Status</th><th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="con-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const syncStock = async (whId, items, deltaSign) => {
    const allP = await DB.getAll('products');
    for (const i of (items || [])) {
      const qty = Number(i.qty || 0);
      if (qty <= 0) continue;
      const p = allP.find(x => x.id === i.productId);
      if (p && whId) {
        p.stock = p.stock || {};
        p.stock[whId] = Number(p.stock[whId] || 0) + (deltaSign * qty);
        await DB.save('products', p);
      }
    }
  };

  const reverseConsignmentStockAndFifo = async (c) => {
    const remItems = (c.items || []).map(i => ({
      productId: i.productId,
      qty: Math.max(0, Number(i.qty || 0) - Number(i.returnedQty || 0))
    })).filter(x => x.qty > 0);
    await syncStock(c.warehouseId, remItems, isIn ? -1 : 1);
    if (isIn) await FIFO.removeByRef(c.consNo);
    else await FIFO.reverseConsumption(c.fifoBreakdown || []);
  };

  const openInspector = (c) => {
    const totQty = (c.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
    const soldQty = (c.items || []).reduce((a, i) => a + Number(i.soldQty || 0), 0);
    const retQty = (c.items || []).reduce((a, i) => a + Number(i.returnedQty || 0), 0);
    const remQty = Math.max(0, totQty - soldQty - retQty);

    Utils.openModal(`360° Consignment ${isIn ? 'IN' : 'OUT'} — ${c.consNo}`, `
      <div class="space-y-4 text-xs">
        <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
          <div class="p-3 rounded-xl bg-blue-50 border border-blue-200"><div class="text-slate-500">Consigned Qty</div><div class="text-lg font-extrabold text-blue-700">${totQty}</div></div>
          <div class="p-3 rounded-xl bg-emerald-50 border border-emerald-200"><div class="text-slate-500">Sold &amp; Settled</div><div class="text-lg font-extrabold text-emerald-700">${soldQty} (${Utils.formatMoney(c.settledAmount || 0)})</div></div>
          <div class="p-3 rounded-xl bg-slate-50 border"><div class="text-slate-500">Returned Unsold</div><div class="text-lg font-extrabold text-slate-700">${retQty}</div></div>
          <div class="p-3 rounded-xl bg-amber-50 border border-amber-200"><div class="text-slate-500">Remaining Open</div><div class="text-lg font-extrabold text-amber-700">${remQty}</div></div>
        </div>

        <div class="p-3 bg-slate-50 rounded-xl border flex flex-wrap justify-between gap-2">
          <div><strong class="text-sm">${c.partyName}</strong><div class="text-slate-500">Warehouse: ${c.warehouseName} | Commission: ${c.commissionPct || 0}%</div></div>
          <div class="text-right"><div>Date: ${c.date} • Settlement Due: ${c.dueDate || '-'}</div><span class="badge ${c.status === 'Closed' ? 'bg-emerald-100 text-emerald-700' : c.status === 'Partial' ? 'bg-amber-100 text-amber-700' : 'bg-blue-100 text-blue-700'} mt-1">${c.status}</span></div>
        </div>

        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2 text-right">Consigned</th><th class="p-2 text-right">Sold</th><th class="p-2 text-right">Returned</th><th class="p-2 text-right">Remaining</th><th class="p-2 text-right">Unit Rate</th></tr></thead>
            <tbody class="divide-y">
              ${(c.items || []).map(i => {
                const rem = Math.max(0, Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0));
                return `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right">${i.qty}</td><td class="p-2 text-right text-emerald-700 font-bold">${i.soldQty || 0}</td><td class="p-2 text-right text-slate-500">${i.returnedQty || 0}</td><td class="p-2 text-right font-bold text-amber-700">${rem}</td><td class="p-2 text-right">${Utils.formatMoney(i.unitPrice)}</td></tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>

        ${(c.settlements || []).length ? `
          <div class="card p-3"><div class="font-bold mb-1">Settlement &amp; Return Log</div>
            ${c.settlements.map(st => `<div class="py-1 border-b last:border-0 flex justify-between gap-2"><span><span class="badge bg-slate-100 mr-1">${st.type}</span>${st.date} — ${st.note}</span><strong class="whitespace-nowrap">${st.amount ? Utils.formatMoney(st.amount) : ''}</strong></div>`).join('')}
          </div>` : ''}

        ${c.note ? `<div class="p-3 bg-slate-50 rounded-xl border"><strong>Agreement / Remarks:</strong><br/>${Utils.nl2br(c.note)}</div>` : ''}

        <div class="flex flex-wrap justify-end gap-2 pt-2 border-t">
          ${remQty > 0 ? `
            <button id="insp-con-settle" class="btn-primary text-xs"><i class="fa-solid fa-hand-holding-dollar"></i> Record Sold &amp; Settle</button>
            <button id="insp-con-ret" class="btn-secondary text-xs"><i class="fa-solid fa-rotate-left text-amber-600"></i> Return Unsold</button>` : ''}
          ${canMod() ? `<button id="insp-con-ed" class="btn-secondary text-xs text-blue-700"><i class="fa-solid fa-pen"></i> Edit</button>` : ''}
          <button id="insp-con-pr" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Print Note</button>
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary text-xs">${i18n.t('cancel')}</button>
        </div>
      </div>`, 'xl');

    if (remQty > 0) {
      document.getElementById('insp-con-settle').onclick = () => { Utils.closeModal(); openSettleOrReturnModal(c, 'SETTLE'); };
      document.getElementById('insp-con-ret').onclick = () => { Utils.closeModal(); openSettleOrReturnModal(c, 'RETURN'); };
    }
    if (canMod()) {
      document.getElementById('insp-con-ed').onclick = () => { Utils.closeModal(); openConModal(c); };
    }
    document.getElementById('insp-con-pr').onclick = () => printConsignment(c, settings);
  };

  const openSettleOrReturnModal = (c, actionType) => {
    const isSettle = actionType === 'SETTLE';
    const activeMethods = payMethods.filter(m => m.active !== false && String(m.type || '').toLowerCase() !== 'credit');
    const methodOpts = (activeMethods.length ? activeMethods.map(m => m.name) : ['Cash', 'KBZ Pay', 'Bank'])
      .map(name => `<option value="${name}">${name}</option>`).join('');

    Utils.openModal(`${isSettle ? 'Record Consignment Sales & Settlement' : 'Return Unsold Consignment Stock'} — ${c.consNo}`, `
      <form id="f-con-act" class="space-y-3" novalidate>
        <div class="flex flex-wrap justify-between items-end gap-2">
          <div>
            <label class="text-xs font-semibold block">${isSettle ? 'Settlement Date' : 'Return Date'}</label>
            <input id="ca-date" type="date" class="input-field text-xs w-40" value="${Utils.today()}">
          </div>
          <button type="button" id="ca-scan-btn" class="btn-secondary text-xs py-1.5 text-blue-700 border-blue-200 bg-blue-50/70">
            <i class="fa-solid fa-barcode mr-1"></i> Scan to ${isSettle ? 'Settle' : 'Return'} (+1)
          </button>
        </div>
        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2 text-right">Remaining Qty</th><th class="p-2 text-right">Unit Rate</th><th class="p-2 w-28 text-center">${isSettle ? 'Sold Qty' : 'Return Qty'}</th></tr></thead>
            <tbody class="divide-y">
              ${(c.items || []).map((i, idx) => {
                const rem = Math.max(0, Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0));
                return `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right font-bold">${rem}</td><td class="p-2 text-right">${Utils.formatMoney(i.unitPrice)}</td><td class="p-2"><input type="number" min="0" max="${rem}" step="any" value="0" data-ca="${idx}" class="input-field text-xs py-1 text-center" ${rem === 0 ? 'disabled' : ''}></td></tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>
        ${isSettle ? `
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div><label class="text-xs font-semibold">Settlement Method</label><select id="ca-pm" class="input-field text-xs">${methodOpts}</select></div>
            <div class="flex items-end justify-end text-sm font-bold">Net Settlement (After ${c.commissionPct || 0}% Comm): <span id="ca-net" class="text-emerald-600 ml-1">0</span></div>
          </div>` : ''}
        <div><label class="text-xs font-semibold">Remarks (Paragraph)</label><textarea id="ca-note" rows="2" class="input-field text-xs"></textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" id="btn-ca-submit" class="btn-primary">Confirm ${isSettle ? 'Settlement' : 'Return'}</button>
        </div>
      </form>`, 'lg');

    const calcNet = () => {
      let gross = 0;
      document.querySelectorAll('[data-ca]').forEach(el => {
        const i = c.items[el.dataset.ca];
        const max = Number(el.max || 0);
        const val = Math.min(max, Math.max(0, Number(el.value || 0)));
        gross += val * Number(i.unitPrice || 0);
      });
      const net = Math.round(gross * (1 - (Number(c.commissionPct || 0) / 100)));
      const elNet = document.getElementById('ca-net');
      if (elNet) elNet.textContent = Utils.formatMoney(net);
      return { gross, net };
    };
    document.querySelectorAll('[data-ca]').forEach(el => el.oninput = calcNet);

    document.getElementById('ca-scan-btn').onclick = () => launchScanInto((code) => {
      const hit = findProductByCode(products, code);
      const matchIdx = (c.items || []).findIndex(it =>
        (hit && it.productId === hit.id) ||
        String(it.name || '').toLowerCase() === String(code || '').trim().toLowerCase()
      );
      if (matchIdx < 0) return Utils.toast(`Item not in ${c.consNo}: ${code}`, 'error');
      const inp = document.querySelector(`[data-ca="${matchIdx}"]`);
      if (!inp || inp.disabled) return Utils.toast(`${c.items[matchIdx].name} has 0 remaining qty`, 'info');
      const max = Number(inp.max || 0);
      const next = Math.min(max, Number(inp.value || 0) + 1);
      inp.value = next;
      calcNet();
      Utils.toast(`${c.items[matchIdx].name}: Qty = ${next} / ${max}`);
    });

    document.getElementById('f-con-act').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('btn-ca-submit');
      try {
        const moved = [];
        for (const el of document.querySelectorAll('[data-ca]')) {
          const idx = Number(el.dataset.ca);
          const q = Number(el.value || 0);
          const max = Number(el.max || 0);
          if (q > max) return Utils.toast(`Cannot exceed remaining qty (${max}) for ${c.items[idx]?.name}`, 'error');
          if (q > 0) moved.push({ idx, qty: q, item: c.items[idx] });
        }
        if (!moved.length) return Utils.toast('Enter quantity for at least one item', 'error');

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Saving...`;

        const actDate = document.getElementById('ca-date').value || Utils.today();
        const { net } = calcNet();
        const note = document.getElementById('ca-note').value.trim();
        c.settlements = c.settlements || [];

        if (isSettle) {
          const method = document.getElementById('ca-pm').value;
          moved.forEach(m => { c.items[m.idx].soldQty = Number(c.items[m.idx].soldQty || 0) + m.qty; });
          c.settledAmount = Number(c.settledAmount || 0) + net;
          c.settlements.push({ date: actDate, type: 'SETTLE', amount: net, note: `${moved.reduce((a, b) => a + b.qty, 0)} units via ${method}. ${note}` });
          await DB.save('payments', {
            date: actDate, refNo: c.consNo, partyName: `${c.partyName} (Consignment ${mode})`,
            direction: isIn ? 'OUT' : 'IN', method, amount: net, note
          });
        } else {
          for (const m of moved) {
            c.items[m.idx].returnedQty = Number(c.items[m.idx].returnedQty || 0) + m.qty;
            await syncStock(c.warehouseId, [{ productId: m.item.productId, qty: m.qty }], isIn ? -1 : 1);
            if (isIn) await FIFO.consume({ productId: m.item.productId, warehouseId: c.warehouseId, qty: m.qty, fallbackCost: m.item.unitPrice });
            else await FIFO.addLayer({ productId: m.item.productId, warehouseId: c.warehouseId, qty: m.qty, unitCost: m.item.cost || m.item.unitPrice, date: actDate, refNo: `${c.consNo}-RET`, source: 'CONSIGN_RET' });
          }
          c.settlements.push({ date: actDate, type: 'RETURN', amount: 0, note: `Returned ${moved.reduce((a, b) => a + b.qty, 0)} unsold units. ${note}` });
        }

        const stillOpen = c.items.some(i => (Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0)) > 0);
        c.status = stillOpen ? 'Partial' : 'Closed';
        await DB.save('consignments', c);
        await Audit.log(`CONSIGN_${actionType}`, 'consignment', `${c.consNo} (${c.status})`);
        Utils.closeModal(); Utils.toast(`${c.consNo} updated!`); renderConsignmentView(container, mode);
      } catch (err) {
        btn.disabled = false;
        btn.innerHTML = `Confirm ${isSettle ? 'Settlement' : 'Return'}`;
        Utils.toast(`Action failed: ${err.message}`, 'error');
      }
    };
  };

  const openConModal = (existing = null) => {
    const hasActivity = existing && ((existing.settlements || []).length > 0 || (existing.items || []).some(i => Number(i.soldQty || 0) > 0 || Number(i.returnedQty || 0) > 0));
    const defWh = BranchGuard.getDefaultWarehouseId ? BranchGuard.getDefaultWarehouseId(allWarehouses) : (warehouses[0]?.id || '');
    const c = existing || {
      date: Utils.today(), dueDate: Utils.addDays(Utils.today(), 30),
      partyId: parties[0]?.id || '', warehouseId: defWh, commissionPct: 10, note: '',
      items: products[0] ? [{ productId: products[0].id, qty: 5, unitPrice: isIn ? (products[0].cost || 0) : (products[0].price || 0) }] : []
    };
    const lines = JSON.parse(JSON.stringify((c.items || []).map(i => ({
      productId: i.productId,
      qty: Number(i.qty || 1),
      unitPrice: Number(i.unitPrice || 0)
    }))));

    Utils.openModal(existing ? `Edit Consignment ${mode} — ${c.consNo}` : `New Consignment ${isIn ? 'In (From Vendor)' : 'Out (To Dealer / Customer)'}`, `
      <form id="f-con" class="space-y-3" novalidate>
        ${hasActivity ? `<div class="p-2.5 rounded-lg bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold"><i class="fa-solid fa-circle-info mr-1"></i>This consignment already has settlements/returns. Only Due Date, Commission %, and Remarks can be edited.</div>` : ''}
        <div class="grid grid-cols-2 md:grid-cols-4 gap-3">
          <div><label class="text-xs font-semibold">Date</label><input id="cn-date" type="date" class="input-field text-xs" value="${c.date}" ${hasActivity ? 'disabled' : ''}></div>
          <div><label class="text-xs font-semibold">Settlement Due Date</label><input id="cn-due" type="date" class="input-field text-xs" value="${c.dueDate || Utils.addDays(c.date, 30)}"></div>
          <div><label class="text-xs font-semibold">${isIn ? 'Vendor / Supplier' : 'Dealer / Customer'}</label><select id="cn-party" class="input-field text-xs" ${hasActivity ? 'disabled' : ''}>${parties.map(p => `<option value="${p.id}" ${p.id === c.partyId ? 'selected' : ''}>${p.name}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">Warehouse</label><select id="cn-wh" class="input-field text-xs" ${hasActivity ? 'disabled' : ''}>${warehouses.map(w => `<option value="${w.id}" ${w.id === c.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>
        <div class="flex flex-wrap justify-between items-center gap-2 pt-1">
          <span class="text-xs font-bold">Consignment Items</span>
          ${!hasActivity ? `
            <div class="flex gap-1.5">
              <button type="button" id="cn-scan" class="btn-secondary text-xs py-1 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-barcode"></i> Scan Product</button>
              <button type="button" id="cn-add" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Item</button>
            </div>` : ''}
        </div>
        <div class="border rounded-xl overflow-x-auto max-h-56">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2 min-w-[220px]">Product</th><th class="p-2 w-24 text-center">Qty</th><th class="p-2 w-32 text-right">Agreed Unit Price</th><th class="p-2 text-right">Value</th><th class="p-2 w-8"></th></tr></thead>
            <tbody id="cn-lines" class="divide-y"></tbody>
          </table>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Commission / Margin % (Deducted on Settlement)</label><input id="cn-comm" type="number" min="0" max="100" step="0.5" value="${c.commissionPct ?? 10}" class="input-field text-xs"></div>
          <div class="flex items-end justify-end font-extrabold text-sm text-blue-700">Total Consigned Value: <span id="cn-tot" class="ml-1">0</span></div>
        </div>
        <div><label class="text-xs font-semibold">Consignment Terms &amp; Remarks (Paragraph)</label><textarea id="cn-note" rows="2" class="input-field text-xs">${c.note || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" id="btn-cn-submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> ${existing ? 'Update Consignment' : 'Confirm Consignment'}</button>
        </div>
      </form>`, 'xl');

    const updateTotalsOnly = () => {
      let tot = 0;
      lines.forEach((l, idx) => {
        const val = Number(l.qty || 0) * Number(l.unitPrice || 0);
        tot += val;
        const cell = document.getElementById(`cn-lt-${idx}`);
        if (cell) cell.textContent = Utils.formatMoney(val);
      });
      document.getElementById('cn-tot').textContent = Utils.formatMoney(tot);
      return tot;
    };

    const drawLines = () => {
      const tbody = document.getElementById('cn-lines');
      tbody.innerHTML = !lines.length
        ? `<tr><td colspan="5" class="p-4 text-center text-slate-400">Click "+ Add Item" or "Scan Product".</td></tr>`
        : lines.map((l, idx) => `<tr>
            <td class="p-1.5"><select data-cp="${idx}" class="input-field text-xs py-1" ${hasActivity ? 'disabled' : ''}>${products.map(p => `<option value="${p.id}" ${p.id === l.productId ? 'selected' : ''}>${p.name} (${p.sku})</option>`).join('')}</select></td>
            <td class="p-1.5"><input type="number" min="1" step="any" data-cq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}" ${hasActivity ? 'disabled' : ''}></td>
            <td class="p-1.5"><input type="number" min="0" step="any" data-cpr="${idx}" class="input-field text-xs py-1 text-right" value="${l.unitPrice}" ${hasActivity ? 'disabled' : ''}></td>
            <td class="p-1.5 text-right font-bold" id="cn-lt-${idx}">0</td>
            <td class="p-1.5 text-center">${!hasActivity ? `<button type="button" data-crm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button>` : ''}</td>
          </tr>`).join('');

      if (!hasActivity) {
        tbody.querySelectorAll('[data-cp]').forEach(el => el.onchange = () => {
          const p = products.find(x => x.id === el.value);
          lines[el.dataset.cp] = { productId: p.id, qty: lines[el.dataset.cp].qty, unitPrice: isIn ? (p.cost || 0) : (p.price || 0) };
          drawLines();
        });
        tbody.querySelectorAll('[data-cq]').forEach(el => el.oninput = () => {
          lines[el.dataset.cq].qty = Math.max(0, Number(el.value) || 0);
          updateTotalsOnly();
        });
        tbody.querySelectorAll('[data-cpr]').forEach(el => el.oninput = () => {
          lines[el.dataset.cpr].unitPrice = Math.max(0, Number(el.value) || 0);
          updateTotalsOnly();
        });
        tbody.querySelectorAll('[data-crm]').forEach(el => el.onclick = () => {
          lines.splice(el.dataset.crm, 1);
          drawLines();
        });
      }
      updateTotalsOnly();
    };
    drawLines();

    if (!hasActivity) {
      document.getElementById('cn-add').onclick = () => {
        if (!products.length) return Utils.toast('Add products first', 'error');
        lines.push({ productId: products[0].id, qty: 1, unitPrice: isIn ? (products[0].cost || 0) : (products[0].price || 0) });
        drawLines();
      };
      document.getElementById('cn-scan').onclick = () => launchScanInto((code) => {
        const hit = findProductByCode(products, code);
        if (!hit) return Utils.toast(`Product not found for code: ${code}`, 'error');
        const ex = lines.find(l => l.productId === hit.id);
        if (ex) {
          ex.qty = Number(ex.qty || 0) + 1;
          Utils.toast(`+1 Qty: ${hit.name} (Total: ${ex.qty})`);
        } else {
          lines.push({ productId: hit.id, qty: 1, unitPrice: isIn ? (hit.cost || 0) : (hit.price || 0) });
          Utils.toast(`Added: ${hit.name}`);
        }
        drawLines();
      });
    }

    document.getElementById('f-con').onsubmit = async (e) => {
      e.preventDefault();
      const btn = document.getElementById('btn-cn-submit');
      try {
        if (existing && hasActivity) {
          btn.disabled = true;
          await DB.save('consignments', {
            ...existing,
            dueDate: document.getElementById('cn-due').value || existing.dueDate,
            commissionPct: Number(document.getElementById('cn-comm').value) || 0,
            note: document.getElementById('cn-note').value.trim()
          });
          await Audit.log(`CONSIGN_${mode}_UPDATED`, 'consignment', `${existing.consNo} (metadata)`);
          Utils.closeModal(); Utils.toast(`Consignment ${existing.consNo} updated!`);
          renderConsignmentView(container, mode);
          return;
        }

        const validLines = lines.filter(l => l.productId && Number(l.qty) > 0);
        if (!validLines.length) return Utils.toast('Add at least one item with Qty > 0', 'error');

        const wh = warehouses.find(w => w.id === document.getElementById('cn-wh').value);
        const party = parties.find(p => p.id === document.getElementById('cn-party').value);
        const date = document.getElementById('cn-date').value || Utils.today();
        if (!wh) return Utils.toast('Select a warehouse', 'error');

        if (!isIn) {
          const freshProds = await DB.getAll('products');
          for (const l of validLines) {
            const p = freshProds.find(x => x.id === l.productId);
            let avail = Number(p?.stock?.[wh.id] || 0);
            if (existing && existing.warehouseId === wh.id) {
              avail += (existing.items || []).filter(i => i.productId === l.productId).reduce((a, b) => a + Number(b.qty || 0), 0);
            }
            if (avail < Number(l.qty)) return Utils.toast(`Insufficient stock of ${p?.name} in ${wh.name} (Have ${avail})`, 'error');
          }
        }

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Saving...`;

        if (existing) await reverseConsignmentStockAndFifo(existing);

        const consNo = existing?.consNo || Utils.genDocNo(isIn ? 'CIN' : 'COUT');
        const enriched = validLines.map(l => {
          const p = products.find(x => x.id === l.productId);
          return { ...l, name: p?.name || '', cost: p?.cost || 0, soldQty: 0, returnedQty: 0 };
        });
        await syncStock(wh.id, enriched, isIn ? 1 : -1);

        const fifoBreakdown = [];
        for (const l of enriched) {
          if (isIn) await FIFO.addLayer({ productId: l.productId, warehouseId: wh.id, qty: l.qty, unitCost: l.unitPrice, date, refNo: consNo, source: 'CONSIGN_IN' });
          else { const fr = await FIFO.consume({ productId: l.productId, warehouseId: wh.id, qty: l.qty, fallbackCost: l.cost }); fifoBreakdown.push(...fr.breakdown); }
        }

        const totalValue = updateTotalsOnly();
        await DB.save('consignments', {
          ...(existing || {}),
          consNo, mode, date, dueDate: document.getElementById('cn-due').value || Utils.addDays(date, 30),
          partyId: party?.id || '', partyName: party?.name || '-',
          warehouseId: wh.id, warehouseName: wh.name,
          commissionPct: Number(document.getElementById('cn-comm').value) || 0,
          note: document.getElementById('cn-note').value.trim(),
          items: enriched, totalValue, settledAmount: existing?.settledAmount || 0, status: 'Open', settlements: existing?.settlements || [], fifoBreakdown
        });
        await Audit.log(existing ? `CONSIGN_${mode}_EDITED` : `CONSIGN_${mode}_CREATED`, 'consignment', `${consNo}: ${party?.name} (${totalValue})`);
        Utils.closeModal(); Utils.toast(`Consignment ${consNo} saved!`); renderConsignmentView(container, mode);
      } catch (err) {
        btn.disabled = false;
        btn.innerHTML = `<i class="fa-solid fa-floppy-disk"></i> ${existing ? 'Update Consignment' : 'Confirm Consignment'}`;
        Utils.toast(`Save failed: ${err.message}`, 'error');
      }
    };
  };

  const drawTable = () => {
    const q = document.getElementById('con-search').value.trim().toLowerCase();
    const stFlt = document.getElementById('con-status-flt').value;
    const filtered = list.filter(c =>
      (!stFlt || (c.status || 'Open') === stFlt) &&
      (!q || `${c.consNo} ${c.partyName} ${c.warehouseName}`.toLowerCase().includes(q))
    ).slice().reverse();

    const tbody = document.getElementById('con-tbody');
    tbody.innerHTML = !filtered.length ? `<tr><td colspan="8" class="p-8 text-center text-slate-400">No consignment ${mode} records yet.</td></tr>` :
      filtered.map(c => {
        const totQ = (c.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
        const soldQ = (c.items || []).reduce((a, i) => a + Number(i.soldQty || 0), 0);
        const retQ = (c.items || []).reduce((a, i) => a + Number(i.returnedQty || 0), 0);
        const remQ = Math.max(0, totQ - soldQ - retQ);
        return `
          <tr class="clickable-row" data-insp-con="${c.id}">
            <td class="p-3 font-mono font-bold">${c.consNo}</td>
            <td class="p-3"><div>${c.date}</div><div class="text-[10px] text-slate-400">Due: ${c.dueDate || '-'}</div></td>
            <td class="p-3 font-semibold">${c.partyName}</td>
            <td class="p-3">${c.warehouseName}</td>
            <td class="p-3"><span class="text-emerald-700 font-bold">${soldQ}</span> / <span class="text-slate-500">${retQ}</span> / <span class="text-amber-700 font-bold">${remQ} rem</span></td>
            <td class="p-3 text-right" data-sort="${c.totalValue}"><div class="font-bold text-emerald-700">${Utils.formatMoney(c.settledAmount || 0)}</div><div class="text-[10px] text-slate-400">of ${Utils.formatMoney(c.totalValue)}</div></td>
            <td class="p-3"><span class="badge ${c.status === 'Closed' ? 'bg-emerald-100 text-emerald-700' : c.status === 'Partial' ? 'bg-amber-100 text-amber-700' : 'bg-blue-100 text-blue-700'}">${c.status}</span></td>
            <td class="p-3 text-right whitespace-nowrap space-x-1">
              ${remQ > 0 ? `<button data-stl-con="${c.id}" class="px-2 py-1 bg-emerald-600 text-white rounded text-[11px]">Settle</button>` : ''}
              <button data-pr-con="${c.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
              ${canMod() ? `<button data-ed-con="${c.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-con="${c.id}" class="text-rose-600 px-1">Delete</button>` : ''}
            </td>
          </tr>`;
      }).join('');

    tbody.querySelectorAll('[data-insp-con]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openInspector(list.find(x => x.id === tr.dataset.inspCon)); });
    tbody.querySelectorAll('[data-stl-con]').forEach(b => b.onclick = () => openSettleOrReturnModal(list.find(x => x.id === b.dataset.stlCon), 'SETTLE'));
    tbody.querySelectorAll('[data-ed-con]').forEach(b => b.onclick = () => openConModal(list.find(x => x.id === b.dataset.edCon)));
    tbody.querySelectorAll('[data-pr-con]').forEach(b => b.onclick = () => printConsignment(list.find(x => x.id === b.dataset.prCon), settings));
    tbody.querySelectorAll('[data-dl-con]').forEach(b => b.onclick = async () => {
      const c = list.find(x => x.id === b.dataset.dlCon);
      if (!c || !confirm(`Delete Consignment ${c.consNo}, reverse stock/FIFO, and remove linked settlements?`)) return;
      await reverseConsignmentStockAndFifo(c);
      const pays = await DB.getAll('payments');
      for (const py of pays.filter(x => x.refNo === c.consNo)) await DB.remove('payments', py.id);
      await DB.remove('consignments', c.id);
      Utils.toast(`Deleted ${c.consNo}`);
      renderConsignmentView(container, mode);
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('con-search').oninput = drawTable;
  document.getElementById('con-status-flt').onchange = drawTable;
  document.getElementById('btn-new-con').onclick = () => openConModal(null);
  document.getElementById('btn-exp-con').onclick = () => {
    const flat = list.map(c => {
      const totQ = (c.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
      const soldQ = (c.items || []).reduce((a, i) => a + Number(i.soldQty || 0), 0);
      const retQ = (c.items || []).reduce((a, i) => a + Number(i.returnedQty || 0), 0);
      return {
        ConsNo: c.consNo, Mode: c.mode, Date: c.date, DueDate: c.dueDate || '',
        Party: c.partyName, Warehouse: c.warehouseName,
        Items: (c.items || []).map(i => `${i.name} x${i.qty}`).join('; '),
        TotalQty: totQ, SoldQty: soldQ, ReturnedQty: retQ, RemainingQty: Math.max(0, totQ - soldQ - retQ),
        CommissionPct: c.commissionPct || 0, TotalValue: c.totalValue || 0, SettledAmount: c.settledAmount || 0,
        Status: c.status || 'Open', Note: c.note || ''
      };
    });
    ExcelTool.exportJSON(flat, `Consignment_${mode}_${Utils.today()}.xlsx`, `Consignment_${mode}`);
  };
  document.getElementById('inp-imp-con').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const p = products.find(x => x.sku === r.SKU || x.name === r.ProductName || x.name === r.Product);
      const w = warehouses.find(x => x.name === r.Warehouse || x.code === r.Warehouse) || warehouses[0];
      const qty = Number(r.Qty) || 0, price = Number(r.UnitPrice) || (isIn ? p?.cost : p?.price) || 0;
      if (p && w && qty > 0) {
        const consNo = Utils.genDocNo(isIn ? 'CIN' : 'COUT');
        const dt = r.Date || Utils.today();
        await syncStock(w.id, [{ productId: p.id, qty }], isIn ? 1 : -1);
        let fifoBreakdown = [];
        if (isIn) await FIFO.addLayer({ productId: p.id, warehouseId: w.id, qty, unitCost: price, date: dt, refNo: consNo, source: 'CONSIGN_IN' });
        else { const fr = await FIFO.consume({ productId: p.id, warehouseId: w.id, qty, fallbackCost: p.cost || price }); fifoBreakdown = fr.breakdown; }
        await DB.save('consignments', {
          consNo, mode, date: dt, dueDate: r.DueDate || Utils.addDays(dt, 30),
          partyName: r.Party || 'Partner', warehouseId: w.id, warehouseName: w.name,
          commissionPct: Number(r.CommissionPct) || 0, note: r.Note || 'Excel Import',
          items: [{ productId: p.id, name: p.name, qty, unitPrice: price, cost: p.cost || 0, soldQty: 0, returnedQty: 0 }],
          totalValue: qty * price, settledAmount: 0, status: 'Open', settlements: [], fifoBreakdown
        });
      }
    }
    Utils.toast('Consignments imported!');
    renderConsignmentView(container, mode);
  });
  drawTable();
}

function printConsignment(c, settings) {
  if (!c) return;
  Utils.printDocument({
    title: c.mode === 'IN' ? 'CONSIGNMENT IN NOTE (VENDOR)' : 'CONSIGNMENT OUT NOTE (DEALER)',
    docNo: c.consNo, date: c.date, dueDate: c.dueDate, statusBadge: (c.status || 'OPEN').toUpperCase(),
    partyTitle: c.mode === 'IN' ? 'Consignor (Vendor)' : 'Consignee (Dealer)', partyName: c.partyName,
    partyMeta: `Warehouse: ${c.warehouseName} | Commission: ${c.commissionPct || 0}%${c.note ? '<br/>' + Utils.nl2br(c.note) : ''}`,
    bodyHTML: `<table><thead><tr><th>Item</th><th style="text-align:right;">Consigned</th><th style="text-align:right;">Sold</th><th style="text-align:right;">Returned</th><th style="text-align:right;">Remaining</th><th style="text-align:right;">Rate</th></tr></thead>
      <tbody>${(c.items || []).map(i => `<tr><td><strong>${i.name}</strong></td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${i.soldQty || 0}</td><td style="text-align:right;">${i.returnedQty || 0}</td><td style="text-align:right;font-weight:700;">${Math.max(0, i.qty - (i.soldQty || 0) - (i.returnedQty || 0))}</td><td style="text-align:right;">${Utils.formatMoney(i.unitPrice)}</td></tr>`).join('')}</tbody></table>`,
    totalsHTML: `<div>Total Consigned Value: <strong>${Utils.formatMoney(c.totalValue)}</strong></div><div style="font-size:14px;font-weight:800;color:#047857;">Settled To Date: ${Utils.formatMoney(c.settledAmount || 0)}</div>`,
    settings, forceA4: true
  });
}
// === END OF consignment.js ===