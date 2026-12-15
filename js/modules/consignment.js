import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { BranchGuard } from '../core/branch-guard.js';
import { WMSEngine } from '../core/wms-engine.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';
import { i18n } from '../core/i18n.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;

function runScan(onCode) {
  try {
    if (Scanner?.open) return Scanner.open(onCode);
    if (Scanner?.scan) return Scanner.scan(onCode);
    if (Scanner?.start) return Scanner.start(onCode);
    Utils.toast('Scanner module not configured', 'error');
  } catch (err) {
    Utils.toast('Scanner error: ' + err.message, 'error');
  }
}

function findProdByCode(products, code) {
  const q = String(code || '').trim().toLowerCase();
  if (!q) return null;
  return products.find(p =>
    String(p.barcode || '').trim().toLowerCase() === q ||
    String(p.sku || '').trim().toLowerCase() === q ||
    String(p.name || '').trim().toLowerCase() === q
  ) || null;
}

function calcConsignStats(items = []) {
  const sent = items.reduce((a, i) => a + Number(i.qty || 0), 0);
  const sold = items.reduce((a, i) => a + Number(i.soldQty || 0), 0);
  const returned = items.reduce((a, i) => a + Number(i.returnedQty || 0), 0);
  const remaining = Math.max(0, sent - sold - returned);
  const status = remaining <= 0 ? 'Closed' : (sold > 0 || returned > 0 ? 'Partial' : 'Open');
  return { sent, sold, returned, remaining, status };
}

export async function renderConsignment(container) {
  const [consignments, customers, products, allWarehouses, payMethods, settingsList] = await Promise.all([
    DB.getAll('consignments').catch(() => []),
    DB.getAll('customers').catch(() => []),
    DB.getAll('products').catch(() => []),
    DB.getAll('warehouses').catch(() => []),
    DB.getAll('paymentMethods').catch(() => []),
    DB.getAll('settings').catch(() => [])
  ]);

  const warehouses = BranchGuard.filterWarehouses(allWarehouses);
  const settings = settingsList[0] || {};
  const openCount = consignments.filter(c => calcConsignStats(c.items || []).remaining > 0).length;
  const totalOutQty = consignments.reduce((s, c) => s + calcConsignStats(c.items || []).remaining, 0);
  const totalOutVal = consignments.reduce((s, c) => s + (c.items || []).reduce((a, i) => a + Math.max(0, Number(i.qty || 0) - Number(i.soldQty || 0) - Number(i.returnedQty || 0)) * Number(i.price || 0), 0), 0);

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Consignments</p><p class="text-xl font-bold text-slate-800">${consignments.length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Active / Open</p><p class="text-xl font-bold text-indigo-600">${openCount}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Units Held by Partners</p><p class="text-xl font-bold text-amber-600">${totalOutQty.toLocaleString()}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Consigned Value (Retail)</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(totalOutVal)}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex gap-2">
        <button type="button" id="btn-new-csg" class="btn-primary text-xs"><i class="fa-solid fa-handshake"></i> New Consignment Out</button>
        <button type="button" id="btn-exp-csg" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel') || 'Export'}</button>
      </div>
      <div class="flex gap-2">
        <select id="csg-flt" class="input-field w-32 text-xs"><option value="">All Status</option><option value="Open">Open</option><option value="Partial">Partial</option><option value="Closed">Closed</option></select>
        <input id="csg-search" class="input-field w-48 text-xs" placeholder="Search Doc No, Partner..." />
      </div>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr><th class="p-3">Doc No / Date</th><th class="p-3">Partner / Customer</th><th class="p-3">Source WH</th><th class="p-3 text-right">Sent / Sold / Ret / Left</th><th class="p-3">Status</th><th class="p-3 text-right">Actions</th></tr>
        </thead>
        <tbody id="csg-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const openConsignModal = () => {
    const defWh = BranchGuard.getDefaultWarehouseId(allWarehouses) || warehouses[0]?.id || '';
    const lines = [{ productId: '', qty: 1, price: 0 }];
    let csgPickers = [];

    Utils.openModal('New Consignment Out', `
      <form id="f-csg" class="space-y-3 text-xs" novalidate>
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
          <div><label class="font-semibold block mb-0.5">Date</label><input id="csg-date" type="date" class="input-field" value="${Utils.today()}" /></div>
          <div><label class="font-semibold block mb-0.5">Consignee / Partner *</label><select id="csg-cust" class="input-field">${customers.map(c => `<option value="${c.id}">${c.name}</option>`).join('')}</select></div>
          <div><label class="font-semibold block mb-0.5">Source Warehouse *</label><select id="csg-wh" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === defWh ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>

        <div class="border border-slate-200 rounded-xl overflow-hidden bg-white">
          <div class="overflow-x-auto max-h-60">
            <table class="w-full text-xs text-left">
              <thead class="bg-slate-50 border-b text-slate-500 text-[11px]">
                <tr><th class="p-1.5 min-w-[230px]">Item (Type keyword to shortlist)</th><th class="p-1.5 text-right w-20">WH Stk</th><th class="p-1.5 text-center w-20">Qty</th><th class="p-1.5 text-right w-24">Agreed Price</th><th class="p-1.5 text-right w-24">Total</th><th class="p-1.5 w-8"></th></tr>
              </thead>
              <tbody id="csg-lines" class="divide-y divide-slate-100"></tbody>
            </table>
          </div>
          <div class="px-2.5 py-1.5 bg-slate-50 border-t flex gap-1.5">
            <button type="button" id="csg-add-ln" class="btn-primary text-[11px] py-1 px-2.5"><i class="fa-solid fa-plus"></i> Add Item</button>
            <button type="button" id="csg-scan-ln" class="btn-secondary text-[11px] py-1 px-2.5 text-blue-700 border-blue-200 bg-blue-50/70"><i class="fa-solid fa-qrcode"></i> Scan</button>
          </div>
        </div>

        <div><label class="font-semibold block mb-0.5">Agreement Terms / Remarks</label><input id="csg-note" class="input-field" placeholder="Commission %, return period, notes..." /></div>
        <div class="flex justify-between items-center pt-2 border-t">
          <div class="font-bold text-sm">Total Value: <span id="csg-tot" class="text-blue-700">0</span></div>
          <div class="flex gap-2">
            <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
            <button type="submit" class="btn-primary"><i class="fa-solid fa-check"></i> Issue Consignment</button>
          </div>
        </div>
      </form>`, 'xl');

    const updateTotal = () => {
      let sum = 0;
      lines.forEach((l, idx) => {
        const sub = l.productId ? (Number(l.qty || 0) * Number(l.price || 0)) : 0;
        sum += sub;
        const c = document.getElementById(`csg-lt-${idx}`);
        if (c) c.textContent = l.productId ? Utils.formatMoney(sub) : '-';
      });
      document.getElementById('csg-tot').textContent = Utils.formatMoney(sum);
    };

    const drawLines = () => {
      csgPickers.forEach(pk => pk?.destroy?.());
      csgPickers = [];
      const whId = document.getElementById('csg-wh').value;
      const tbody = document.getElementById('csg-lines');
      tbody.innerHTML = lines.map((l, idx) => {
        const p = l.productId ? products.find(x => x.id === l.productId) : null;
        const avail = p ? Number(p.stock?.[whId] || 0) : 0;
        return `
          <tr>
            <td class="p-1.5"><div id="csg-pp-${idx}"></div></td>
            <td class="p-1.5 text-right font-bold ${p && avail < Number(l.qty || 0) ? 'text-rose-600' : 'text-slate-600'}">${p ? avail : '-'}</td>
            <td class="p-1.5"><input type="number" min="1" step="any" data-cq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}" /></td>
            <td class="p-1.5"><input type="number" min="0" step="any" data-cp="${idx}" class="input-field text-xs py-1 text-right" value="${l.price || 0}" /></td>
            <td class="p-1.5 text-right font-bold" id="csg-lt-${idx}">-</td>
            <td class="p-1.5 text-center"><button type="button" data-crm="${idx}" class="text-rose-500 p-1"><i class="fa-solid fa-trash"></i></button></td>
          </tr>`;
      }).join('');

      lines.forEach((l, idx) => {
        const pk = Utils.mountProductPicker(document.getElementById(`csg-pp-${idx}`), {
          products, selectedId: l.productId || '', placeholder: 'Type SKU, Name, Barcode...',
          metaFn: (p) => `${p.sku || '-'} • OH: ${Number(p.stock?.[whId] || 0)} • ${Utils.formatMoney(p.price || 0)}`,
          onSelect: (p) => {
            lines[idx] = { productId: p?.id || '', qty: Math.max(1, Number(lines[idx].qty) || 1), price: Number(p?.price || 0) };
            drawLines();
          }
        });
        csgPickers.push(pk);
      });

      tbody.querySelectorAll('[data-cq]').forEach(el => el.oninput = () => { lines[el.dataset.cq].qty = Number(el.value) || 0; updateTotal(); });
      tbody.querySelectorAll('[data-cp]').forEach(el => el.oninput = () => { lines[el.dataset.cp].price = Number(el.value) || 0; updateTotal(); });
      tbody.querySelectorAll('[data-crm]').forEach(el => el.onclick = () => { lines.splice(Number(el.dataset.crm), 1); drawLines(); });
      updateTotal();
    };

    drawLines();
    document.getElementById('csg-wh').onchange = drawLines;
    document.getElementById('csg-add-ln').onclick = () => {
      lines.push({ productId: '', qty: 1, price: 0 });
      drawLines();
      csgPickers[csgPickers.length - 1]?.focus?.();
    };
    document.getElementById('csg-scan-ln').onclick = () => runScan((code) => {
      const hit = findProdByCode(products, code);
      if (!hit) return Utils.toast(`Code "${code}" not found`, 'error');
      const ex = lines.find(l => l.productId === hit.id);
      if (ex) ex.qty = Number(ex.qty || 0) + 1;
      else {
        const blankIdx = lines.findIndex(l => !l.productId);
        const nl = { productId: hit.id, qty: 1, price: Number(hit.price || 0) };
        if (blankIdx >= 0) lines[blankIdx] = nl; else lines.push(nl);
      }
      drawLines();
    });

    document.getElementById('f-csg').onsubmit = async (e) => {
      e.preventDefault();
      const valid = lines.filter(l => l.productId && Number(l.qty) > 0);
      if (!valid.length) return Utils.toast('Select at least one item', 'error');

      const whId = document.getElementById('csg-wh').value;
      const wh = warehouses.find(w => w.id === whId);
      const cust = customers.find(c => c.id === document.getElementById('csg-cust').value);
      const date = document.getElementById('csg-date').value || Utils.today();
      const note = document.getElementById('csg-note').value.trim();
      const freshProds = await DB.getAll('products');

      for (const l of valid) {
        const p = freshProds.find(x => x.id === l.productId);
        const have = Number(p?.stock?.[whId] || 0);
        if (have < Number(l.qty)) return Utils.toast(`Insufficient stock for ${p?.name} in ${wh?.name} (Have ${have})`, 'error');
      }

      const consignNo = Utils.genDocNo('CSG');
      const savedItems = [];
      for (const l of valid) {
        const p = freshProds.find(x => x.id === l.productId);
        const qty = Number(l.qty);
        const fRes = await FIFO.consume({ productId: p.id, warehouseId: whId, qty, fallbackCost: Number(p.cost || 0) });
        p.stock = p.stock || {};
        p.stock[whId] = Math.max(0, Number(p.stock[whId] || 0) - qty);
        await DB.save('products', p);
        await WMSEngine.logMovement({ type: 'OUT', date, warehouseId: whId, warehouseName: wh?.name || whId, product: p, qty, refType: 'CONSIGN', refDocNo: consignNo, note: `Consigned to ${cust?.name || 'Partner'}` });
        savedItems.push({ productId: p.id, sku: p.sku || '', name: p.name, qty, soldQty: 0, returnedQty: 0, price: Number(l.price || 0), cost: fRes.avgUnitCost || Number(p.cost || 0) });
      }

      await DB.save('consignments', {
        consignNo, date, customerId: cust?.id || '', customerName: cust?.name || 'Partner',
        warehouseId: whId, warehouseName: wh?.name || whId, items: savedItems, note, status: 'Open'
      });
      await Audit.log('CONSIGNMENT_OUT', 'consignment', `${consignNo} -> ${cust?.name}`);
      csgPickers.forEach(pk => pk?.destroy?.());
      Utils.closeModal();
      Utils.toast(`Consignment ${consignNo} issued!`);
      renderConsignment(container);
    };
  };

  const openSettleModal = (csg) => {
    if (!csg) return;
    Utils.openModal(`Settle / Return — ${csg.consignNo} (${csg.customerName})`, `
      <form id="f-csg-set" class="space-y-3 text-xs" novalidate>
        <div class="grid grid-cols-2 gap-2.5">
          <div><label class="font-semibold block mb-0.5">Settlement Date</label><input id="cs-date" type="date" class="input-field" value="${Utils.today()}" /></div>
          <div><label class="font-semibold block mb-0.5">Payment Method (for Sold Qty)</label><select id="cs-pm" class="input-field">${payMethods.filter(m => m.active !== false).map(m => `<option>${m.name}</option>`).join('')}</select></div>
        </div>
        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2 text-right">Left</th><th class="p-2 text-center w-24">Sold Now</th><th class="p-2 text-center w-24">Return Now</th></tr></thead>
            <tbody class="divide-y">
              ${(csg.items || []).map((it, idx) => {
                const left = Math.max(0, Number(it.qty || 0) - Number(it.soldQty || 0) - Number(it.returnedQty || 0));
                return `<tr class="${left === 0 ? 'opacity-45' : ''}"><td class="p-2 font-semibold">${it.name}</td><td class="p-2 text-right font-bold text-amber-700">${left}</td><td class="p-2"><input type="number" min="0" max="${left}" value="0" data-csold="${idx}" class="input-field text-xs py-1 text-center" ${left === 0 ? 'disabled' : ''} /></td><td class="p-2"><input type="number" min="0" max="${left}" value="0" data-cret="${idx}" class="input-field text-xs py-1 text-center" ${left === 0 ? 'disabled' : ''} /></td></tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>
        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Confirm Settlement / Return</button>
        </div>
      </form>`, 'lg');

    document.getElementById('f-csg-set').onsubmit = async (e) => {
      e.preventDefault();
      const date = document.getElementById('cs-date').value || Utils.today();
      const method = document.getElementById('cs-pm').value;
      const freshProds = await DB.getAll('products');
      let soldTotal = 0;
      let anyAction = false;

      for (let idx = 0; idx < (csg.items || []).length; idx++) {
        const it = csg.items[idx];
        const left = Math.max(0, Number(it.qty || 0) - Number(it.soldQty || 0) - Number(it.returnedQty || 0));
        const sNow = Math.max(0, Number(document.querySelector(`[data-csold="${idx}"]`)?.value || 0));
        const rNow = Math.max(0, Number(document.querySelector(`[data-cret="${idx}"]`)?.value || 0));
        if (sNow + rNow > left) return Utils.toast(`Sold + Return exceeds remaining (${left}) for ${it.name}`, 'error');
        if (sNow <= 0 && rNow <= 0) continue;

        anyAction = true;
        it.soldQty = Number(it.soldQty || 0) + sNow;
        it.returnedQty = Number(it.returnedQty || 0) + rNow;
        soldTotal += sNow * Number(it.price || 0);

        if (rNow > 0) {
          const p = freshProds.find(x => x.id === it.productId);
          if (p) {
            p.stock = p.stock || {};
            p.stock[csg.warehouseId] = Number(p.stock[csg.warehouseId] || 0) + rNow;
            await DB.save('products', p);
          }
          await FIFO.addLayer({ productId: it.productId, warehouseId: csg.warehouseId, qty: rNow, unitCost: Number(it.cost || 0), date, refNo: csg.consignNo, source: 'CONSIGN_RETURN' });
          await WMSEngine.logMovement({ type: 'IN', date, warehouseId: csg.warehouseId, warehouseName: csg.warehouseName, product: p || { id: it.productId, name: it.name }, qty: rNow, refType: 'CONSIGN', refDocNo: csg.consignNo, note: `Returned by ${csg.customerName}` });
        }
      }

      if (!anyAction) return Utils.toast('Enter Sold or Return qty for at least one item', 'error');
      csg.status = calcConsignStats(csg.items).status;
      await DB.save('consignments', csg);
      if (soldTotal > 0) {
        await DB.save('payments', { date, refNo: csg.consignNo, partyName: `${csg.customerName} (Consignment)`, direction: 'IN', method, amount: soldTotal });
      }
      await Audit.log('CONSIGNMENT_SETTLED', 'consignment', `${csg.consignNo} (Sold: ${Utils.formatMoney(soldTotal)})`);
      Utils.closeModal();
      Utils.toast('Consignment updated!');
      renderConsignment(container);
    };
  };

  const drawTable = () => {
    const q = document.getElementById('csg-search').value.trim().toLowerCase();
    const flt = document.getElementById('csg-flt').value;
    const list = consignments.filter(c => {
      const st = calcConsignStats(c.items || []).status;
      return (!flt || st === flt) && (!q || `${c.consignNo} ${c.customerName}`.toLowerCase().includes(q));
    }).slice().reverse();

    const tbody = document.getElementById('csg-tbody');
    tbody.innerHTML = !list.length
      ? `<tr><td colspan="6" class="p-8 text-center text-slate-400">No consignment records found.</td></tr>`
      : list.map(c => {
          const st = calcConsignStats(c.items || []);
          const cls = st.status === 'Closed' ? 'bg-emerald-100 text-emerald-700' : st.status === 'Partial' ? 'bg-blue-100 text-blue-700' : 'bg-amber-100 text-amber-800';
          return `
            <tr class="hover:bg-slate-50">
              <td class="p-3"><div class="font-mono font-bold">${c.consignNo}</div><div class="text-[10px] text-slate-400">${c.date}</div></td>
              <td class="p-3 font-semibold">${c.customerName}</td>
              <td class="p-3">${c.warehouseName || '-'}</td>
              <td class="p-3 text-right font-mono">${st.sent} / <span class="text-emerald-700 font-bold">${st.sold}</span> / ${st.returned} / <strong class="text-amber-700">${st.remaining}</strong></td>
              <td class="p-3"><span class="badge ${cls}">${st.status}</span></td>
              <td class="p-3 text-right whitespace-nowrap space-x-1">
                ${st.remaining > 0 ? `<button type="button" data-csg-set="${c.id}" class="btn-primary text-[11px] py-1 px-2">Settle / Return</button>` : ''}
                <button type="button" data-csg-pr="${c.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
              </td>
            </tr>`;
        }).join('');

    tbody.querySelectorAll('[data-csg-set]').forEach(b => b.onclick = () => openSettleModal(consignments.find(x => x.id === b.dataset.csgSet)));
    tbody.querySelectorAll('[data-csg-pr]').forEach(b => b.onclick = () => {
      const c = consignments.find(x => x.id === b.dataset.csgPr);
      if (!c) return;
      Utils.printDocument({
        title: 'CONSIGNMENT NOTE', docNo: c.consignNo, date: c.date, statusBadge: calcConsignStats(c.items || []).status.toUpperCase(),
        partyTitle: 'Consignee / Partner', partyName: c.customerName, partyMeta: c.note || '',
        bodyHTML: `<table><thead><tr><th>SKU</th><th>Product</th><th style="text-align:right;">Sent</th><th style="text-align:right;">Sold</th><th style="text-align:right;">Ret</th><th style="text-align:right;">Price</th></tr></thead><tbody>${(c.items || []).map(i => `<tr><td style="font-family:monospace;">${i.sku || '-'}</td><td><strong>${i.name}</strong></td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${i.soldQty || 0}</td><td style="text-align:right;">${i.returnedQty || 0}</td><td style="text-align:right;">${Utils.formatMoney(i.price || 0)}</td></tr>`).join('')}</tbody></table>`,
        settings, forceA4: true
      });
    });
    Utils.enableTableSort?.(container);
  };

  document.getElementById('btn-new-csg').onclick = openConsignModal;
  document.getElementById('btn-exp-csg').onclick = () => ExcelTool.exportJSON(consignments, `Consignments_${Utils.today()}.xlsx`, 'Consignments');
  document.getElementById('csg-flt').onchange = drawTable;
  document.getElementById('csg-search').oninput = Utils.debounce(drawTable, 200);
  drawTable();
}

export const renderConsignments = renderConsignment;
// === END OF consignment.js ===
