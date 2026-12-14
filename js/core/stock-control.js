import { DB } from './db.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';

export const SALES_PIPELINE_STAGES = [
  { id: 'Confirmed', label: '1. Sales Order', cls: 'bg-slate-100 text-slate-700' },
  { id: 'Invoiced', label: '2. Invoiced', cls: 'bg-blue-100 text-blue-700' },
  { id: 'Picked', label: '3. Picklist Done', cls: 'bg-purple-100 text-purple-700' },
  { id: 'Delivery Note', label: '4. Delivery Note', cls: 'bg-indigo-100 text-indigo-700' },
  { id: 'Shipped', label: '5. Shipped', cls: 'bg-amber-100 text-amber-800' },
  { id: 'Delivered', label: '6. Delivered', cls: 'bg-emerald-100 text-emerald-700' }
];

export const PURCHASE_PIPELINE_STAGES = [
  { id: 'Ordered', label: '1. PO Ordered', cls: 'bg-slate-100 text-slate-700' },
  { id: 'Receiving', label: '2. Receiving (GRN)', cls: 'bg-amber-100 text-amber-800' },
  { id: 'QC Passed', label: '3. QC Checked', cls: 'bg-indigo-100 text-indigo-700' },
  { id: 'Stocked', label: '4. Put-away Stocked', cls: 'bg-blue-100 text-blue-700' },
  { id: 'Billed', label: '5. Vendor Billed', cls: 'bg-purple-100 text-purple-700' },
  { id: 'Completed', label: '6. Completed / Paid', cls: 'bg-emerald-100 text-emerald-700' }
];

export const StockControl = {
  buildInventoryMatrix(products = [], sales = [], purchases = [], warehouses = []) {
    const reservedMap = {}; // key: `${productId}__${whId}` -> qty
    const incomingMap = {}; // key: `${productId}__${whId}` -> qty

    for (const s of (sales || [])) {
      if (s.orderStage === 'Cancelled') continue;
      for (const it of (s.items || [])) {
        const ord = Number(it.qty || 0);
        const del = it.deliveredQty !== undefined ? Number(it.deliveredQty) : ord;
        const rem = Math.max(0, ord - del);
        if (rem > 0 && it.productId && (it.warehouseId || s.warehouseId)) {
          const whId = it.warehouseId || s.warehouseId;
          const k = `${it.productId}__${whId}`;
          reservedMap[k] = (reservedMap[k] || 0) + rem;
        }
      }
    }

    for (const po of (purchases || [])) {
      if (po.purchaseStage === 'Cancelled') continue;
      for (const it of (po.items || [])) {
        const ord = Number(it.qty || 0);
        const rec = it.receivedQty !== undefined ? Number(it.receivedQty) : ord;
        const rem = Math.max(0, ord - rec);
        if (rem > 0 && it.productId && (it.warehouseId || po.warehouseId)) {
          const whId = it.warehouseId || po.warehouseId;
          const k = `${it.productId}__${whId}`;
          incomingMap[k] = (incomingMap[k] || 0) + rem;
        }
      }
    }

    const byProduct = {};
    for (const p of (products || [])) {
      let onHand = 0, reserved = 0, incoming = 0;
      const byWarehouse = {};
      for (const w of (warehouses || [])) {
        const oh = Number(p.stock?.[w.id] || 0);
        const res = Number(reservedMap[`${p.id}__${w.id}`] || 0);
        const inc = Number(incomingMap[`${p.id}__${w.id}`] || 0);
        const avail = Math.max(0, oh - res);
        byWarehouse[w.id] = { onHand: oh, reserved: res, available: avail, incoming: inc };
        onHand += oh;
        reserved += res;
        incoming += inc;
      }
      byProduct[p.id] = {
        onHand,
        reserved,
        available: Math.max(0, onHand - reserved),
        incoming,
        projected: Math.max(0, onHand - reserved + incoming),
        byWarehouse
      };
    }

    return { byProduct, reservedMap, incomingMap };
  },

  getAvailableForSale(product, warehouseId, allSales = [], excludeSaleId = null) {
    const onHand = Number(product?.stock?.[warehouseId] || 0);
    let reserved = 0;
    for (const s of (allSales || [])) {
      if (excludeSaleId && s.id === excludeSaleId) continue;
      if (s.orderStage === 'Cancelled') continue;
      for (const it of (s.items || [])) {
        if (it.productId !== product?.id) continue;
        const wh = it.warehouseId || s.warehouseId;
        if (wh !== warehouseId) continue;
        const ord = Number(it.qty || 0);
        const del = it.deliveredQty !== undefined ? Number(it.deliveredQty) : ord;
        reserved += Math.max(0, ord - del);
      }
    }
    return { onHand, reserved, available: Math.max(0, onHand - reserved) };
  },

  resolveSalesStage(sale, picklists = [], deliveries = []) {
    if (!sale) return 'Confirmed';
    const items = sale.items || [];
    const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
    const delivered = items.reduce((a, i) => a + Number(i.deliveredQty !== undefined ? i.deliveredQty : i.qty || 0), 0);
    const relDels = (deliveries || []).filter(d => d.refDocNo === sale.invoiceNo);
    const relPicks = (picklists || []).filter(p => p.refSaleId === sale.id || p.refInvoiceNo === sale.invoiceNo);

    if (ordered > 0 && delivered >= ordered) {
      if (relDels.length && relDels.every(d => d.status === 'Delivered')) return 'Delivered';
      if (relDels.some(d => d.status === 'Dispatched' || d.status === 'In Transit')) return 'Shipped';
      if (relDels.length) return 'Delivery Note';
      return sale.orderStage || 'Delivered';
    }
    if (relDels.some(d => d.status === 'Dispatched' || d.status === 'In Transit')) return 'Shipped';
    if (relDels.length) return 'Delivery Note';
    if (relPicks.some(p => p.status === 'Picked')) return 'Picked';
    if (sale.orderStage && SALES_PIPELINE_STAGES.some(st => st.id === sale.orderStage)) return sale.orderStage;
    return sale.invoiceIssued !== false ? 'Invoiced' : 'Confirmed';
  },

  resolvePurchaseStage(po) {
    if (!po) return 'Ordered';
    const items = po.items || [];
    const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
    const received = items.reduce((a, i) => a + Number(i.receivedQty !== undefined ? i.receivedQty : i.qty || 0), 0);
    const due = Math.max(0, Number(po.dueAmount || 0));

    if (ordered > 0 && received >= ordered && due <= 0 && po.vendorBillNo) return 'Completed';
    if (ordered > 0 && received >= ordered && due <= 0) return po.purchaseStage || 'Completed';
    if (po.vendorBillNo) return 'Billed';
    if (ordered > 0 && received >= ordered) return 'Stocked';
    if (received > 0) return 'Receiving';
    return po.purchaseStage || 'Ordered';
  },

  getStageBadge(stageId, isPurchase = false) {
    const list = isPurchase ? PURCHASE_PIPELINE_STAGES : SALES_PIPELINE_STAGES;
    const hit = list.find(x => x.id === stageId) || list[0];
    return hit;
  },

  async createPicklistFromSale(sale, warehouses = []) {
    if (!sale) throw new Error('Sales order not found');
    const pendingItems = (sale.items || []).map((it, idx) => {
      const ord = Number(it.qty || 0);
      const del = it.deliveredQty !== undefined ? Number(it.deliveredQty) : ord;
      const rem = Math.max(0, ord - del);
      const whName = it.warehouseName || warehouses.find(w => w.id === it.warehouseId)?.name || '-';
      return {
        lineIndex: idx,
        productId: it.productId,
        sku: it.sku || '',
        name: it.name || '',
        warehouseId: it.warehouseId || sale.warehouseId || '',
        warehouseName: whName,
        reqQty: rem > 0 ? rem : ord,
        pickedQty: 0,
        binLocation: ''
      };
    });

    const pickNo = Utils.genDocNo('PKL');
    const saved = await DB.save('picklists', {
      pickNo,
      date: Utils.today(),
      refSaleId: sale.id,
      refInvoiceNo: sale.invoiceNo,
      customerName: sale.customerName || 'Walk-in',
      warehouseId: sale.warehouseId || pendingItems[0]?.warehouseId || '',
      status: 'Open',
      pickerName: window.ERP?.currentEmployee?.name || '',
      items: pendingItems,
      note: sale.note || ''
    });

    if (sale.orderStage === 'Confirmed' || !sale.orderStage) {
      sale.orderStage = 'Invoiced';
      await DB.save('sales', sale);
    }
    await Audit.log('PICKLIST_CREATED', 'sales', `${pickNo} for ${sale.invoiceNo}`);
    return saved;
  },

  printPicklist(picklist, settings = {}) {
    if (!picklist) return;
    const bodyHTML = `
      <table>
        <thead>
          <tr><th>#</th><th>Product / SKU</th><th>Warehouse</th><th style="text-align:right;">Req Qty</th><th style="text-align:right;">Picked Qty</th><th style="text-align:center;">Check</th></tr>
        </thead>
        <tbody>
          ${(picklist.items || []).map((i, idx) => `
            <tr>
              <td>${idx + 1}</td>
              <td><strong>${i.name}</strong>${i.sku ? `<div style="font-size:10px;color:#64748b;">${i.sku}</div>` : ''}</td>
              <td>${i.warehouseName || '-'}</td>
              <td style="text-align:right;font-weight:700;">${i.reqQty}</td>
              <td style="text-align:right;">${i.pickedQty || 0}</td>
              <td style="text-align:center;">☐</td>
            </tr>`).join('')}
        </tbody>
      </table>`;
    Utils.printDocument({
      title: 'WAREHOUSE PICKLIST',
      docNo: picklist.pickNo,
      date: picklist.date || Utils.today(),
      statusBadge: (picklist.status || 'OPEN').toUpperCase(),
      partyTitle: 'Sales Order / Customer',
      partyName: `${picklist.refInvoiceNo} — ${picklist.customerName}`,
      partyMeta: `Assigned Picker: ${picklist.pickerName || 'Warehouse Team'}${picklist.note ? '<br/>' + Utils.nl2br(picklist.note) : ''}`,
      bodyHTML,
      totalsHTML: `<div style="font-weight:800;">Total Lines: ${(picklist.items || []).length} | Total Qty: ${(picklist.items || []).reduce((a, x) => a + Number(x.reqQty || 0), 0)}</div>`,
      settings,
      forceA4: true
    });
  }
};
// === END OF stock-control.js ===