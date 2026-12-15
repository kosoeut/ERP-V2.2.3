import { DB } from './db.js';
import { BranchGuard } from './branch-guard.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';

export const SALES_PIPELINE_STAGES = [
  { id: 'Confirmed', label: 'Confirmed', badge: 'bg-slate-100 text-slate-700' },
  { id: 'Invoiced', label: 'Invoiced', badge: 'bg-sky-100 text-sky-700' },
  { id: 'Picked', label: 'Picked', badge: 'bg-purple-100 text-purple-700' },
  { id: 'Delivery Note', label: 'Delivery Note', badge: 'bg-indigo-100 text-indigo-700' },
  { id: 'Shipped', label: 'Shipped', badge: 'bg-blue-100 text-blue-700' },
  { id: 'Delivered', label: 'Delivered', badge: 'bg-emerald-100 text-emerald-700' }
];

export const PURCHASE_PIPELINE_STAGES = [
  { id: 'Ordered', label: 'Ordered', badge: 'bg-slate-100 text-slate-700' },
  { id: 'Receiving', label: 'Receiving', badge: 'bg-amber-100 text-amber-800' },
  { id: 'QC Passed', label: 'QC Passed', badge: 'bg-purple-100 text-purple-700' },
  { id: 'Stocked', label: 'Stocked', badge: 'bg-blue-100 text-blue-700' },
  { id: 'Billed', label: 'Billed', badge: 'bg-indigo-100 text-indigo-700' },
  { id: 'Completed', label: 'Completed', badge: 'bg-emerald-100 text-emerald-700' }
];

export const StockControl = {
  buildInventoryMatrix(products = [], sales = [], purchases = [], warehouses = []) {
    const byProduct = {};
    const prodMap = new Map(products.map(p => [p.id, p]));

    products.forEach(p => {
      const byWh = {};
      let onHand = 0;
      warehouses.forEach(w => {
        const oh = Number(p.stock?.[w.id] || 0);
        byWh[w.id] = { onHand: oh, reserved: 0, available: oh, incoming: 0, projected: oh, directOnHand: oh, canMake: 0 };
        onHand += oh;
      });
      Object.entries(p.stock || {}).forEach(([whId, qty]) => {
        if (!byWh[whId]) {
          const oh = Number(qty || 0);
          byWh[whId] = { onHand: oh, reserved: 0, available: oh, incoming: 0, projected: oh, directOnHand: oh, canMake: 0 };
          onHand += oh;
        }
      });
      byProduct[p.id] = {
        onHand,
        directOnHand: onHand,
        canMake: 0,
        reserved: 0,
        available: onHand,
        incoming: 0,
        projected: onHand,
        byWarehouse: byWh
      };
    });

    // Reserve open SO lines (unexploded BOM SO lines reserve their component Parts!)
    (sales || []).forEach(s => {
      if (s.orderStage === 'Cancelled') return;
      (s.items || []).forEach(it => {
        const pid = it.productId;
        const prod = prodMap.get(pid);
        if (!prod || !byProduct[pid]) return;
        const ord = Number(it.qty || 0);
        const del = it.deliveredQty !== undefined ? Number(it.deliveredQty) : ord;
        const resQty = Math.max(0, ord - del);
        if (resQty <= 0) return;
        const whId = it.warehouseId || s.warehouseId;

        if (prod.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
          prod.bom.forEach(comp => {
            const cEntry = byProduct[comp.productId];
            if (!cEntry) return;
            const compRes = resQty * Math.max(0, Number(comp.qty || 1));
            cEntry.reserved += compRes;
            if (whId && cEntry.byWarehouse[whId]) {
              cEntry.byWarehouse[whId].reserved += compRes;
            }
          });
        } else {
          byProduct[pid].reserved += resQty;
          if (whId && byProduct[pid].byWarehouse[whId]) {
            byProduct[pid].byWarehouse[whId].reserved += resQty;
          }
        }
      });
    });

    // Incoming open PO lines (unexploded BOM PO lines also add incoming to component Parts!)
    (purchases || []).forEach(po => {
      if (po.purchaseStage === 'Cancelled') return;
      (po.items || []).forEach(it => {
        const pid = it.productId;
        const prod = prodMap.get(pid);
        if (!prod || !byProduct[pid]) return;
        const ord = Number(it.qty || 0);
        const rec = it.receivedQty !== undefined ? Number(it.receivedQty) : ord;
        const incQty = Math.max(0, ord - rec);
        if (incQty <= 0) return;
        const whId = it.warehouseId || po.warehouseId;

        byProduct[pid].incoming += incQty;
        if (whId && byProduct[pid].byWarehouse[whId]) {
          byProduct[pid].byWarehouse[whId].incoming += incQty;
        }

        if (prod.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
          prod.bom.forEach(comp => {
            const cEntry = byProduct[comp.productId];
            if (!cEntry) return;
            const compInc = incQty * Math.max(0, Number(comp.qty || 1));
            cEntry.incoming += compInc;
            if (whId && cEntry.byWarehouse[whId]) {
              cEntry.byWarehouse[whId].incoming += compInc;
            }
          });
        }
      });
    });

    // First pass: finalize standalone products and parts
    products.forEach(p => {
      if (p.type === 'bom') return;
      const entry = byProduct[p.id];
      if (!entry) return;
      entry.available = Math.max(0, entry.onHand - entry.reserved);
      entry.projected = entry.available + entry.incoming;
      Object.values(entry.byWarehouse).forEach(w => {
        w.available = Math.max(0, w.onHand - w.reserved);
        w.projected = w.available + w.incoming;
      });
    });

    // Second pass: compute BOM producible sets from component Parts (even if not yet produced!)
    products.forEach(p => {
      if (p.type !== 'bom') return;
      const entry = byProduct[p.id];
      if (!entry) return;
      const comps = Array.isArray(p.bom) ? p.bom : [];
      const directAvailable = Math.max(0, entry.directOnHand - entry.reserved);

      let totalCanMake = 0;
      if (comps.length) {
        let minSets = Infinity;
        comps.forEach(c => {
          const req = Math.max(0.0001, Number(c.qty || 1));
          const compAvail = byProduct[c.productId]?.available ?? 0;
          minSets = Math.min(minSets, Math.floor(compAvail / req));
        });
        totalCanMake = minSets === Infinity ? 0 : Math.max(0, minSets);
      }

      entry.canMake = totalCanMake;
      entry.onHand = entry.directOnHand + totalCanMake;
      entry.available = directAvailable + totalCanMake;
      entry.projected = entry.available + entry.incoming;

      Object.entries(entry.byWarehouse).forEach(([whId, w]) => {
        const directWhAvail = Math.max(0, w.directOnHand - w.reserved);
        let whCanMake = 0;
        if (comps.length) {
          let minWhSets = Infinity;
          comps.forEach(c => {
            const req = Math.max(0.0001, Number(c.qty || 1));
            const compWhAvail = byProduct[c.productId]?.byWarehouse?.[whId]?.available ?? 0;
            minWhSets = Math.min(minWhSets, Math.floor(compWhAvail / req));
          });
          whCanMake = minWhSets === Infinity ? 0 : Math.max(0, minWhSets);
        }
        w.canMake = whCanMake;
        w.onHand = w.directOnHand + whCanMake;
        w.available = directWhAvail + whCanMake;
        w.projected = w.available + w.incoming;
      });
    });

    return { byProduct };
  },

  getAvailableForSale(product, warehouseId, sales = [], excludeSaleId = null, allProducts = null) {
    if (!product) return { onHand: 0, reserved: 0, available: 0, canMake: 0 };

    if (product.type === 'bom' && Array.isArray(product.bom) && product.bom.length && Array.isArray(allProducts)) {
      let minWhSets = Infinity;
      product.bom.forEach(c => {
        const raw = allProducts.find(x => x.id === c.productId);
        const req = Math.max(0.0001, Number(c.qty || 1));
        const st = this.getAvailableForSale(raw, warehouseId, sales, excludeSaleId, null);
        minWhSets = Math.min(minWhSets, Math.floor(st.available / req));
      });
      const canMake = minWhSets === Infinity ? 0 : Math.max(0, minWhSets);
      const directOh = Number(product.stock?.[warehouseId] || 0);
      return {
        onHand: directOh + canMake,
        reserved: 0,
        available: directOh + canMake,
        canMake
      };
    }

    const onHand = Number(product?.stock?.[warehouseId] || 0);
    let reserved = 0;
    (sales || []).forEach(s => {
      if (!s || s.id === excludeSaleId || s.orderStage === 'Cancelled') return;
      (s.items || []).forEach(it => {
        const wh = it.warehouseId || s.warehouseId;
        if (String(wh) !== String(warehouseId)) return;
        const ord = Number(it.qty || 0);
        const del = it.deliveredQty !== undefined ? Number(it.deliveredQty) : ord;
        const rem = Math.max(0, ord - del);
        if (rem <= 0) return;

        if (it.productId === product?.id) {
          reserved += rem;
        } else if (Array.isArray(allProducts)) {
          const lineProd = allProducts.find(p => p.id === it.productId);
          if (lineProd?.type === 'bom' && Array.isArray(lineProd.bom)) {
            const compHit = lineProd.bom.find(c => c.productId === product?.id);
            if (compHit) reserved += rem * Math.max(0, Number(compHit.qty || 1));
          }
        }
      });
    });
    return { onHand, reserved, available: Math.max(0, onHand - reserved), canMake: 0 };
  },

  resolveSalesStage(sale, picklists = [], deliveries = []) {
    const items = sale.items || [];
    const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
    const delivered = items.reduce((a, i) => a + Number(i.deliveredQty !== undefined ? i.deliveredQty : i.qty || 0), 0);
    const relDels = (deliveries || []).filter(d => d.refDocNo === sale.invoiceNo);
    const relPicks = (picklists || []).filter(p => p.refSaleId === sale.id || p.refInvoiceNo === sale.invoiceNo);

    if (ordered > 0 && delivered >= ordered && relDels.some(d => d.status === 'Delivered')) return 'Delivered';
    if (delivered > 0 || relDels.some(d => d.status === 'Dispatched' || d.status === 'In Transit' || d.status === 'Delivered')) return 'Shipped';
    if (relDels.length > 0) return 'Delivery Note';
    if (relPicks.some(p => p.status === 'Picked' || p.status === 'Packed')) return 'Picked';
    if (sale.invoiceIssued !== false || sale.invoiceNo) return 'Invoiced';
    return 'Confirmed';
  },

  resolvePurchaseStage(po) {
    const items = po.items || [];
    const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
    const received = items.reduce((a, i) => a + Number(i.receivedQty !== undefined ? i.receivedQty : i.qty || 0), 0);
    const isStocked = (po.receivingStatus === 'Received') || (ordered > 0 && received >= ordered);
    const isPartialRec = received > 0 && !isStocked;
    const isBilled = !!po.vendorBillNo;
    const isPaid = Number(po.dueAmount ?? 0) <= 0 && Number(po.total ?? 0) >= 0;

    if (isStocked && isBilled && isPaid) return 'Completed';
    if (isBilled) return 'Billed';
    if (isStocked) return 'Stocked';
    if ((po.receipts || []).some(r => String(r.qcStatus || '').toLowerCase().includes('qc'))) return 'QC Passed';
    if (isPartialRec || (po.receipts || []).length > 0) return 'Receiving';
    return 'Ordered';
  },

  getStageBadge(stageId, isPurchase = false) {
    const list = isPurchase ? PURCHASE_PIPELINE_STAGES : SALES_PIPELINE_STAGES;
    return list.find(s => s.id === stageId) || { id: stageId, label: stageId, badge: 'bg-slate-100 text-slate-700' };
  },

  // Mandatory BOM -> Component Parts explosion starting at Picklist generation
  async createPicklistFromSale(sale, warehouses = [], bins = [], productsList = null) {
    const [products, allBins] = await Promise.all([
      productsList ? Promise.resolve(productsList) : DB.getAll('products').catch(() => []),
      bins?.length ? Promise.resolve(bins) : DB.getAll('warehouseBins').catch(() => [])
    ]);

    const resolveSuggestedBin = (prodObj, whId) => {
      if (!prodObj || !whId) return '';
      const bMap = prodObj.binStock?.[whId] || {};
      const bestEntry = Object.entries(bMap)
        .filter(([, q]) => Number(q) > 0)
        .sort((a, b) => Number(b[1]) - Number(a[1]))[0];
      if (!bestEntry) return '';
      const binObj = allBins.find(b => b.id === bestEntry[0]);
      return binObj?.code || '';
    };

    const items = [];
    (sale.items || []).forEach((it, idx) => {
      const ord = Number(it.qty || 0);
      const del = it.deliveredQty !== undefined ? Number(it.deliveredQty) : ord;
      const rem = Math.max(0, ord - del);
      if (rem <= 0) return;

      const prod = products.find(p => p.id === it.productId);
      const prefWhId = it.warehouseId || sale.warehouseId;

      if (prod && prod.type === 'bom' && Array.isArray(prod.bom) && prod.bom.length) {
        prod.bom.forEach(comp => {
          const raw = products.find(x => x.id === comp.productId);
          const ratio = Math.max(0, Number(comp.qty || 1));
          const compQty = rem * ratio;
          if (compQty <= 0) return;

          const targetWh = (prefWhId && Number(raw?.stock?.[prefWhId] || 0) >= compQty ? warehouses.find(w => w.id === prefWhId) : null)
            || warehouses.find(w => Number(raw?.stock?.[w.id] || 0) >= compQty)
            || warehouses.find(w => Number(raw?.stock?.[w.id] || 0) > 0)
            || warehouses.find(w => w.id === prefWhId)
            || warehouses[0];
          const targetWhId = targetWh?.id || prefWhId || '';

          items.push({
            lineIndex: idx,
            fromBomId: prod.id,
            fromBomSku: prod.sku || '',
            fromBomName: prod.name || it.name,
            bomOrderQty: rem,
            bomRatio: ratio,
            productId: comp.productId,
            sku: raw?.sku || '',
            name: raw?.name || comp.productId,
            warehouseId: targetWhId,
            warehouseName: targetWh?.name || '-',
            binCode: resolveSuggestedBin(raw, targetWhId),
            orderQty: compQty,
            deliveredQty: 0,
            pickQty: compQty,
            picked: false
          });
        });
      } else {
        items.push({
          lineIndex: idx,
          productId: it.productId,
          sku: prod?.sku || it.sku || '',
          name: it.name || prod?.name || '',
          warehouseId: prefWhId,
          warehouseName: it.warehouseName || warehouses.find(w => w.id === prefWhId)?.name || '-',
          binCode: it.binCode || resolveSuggestedBin(prod, prefWhId),
          orderQty: ord,
          deliveredQty: del,
          pickQty: rem,
          picked: false
        });
      }
    });

    if (!items.length) throw new Error('No items remaining to pick for this Sales Order');

    const pickNo = Utils.genDocNo('PCK');
    const saved = await DB.save('picklists', {
      pickNo,
      date: Utils.today(),
      refSaleId: sale.id,
      refInvoiceNo: sale.invoiceNo,
      customerName: sale.customerName || 'Walk-in',
      deliveryMethod: sale.deliveryMethod || 'Self-Pickup',
      deliveryAddress: sale.deliveryAddress || '',
      status: 'Pending',
      items,
      notes: `Auto-generated from ${sale.invoiceNo}`
    });

    sale.picklistNo = pickNo;
    if (!sale.orderStage || sale.orderStage === 'Confirmed' || sale.orderStage === 'Invoiced') {
      sale.orderStage = 'Picked';
    }
    await DB.save('sales', sale);
    await Audit.log('PICKLIST_CREATED', 'deliveries', `${pickNo} for ${sale.invoiceNo}`);
    return saved;
  },

  printPicklist(pick, settings = {}) {
    if (!pick) return;
    const invoiceLabel = pick.refInvoiceNo || pick.invoiceNo || '-';
    const bodyHTML = `
      <table>
        <thead>
          <tr>
            <th>#</th>
            <th>SKU</th>
            <th>Product / Part Description</th>
            <th>Pickup Warehouse</th>
            <th>Shelf / Bin</th>
            <th style="text-align:right;">Pick Qty</th>
            <th style="text-align:center;">Checked</th>
          </tr>
        </thead>
        <tbody>
          ${(pick.items || []).map((i, idx) => `
            <tr>
              <td>${idx + 1}</td>
              <td style="font-family:monospace;">${i.sku || '-'}</td>
              <td>
                <strong>${i.name}</strong>
                ${i.fromBomName ? `<div style="font-size:10px;color:#6d28d9;margin-top:1px;">From BOM: ${i.fromBomName} (×${i.bomRatio || 1}/set)</div>` : ''}
              </td>
              <td>${i.warehouseName || '-'}</td>
              <td style="font-family:monospace;font-weight:700;">${i.binCode || '-'}</td>
              <td style="text-align:right;font-weight:800;">${i.pickQty}</td>
              <td style="text-align:center;">${i.picked ? '☑' : '☐'}</td>
            </tr>`).join('')}
        </tbody>
      </table>`;

    Utils.printDocument({
      title: 'WAREHOUSE PICKLIST',
      docNo: pick.pickNo,
      date: pick.date || Utils.today(),
      statusBadge: `INVOICE: ${invoiceLabel} • ${(pick.status || 'PENDING').toUpperCase()}`,
      partyTitle: 'Customer / Order Reference',
      partyName: `${pick.customerName || '-'} — Invoice No: ${invoiceLabel}`,
      partyMeta: `Picklist No: <strong>${pick.pickNo}</strong> | Invoice No: <strong>${invoiceLabel}</strong> | Delivery: ${pick.deliveryMethod || '-'}${pick.deliveryAddress ? '<br/>' + Utils.nl2br(pick.deliveryAddress) : ''}`,
      bodyHTML,
      totalsHTML: `<div><strong>Invoice No:</strong> ${invoiceLabel}</div><div>Total Lines: <strong>${(pick.items || []).length}</strong></div><div style="font-size:14px;font-weight:800;">TOTAL PICK QTY: ${(pick.items || []).reduce((a, x) => a + Number(x.pickQty || 0), 0)}</div>`,
      settings,
      forceA4: true
    });
  },

  // Supports both Waybill (DHL style) and Delivery Note (Letterhead A4 style) based on printConfig.deliveryDocType
  printDeliveryDocument(delivery, settings = {}) {
    if (!delivery) return;
    const pc = settings.printConfig || {};
    const docType = pc.deliveryDocType || 'waybill';
    if (docType !== 'delivery_note') {
      return Utils.printDHLWaybill(delivery, settings);
    }

    const bodyHTML = `
      <table>
        <thead>
          <tr>
            <th>#</th>
            <th>SKU</th>
            <th>Item Description</th>
            <th>Pickup Location</th>
            <th style="text-align:right;">Delivered Qty</th>
          </tr>
        </thead>
        <tbody>
          ${(delivery.items || []).map((i, idx) => `
            <tr>
              <td>${idx + 1}</td>
              <td style="font-family:monospace;">${i.sku || '-'}</td>
              <td>
                <strong>${i.name || ''}</strong>
                ${i.fromBomName ? `<div style="font-size:10px;color:#6d28d9;margin-top:1px;">Component of: ${i.fromBomName}</div>` : ''}
              </td>
              <td>
                <div>${i.warehouseName || '-'}</div>
                ${i.binCode ? `<div style="font-size:10px;color:#475569;font-family:monospace;margin-top:2px;">Bin: ${i.binCode}</div>` : ''}
              </td>
              <td style="text-align:right;font-weight:800;">${i.qty || 0}</td>
            </tr>`).join('') || '<tr><td colspan="5" style="text-align:center;">Package / Parcel</td></tr>'}
        </tbody>
      </table>`;

    Utils.printDocument({
      title: 'DELIVERY NOTE',
      docNo: delivery.deliveryNo || delivery.trackingNo || 'DEL-0000',
      date: delivery.date || Utils.today(),
      statusBadge: (delivery.status || 'PENDING').toUpperCase(),
      partyTitle: 'Deliver To / Customer',
      partyName: delivery.customerName || '-',
      partyMeta: `${delivery.customerPhone ? 'Tel: ' + delivery.customerPhone + ' | ' : ''}Ref Invoice: <strong>${delivery.refDocNo || 'Standalone'}</strong>${delivery.trackingNo ? ` | Tracking: ${delivery.trackingNo}` : ''}<br/>Method: ${delivery.method || '-'} | Driver: ${delivery.driverName || '-'}${delivery.address ? '<br/>Address: ' + Utils.nl2br(delivery.address) : ''}${delivery.notes ? '<br/>Note: ' + Utils.nl2br(delivery.notes) : ''}`,
      bodyHTML,
      totalsHTML: `<div>Total Items: <strong>${(delivery.items || []).length}</strong></div><div style="font-size:14px;font-weight:800;">TOTAL QTY: ${(delivery.items || []).reduce((a, i) => a + Number(i.qty || 0), 0)}</div>${Number(delivery.codAmount || 0) > 0 ? `<div style="margin-top:4px;font-weight:700;color:#b91c1c;">COD Due: ${Utils.formatMoney(delivery.codAmount)}</div>` : ''}`,
      settings,
      forceA4: true
    });
  }
};
// === END OF stock-control.js ===
