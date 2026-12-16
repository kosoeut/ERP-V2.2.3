import { DB } from './db.js';
import { FIFO } from './fifo.js';
import { BranchGuard } from './branch-guard.js';
import { StockControl } from './stock-control.js';
import { TelegramAlert } from './telegram.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';

function calcReceivingStatus(items = []) {
  const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
  const received = items.reduce((a, i) => a + Number(i.receivedQty || 0), 0);
  if (received <= 0) return 'Pending';
  if (received >= ordered) return 'Received';
  return 'Partial';
}

function calcDeliveryStatus(items = []) {
  const ordered = items.reduce((a, i) => a + Number(i.qty || 0), 0);
  const delivered = items.reduce((a, i) => a + Number(i.deliveredQty !== undefined ? i.deliveredQty : i.qty || 0), 0);
  if (delivered <= 0) return 'Pending';
  if (delivered >= ordered) return 'Delivered';
  return 'Partial';
}

export const WMSEngine = {
  formatBinCode({ zone = '', rack = '', shelf = '', bin = '', code = '' } = {}) {
    const cleanCode = String(code || '').trim().toUpperCase();
    if (cleanCode) return cleanCode;
    const parts = [zone, rack, shelf, bin]
      .map(x => String(x || '').trim().toUpperCase())
      .filter(Boolean);
    return parts.join('-') || `BIN-${Math.floor(100 + Math.random() * 900)}`;
  },

  getBinsForWarehouse(allBins = [], warehouseId = '') {
    return (allBins || [])
      .filter(b => b && b.active !== false && (!warehouseId || String(b.warehouseId) === String(warehouseId)))
      .sort((a, b) => String(a.code || '').localeCompare(String(b.code || '')));
  },

  getProductBinQty(product, warehouseId, binId) {
    if (!product || !warehouseId || !binId) return 0;
    return Math.max(0, Number(product.binStock?.[warehouseId]?.[binId] || 0));
  },

  getProductBinBreakdown(product, warehouseId, allBins = []) {
    const whBins = this.getBinsForWarehouse(allBins, warehouseId);
    const binMap = product?.binStock?.[warehouseId] || {};
    const onHand = Math.max(0, Number(product?.stock?.[warehouseId] || 0));
    const entries = [];
    let assignedTotal = 0;

    for (const [bId, rawQty] of Object.entries(binMap)) {
      const qty = Math.max(0, Number(rawQty || 0));
      if (qty <= 0) continue;
      const binObj = whBins.find(b => b.id === bId);
      entries.push({
        binId: bId,
        binCode: binObj?.code || bId,
        zone: binObj?.zone || '',
        qty
      });
      assignedTotal += qty;
    }

    entries.sort((a, b) => String(a.binCode).localeCompare(String(b.binCode)));
    const unassignedQty = Math.max(0, onHand - assignedTotal);
    return { onHand, assignedTotal, unassignedQty, entries };
  },

  adjustProductBinStock(product, warehouseId, binId, deltaQty) {
    if (!product || !warehouseId || !binId) return;
    product.binStock = product.binStock || {};
    product.binStock[warehouseId] = product.binStock[warehouseId] || {};
    const next = Math.max(0, Number(product.binStock[warehouseId][binId] || 0) + Number(deltaQty || 0));
    if (next <= 0) delete product.binStock[warehouseId][binId];
    else product.binStock[warehouseId][binId] = next;
  },

  async saveBin(binData) {
    BranchGuard.assertWarehouseAccess?.(binData.warehouseId);
    const code = this.formatBinCode(binData);
    const payload = {
      ...binData,
      code,
      zone: String(binData.zone || '').trim().toUpperCase(),
      rack: String(binData.rack || '').trim().toUpperCase(),
      shelf: String(binData.shelf || '').trim().toUpperCase(),
      bin: String(binData.bin || '').trim().toUpperCase(),
      capacity: Math.max(0, Number(binData.capacity || 0)),
      note: String(binData.note || '').trim(),
      active: binData.active !== false
    };
    const saved = await DB.save('warehouseBins', payload);
    await Audit.log(binData.id ? 'WMS_BIN_UPDATED' : 'WMS_BIN_CREATED', 'wms', `${saved.warehouseName || saved.warehouseId}: ${saved.code}`);
    return saved;
  },

  async logMovement({ type, date = Utils.today(), warehouseId, warehouseName = '', product = null, qty, fromBin = null, toBin = null, refType = 'DIRECT', refDocNo = '', note = '', sendTelegram = true }) {
    const q = Math.abs(Number(qty || 0));
    if (!q || !warehouseId) return null;
    const emp = window.ERP?.currentEmployee;
    const operatorName = emp?.name || emp?.email || 'System / Staff';
    const prefix = type === 'IN' ? 'WIN' : type === 'OUT' ? 'WOUT' : 'WMV';
    const savedLog = await DB.save('wmsLogs', {
      logNo: Utils.genDocNo(prefix),
      date: date || Utils.today(),
      timestamp: new Date().toISOString(),
      type,
      warehouseId: String(warehouseId),
      warehouseName: warehouseName || String(warehouseId),
      productId: product?.id || '',
      sku: product?.sku || '',
      productName: product?.name || product?.productName || '',
      qty: q,
      fromBinId: fromBin?.id || '',
      fromBinCode: fromBin?.code || (fromBin === 'UNASSIGNED' ? 'UNASSIGNED' : ''),
      toBinId: toBin?.id || '',
      toBinCode: toBin?.code || '',
      refType,
      refDocNo: String(refDocNo || '').trim(),
      operatorName,
      note: String(note || '').trim()
    });

    if (sendTelegram && (type === 'IN' || type === 'OUT')) {
      const pTitle = product?.name || product?.productName || 'Item';
      const skuTag = product?.sku ? ` (${product.sku})` : '';
      const binTag = toBin?.code ? ` → Bin <b>${toBin.code}</b>` : (fromBin?.code ? ` from Bin <b>${fromBin.code}</b>` : '');
      TelegramAlert.notifyWmsInOut({
        type,
        date: date || Utils.today(),
        warehouseName: warehouseName || String(warehouseId),
        refDocNo: String(refDocNo || savedLog.logNo).trim(),
        itemsSummary: `• <b>${pTitle}</b>${skuTag}: <b>${type === 'IN' ? '+' : '-'}${q}</b>${binTag}`,
        note: String(note || '').trim(),
        operatorName
      }).catch(() => {});
    }
    return savedLog;
  },

  async removeLogsByRef(refDocNo) {
    if (!refDocNo) return;
    const logs = await DB.getAll('wmsLogs').catch(() => []);
    for (const l of logs) {
      if (l.refDocNo === refDocNo || String(l.refDocNo || '').includes(refDocNo)) {
        await DB.remove('wmsLogs', l.id).catch(() => {});
      }
    }
  },

  _getSeenSnapshot(whId) {
    try {
      return JSON.parse(localStorage.getItem(`wms_seen_snap_${whId}`) || '{}');
    } catch (_) {
      return {};
    }
  },

  _computeCurrentOpenSets({ whId, purchases = [], sales = [], picklists = [], wmsLogs = [] }) {
    const lastSeenIso = this._getSeenSnapshot(whId).seenAt || '2000-01-01T00:00:00.000Z';

    const inKeys = (purchases || [])
      .filter(po => String(po.warehouseId) === String(whId))
      .map(po => {
        const rem = (po.items || []).reduce((a, i) => a + Math.max(0, Number(i.qty || 0) - Number(i.receivedQty ?? i.qty ?? 0)), 0);
        return rem > 0 ? `${po.id}:${rem}` : '';
      })
      .filter(Boolean);

    const outKeys = [];
    (sales || []).forEach(s => {
      if (s.orderStage === 'Cancelled') return;
      const rem = (s.items || []).reduce((a, i) => {
        const iWh = i.warehouseId || s.warehouseId;
        if (String(iWh) !== String(whId)) return a;
        return a + Math.max(0, Number(i.qty || 0) - Number(i.deliveredQty ?? i.qty ?? 0));
      }, 0);
      if (rem > 0) outKeys.push(`SO:${s.id}:${rem}`);
    });
    (picklists || []).forEach(pk => {
      if (pk.status === 'Picked' || pk.status === 'Completed' || pk.status === 'Cancelled') return;
      if ((pk.items || []).some(i => !i.warehouseId || String(i.warehouseId) === String(whId))) {
        outKeys.push(`PK:${pk.id}`);
      }
    });

    const newLogIds = (wmsLogs || [])
      .filter(l => String(l.warehouseId) === String(whId) && String(l.timestamp || '') > lastSeenIso)
      .map(l => l.id);

    return { inKeys, outKeys, newLogIds, openPicklistsCount: outKeys.filter(k => k.startsWith('PK:')).length };
  },

  getUnreadCounts({ whId, purchases = [], sales = [], picklists = [], wmsLogs = [] }) {
    const snap = this._getSeenSnapshot(whId);
    const seenIn = new Set(snap.inKeys || []);
    const seenOut = new Set(snap.outKeys || []);
    const cur = this._computeCurrentOpenSets({ whId, purchases, sales, picklists, wmsLogs });

    const unreadIn = cur.inKeys.filter(k => !seenIn.has(k)).length;
    const unreadOut = cur.outKeys.filter(k => !seenOut.has(k)).length;
    const unreadDaily = cur.newLogIds.length;

    return {
      inbound: unreadIn,
      outbound: unreadOut,
      openPicklists: cur.openPicklistsCount,
      dailyNew: unreadDaily,
      total: unreadIn + unreadOut + unreadDaily
    };
  },

  async markSeen(whId) {
    if (!whId) return;
    const [purchases, sales, picklists, wmsLogs] = await Promise.all([
      DB.getAll('purchases').catch(() => []),
      DB.getAll('sales').catch(() => []),
      DB.getAll('picklists').catch(() => []),
      DB.getAll('wmsLogs').catch(() => [])
    ]);
    const cur = this._computeCurrentOpenSets({ whId, purchases, sales, picklists, wmsLogs });
    localStorage.setItem(`wms_seen_snap_${whId}`, JSON.stringify({
      seenAt: new Date().toISOString(),
      inKeys: cur.inKeys,
      outKeys: cur.outKeys
    }));
  },

  // 1. INBOUND: Receive PO items into Warehouse + Shelf/Bin + FIFO + PO GRN Sync (Auto-Explodes BOMs to Component Parts)
  async receiveFromPO({ poId, warehouseId, date = Utils.today(), note = '', lines = [] }) {
    BranchGuard.assertWarehouseAccess?.(warehouseId);
    const [purchases, products, warehouses, bins] = await Promise.all([
      DB.getAll('purchases'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('warehouseBins').catch(() => [])
    ]);

    const po = purchases.find(x => x.id === poId);
    if (!po) throw new Error('Purchase Order not found');
    const wh = warehouses.find(w => w.id === warehouseId) || warehouses.find(w => w.id === po.warehouseId);
    if (!wh) throw new Error('Warehouse not found');

    const activeLines = (lines || []).filter(l => Number(l.qty || 0) > 0);
    if (!activeLines.length) throw new Error('Enter Receive Qty > 0 for at least one item');

    const discRatio = Number(po.subtotal) > 0
      ? Math.max(0, (Number(po.subtotal) - Number(po.voucherDiscAmt || 0)) / Number(po.subtotal))
      : 1;
    const grnNo = Utils.genDocNo('GRN');
    const grnItems = [];
    const bomSetsByLine = {};

    for (const ln of activeLines) {
      const poItem = po.items[ln.lineIndex];
      if (!poItem) continue;
      const alreadyRec = poItem.receivedQty !== undefined ? Number(poItem.receivedQty) : Number(poItem.qty || 0);
      const rem = Math.max(0, Number(poItem.qty || 0) - alreadyRec);
      const poProd = products.find(p => p.id === poItem.productId);
      const effBomUnitCost = Number(poItem.netUnitCost || poItem.cost || poProd?.cost || 0) * discRatio;

      // Case A: Exploded BOM component row from WMS GRN Modal
      if (ln.componentProductId) {
        const compProd = products.find(p => p.id === ln.componentProductId);
        const compQty = Math.max(0, Number(ln.qty || 0));
        if (!compProd || compQty <= 0) continue;
        const binObj = ln.binId ? bins.find(b => b.id === ln.binId) : null;
        const perSet = Number(ln.compQtyPerSet || 1);
        const impliedSets = perSet > 0 ? (compQty / perSet) : 0;
        bomSetsByLine[ln.lineIndex] = bomSetsByLine[ln.lineIndex] || [];
        bomSetsByLine[ln.lineIndex].push(impliedSets);

        const totalBomMatCost = (poProd?.bom || []).reduce((s, c) => {
          const r = products.find(x => x.id === c.productId);
          return s + (Number(r?.cost || 0) * Number(c.qty || 0));
        }, 0);
        const compUnitCost = totalBomMatCost > 0 && effBomUnitCost > 0
          ? Math.round((Number(compProd.cost || 0) / totalBomMatCost) * effBomUnitCost)
          : Number(compProd.cost || 0);

        compProd.stock = compProd.stock || {};
        compProd.stock[wh.id] = Number(compProd.stock[wh.id] || 0) + compQty;
        if (compUnitCost > 0) compProd.cost = compUnitCost;
        if (binObj) this.adjustProductBinStock(compProd, wh.id, binObj.id, compQty);
        await DB.save('products', compProd);

        await FIFO.addLayer({
          productId: compProd.id,
          warehouseId: wh.id,
          qty: compQty,
          unitCost: compUnitCost,
          date,
          refNo: po.poNo,
          source: `WMS-GRN:${grnNo}`
        });

        grnItems.push({
          productId: compProd.id,
          sku: compProd.sku || '',
          name: compProd.name || '',
          fromBomName: poItem.name || poProd?.name || '',
          warehouseId: wh.id,
          binId: binObj?.id || '',
          binCode: binObj?.code || '',
          qty: compQty,
          rejectedQty: 0,
          cost: compUnitCost
        });

        await this.logMovement({
          type: 'IN',
          date,
          warehouseId: wh.id,
          warehouseName: wh.name,
          product: compProd,
          qty: compQty,
          toBin: binObj,
          refType: 'PO',
          refDocNo: `${po.poNo} (${grnNo})`,
          note: note || `Exploded from BOM: ${poItem.name} (${po.supplierName})`
        });
        continue;
      }

      // Case B: Unexploded BOM PO line passed directly -> Explode into Component Parts automatically
      if (poProd?.type === 'bom' && Array.isArray(poProd.bom) && poProd.bom.length) {
        const rq = Math.min(rem, Math.max(0, Number(ln.qty || 0)));
        if (rq <= 0) continue;
        const binObj = ln.binId ? bins.find(b => b.id === ln.binId) : null;
        const totalBomMatCost = poProd.bom.reduce((s, c) => {
          const r = products.find(x => x.id === c.productId);
          return s + (Number(r?.cost || 0) * Number(c.qty || 0));
        }, 0);

        for (const comp of poProd.bom) {
          const compProd = products.find(p => p.id === comp.productId);
          const compQty = +(Number(comp.qty || 1) * rq).toFixed(4);
          if (!compProd || compQty <= 0) continue;
          const compUnitCost = totalBomMatCost > 0 && effBomUnitCost > 0
            ? Math.round((Number(compProd.cost || 0) / totalBomMatCost) * effBomUnitCost)
            : Number(compProd.cost || 0);

          compProd.stock = compProd.stock || {};
          compProd.stock[wh.id] = Number(compProd.stock[wh.id] || 0) + compQty;
          if (compUnitCost > 0) compProd.cost = compUnitCost;
          if (binObj) this.adjustProductBinStock(compProd, wh.id, binObj.id, compQty);
          await DB.save('products', compProd);

          await FIFO.addLayer({
            productId: compProd.id,
            warehouseId: wh.id,
            qty: compQty,
            unitCost: compUnitCost,
            date,
            refNo: po.poNo,
            source: `WMS-GRN:${grnNo}`
          });

          grnItems.push({
            productId: compProd.id,
            sku: compProd.sku || '',
            name: compProd.name || '',
            fromBomName: poItem.name || poProd.name || '',
            warehouseId: wh.id,
            binId: binObj?.id || '',
            binCode: binObj?.code || '',
            qty: compQty,
            rejectedQty: 0,
            cost: compUnitCost
          });

          await this.logMovement({
            type: 'IN',
            date,
            warehouseId: wh.id,
            warehouseName: wh.name,
            product: compProd,
            qty: compQty,
            toBin: binObj,
            refType: 'PO',
            refDocNo: `${po.poNo} (${grnNo})`,
            note: note || `Exploded from BOM: ${poItem.name} (${po.supplierName})`
          });
        }
        poItem.receivedQty = alreadyRec + rq;
        continue;
      }

      // Case C: Standard Product
      const rq = Math.min(rem, Math.max(0, Number(ln.qty || 0)));
      if (rq <= 0) continue;
      const binObj = ln.binId ? bins.find(b => b.id === ln.binId) : null;

      if (poProd) {
        poProd.stock = poProd.stock || {};
        poProd.stock[wh.id] = Number(poProd.stock[wh.id] || 0) + rq;
        if (effBomUnitCost > 0) poProd.cost = Math.round(effBomUnitCost);
        if (binObj) this.adjustProductBinStock(poProd, wh.id, binObj.id, rq);
        await DB.save('products', poProd);
      }

      await FIFO.addLayer({
        productId: poItem.productId,
        warehouseId: wh.id,
        qty: rq,
        unitCost: effBomUnitCost,
        date,
        refNo: po.poNo,
        source: `WMS-GRN:${grnNo}`
      });

      poItem.receivedQty = alreadyRec + rq;
      grnItems.push({
        productId: poItem.productId,
        sku: poItem.sku || poProd?.sku || '',
        name: poItem.name || poProd?.name || '',
        warehouseId: wh.id,
        binId: binObj?.id || '',
        binCode: binObj?.code || '',
        qty: rq,
        rejectedQty: 0,
        cost: effBomUnitCost
      });

      await this.logMovement({
        type: 'IN',
        date,
        warehouseId: wh.id,
        warehouseName: wh.name,
        product: poProd || { id: poItem.productId, name: poItem.name },
        qty: rq,
        toBin: binObj,
        refType: 'PO',
        refDocNo: `${po.poNo} (${grnNo})`,
        note: note || `Received from ${po.supplierName}`
      });
    }

    for (const [idxStr, setsList] of Object.entries(bomSetsByLine)) {
      const poItem = po.items[Number(idxStr)];
      if (!poItem || !setsList.length) continue;
      const setsRec = Math.min(...setsList);
      const prevRec = poItem.receivedQty !== undefined ? Number(poItem.receivedQty) : 0;
      poItem.receivedQty = Math.min(Number(poItem.qty || 0), prevRec + Math.round(setsRec * 1000) / 1000);
    }

    if (!grnItems.length) throw new Error('No valid quantities to receive');

    po.receivingStatus = calcReceivingStatus(po.items);
    po.receipts = [...(po.receipts || []), {
      grnNo,
      date,
      warehouseId: wh.id,
      warehouseName: wh.name,
      qcBy: window.ERP?.currentEmployee?.name || 'WMS Operator',
      qcStatus: 'QC Passed',
      note: note || 'Received via WMS',
      items: grnItems
    }];
    po.purchaseStage = StockControl.resolvePurchaseStage(po);
    await DB.save('purchases', po);
    await Audit.log('WMS_PO_RECEIVED', 'wms', `${po.poNo} -> ${grnNo} (${po.receivingStatus})`);
    return { grnNo, po };
  },

  // 2. OUTBOUND: Pick from Shelf/Bin & Dispatch Sales Order + FIFO + Delivery Note Sync (Explodes BOMs to Component Parts)
  async dispatchForSO({ saleId, warehouseId, date = Utils.today(), driverName = '', method = 'Company Delivery Van', note = '', lines = [] }) {
    BranchGuard.assertWarehouseAccess?.(warehouseId);
    const [sales, products, warehouses, bins, customers, picklists] = await Promise.all([
      DB.getAll('sales'), DB.getAll('products'), DB.getAll('warehouses'),
      DB.getAll('warehouseBins').catch(() => []), DB.getAll('customers').catch(() => []),
      DB.getAll('picklists').catch(() => [])
    ]);

    const sale = sales.find(x => x.id === saleId);
    if (!sale) throw new Error('Sales Order not found');
    const wh = warehouses.find(w => w.id === warehouseId);
    if (!wh) throw new Error('Warehouse not found');

    const activeLines = (lines || []).filter(l => Number(l.qty || 0) > 0);
    if (!activeLines.length) throw new Error('Enter Dispatch Qty > 0 for at least one item');

    const expandedLines = [];
    const bomSetsByLine = {};

    for (const ln of activeLines) {
      const soItem = sale.items[ln.lineIndex];
      if (!soItem) continue;
      const alreadyDel = soItem.deliveredQty !== undefined ? Number(soItem.deliveredQty) : Number(soItem.qty || 0);
      const rem = Math.max(0, Number(soItem.qty || 0) - alreadyDel);
      const soProd = products.find(p => p.id === soItem.productId);

      if (ln.componentProductId) {
        const perSet = Number(ln.compQtyPerSet || 1);
        const impliedSets = perSet > 0 ? (Number(ln.qty || 0) / perSet) : 0;
        if (impliedSets > rem + 0.0001) {
          throw new Error(`Cannot dispatch more than remaining (${rem} set) for ${soItem.name}`);
        }
        bomSetsByLine[ln.lineIndex] = bomSetsByLine[ln.lineIndex] || [];
        bomSetsByLine[ln.lineIndex].push(impliedSets);
        expandedLines.push({
          lineIndex: ln.lineIndex,
          productId: ln.componentProductId,
          qty: Number(ln.qty || 0),
          binId: ln.binId || '',
          fromBomName: soItem.name || soProd?.name || '',
          bomSetQty: impliedSets
        });
      } else if (soProd?.type === 'bom' && Array.isArray(soProd.bom) && soProd.bom.length) {
        const dqSets = Number(ln.qty || 0);
        if (dqSets > rem) throw new Error(`Cannot dispatch more than remaining (${rem}) for ${soItem.name}`);
        bomSetsByLine[ln.lineIndex] = bomSetsByLine[ln.lineIndex] || [];
        bomSetsByLine[ln.lineIndex].push(dqSets);
        for (const comp of soProd.bom) {
          expandedLines.push({
            lineIndex: ln.lineIndex,
            productId: comp.productId,
            qty: +(Number(comp.qty || 1) * dqSets).toFixed(4),
            binId: ln.binId || '',
            fromBomName: soItem.name || soProd.name || '',
            bomSetQty: dqSets
          });
        }
      } else {
        const dq = Number(ln.qty || 0);
        if (dq > rem) throw new Error(`Cannot dispatch more than remaining (${rem}) for ${soItem.name}`);
        expandedLines.push({
          lineIndex: ln.lineIndex,
          productId: soItem.productId,
          qty: dq,
          binId: ln.binId || '',
          fromBomName: '',
          bomSetQty: 0
        });
      }
    }

    const usageByProd = {};
    for (const ex of expandedLines) {
      usageByProd[ex.productId] = (usageByProd[ex.productId] || 0) + Number(ex.qty || 0);
    }
    for (const [pid, needQty] of Object.entries(usageByProd)) {
      const prod = products.find(p => p.id === pid);
      const avail = Number(prod?.stock?.[wh.id] || 0);
      if (avail < needQty) {
        throw new Error(`Insufficient stock of ${prod?.name || pid} in ${wh.name} (Have ${avail}, Need ${needQty})`);
      }
    }

    const delNo = Utils.genDocNo('DO');
    const dispatchItems = [];
    let batchCogs = 0;
    const batchBreakdown = [];

    for (const ex of expandedLines) {
      const soItem = sale.items[ex.lineIndex];
      if (!soItem) continue;
      const dq = Number(ex.qty || 0);
      const prod = products.find(p => p.id === ex.productId);
      const binObj = ex.binId ? bins.find(b => b.id === ex.binId) : null;

      const fRes = await FIFO.consume({
        productId: ex.productId,
        warehouseId: wh.id,
        qty: dq,
        fallbackCost: Number(prod?.cost || soItem.cost || 0)
      });
      batchCogs += fRes.totalCost;
      batchBreakdown.push(...fRes.breakdown);

      if (prod) {
        prod.stock = prod.stock || {};
        prod.stock[wh.id] = Math.max(0, Number(prod.stock[wh.id] || 0) - dq);
        if (binObj) this.adjustProductBinStock(prod, wh.id, binObj.id, -dq);
        await DB.save('products', prod);
      }

      if (!ex.fromBomName) {
        const alreadyDel = soItem.deliveredQty !== undefined ? Number(soItem.deliveredQty) : Number(soItem.qty || 0);
        soItem.deliveredQty = alreadyDel + dq;
      }
      soItem.fifoLineCost = Number(soItem.fifoLineCost || 0) + fRes.totalCost;

      dispatchItems.push({
        lineIndex: ex.lineIndex,
        productId: ex.productId,
        sku: prod?.sku || soItem.sku || '',
        name: prod?.name || soItem.name || '',
        fromBomName: ex.fromBomName || '',
        bomSetQty: ex.bomSetQty || 0,
        warehouseId: wh.id,
        warehouseName: wh.name,
        binId: binObj?.id || '',
        binCode: binObj?.code || '',
        qty: dq,
        cost: fRes.avgUnitCost || Number(prod?.cost || 0)
      });

      await this.logMovement({
        type: 'OUT',
        date,
        warehouseId: wh.id,
        warehouseName: wh.name,
        product: prod || { id: ex.productId, name: soItem.name },
        qty: dq,
        fromBin: binObj || 'UNASSIGNED',
        refType: 'SO',
        refDocNo: `${sale.invoiceNo} (${delNo})`,
        note: note || (ex.fromBomName ? `Exploded from BOM: ${ex.fromBomName} (${sale.customerName})` : `Dispatched to ${sale.customerName}`)
      });
    }

    for (const [idxStr, setsList] of Object.entries(bomSetsByLine)) {
      const soItem = sale.items[Number(idxStr)];
      if (!soItem || !setsList.length) continue;
      const setsSent = Math.min(...setsList);
      const alreadyDel = soItem.deliveredQty !== undefined ? Number(soItem.deliveredQty) : 0;
      soItem.deliveredQty = Math.min(Number(soItem.qty || 0), alreadyDel + Math.round(setsSent * 1000) / 1000);
    }

    const cust = customers.find(c => c.id === sale.customerId);
    const delivery = await DB.save('deliveries', {
      deliveryNo: delNo, trackingNo: `AWB${Date.now().toString().slice(-8)}`,
      date,
      refDocNo: sale.invoiceNo,
      customerName: sale.customerName || 'Walk-in',
      customerPhone: cust?.phone || '',
      address: sale.deliveryAddress || cust?.address || '',
      method: method || sale.deliveryMethod || 'Company Delivery Van',
      driverName: String(driverName || '').trim(),
      deliveryFee: 0,
      codAmount: Number(sale.dueAmount || 0),
      pieces: dispatchItems.reduce((a, x) => a + Number(x.qty || 0), 0),
      weightKg: 1,
      status: 'Dispatched',
      warehouseId: wh.id,
      items: dispatchItems,
      fifoCogs: batchCogs,
      fifoBreakdown: batchBreakdown,
      notes: note || `Dispatched via WMS (${wh.name})`
    });

    sale.deliveryStatus = calcDeliveryStatus(sale.items);
    sale.orderStage = 'Shipped';
    sale.fifoCogs = Number(sale.fifoCogs || 0) + batchCogs;
    sale.fifoBreakdown = [...(sale.fifoBreakdown || []), ...batchBreakdown];
    await DB.save('sales', sale);

    for (const pk of picklists) {
      if ((pk.refSaleId === sale.id || pk.refInvoiceNo === sale.invoiceNo) && pk.status !== 'Picked') {
        pk.status = 'Picked';
        await DB.save('picklists', pk);
      }
    }

    await Audit.log('WMS_SO_DISPATCHED', 'wms', `${sale.invoiceNo} -> ${delNo} (${wh.name})`);
    return { delivery, sale };
  },

  // 3. DIRECT LOCATION IN / OUT
  async directInOut({ type = 'IN', warehouseId, date = Utils.today(), productId, qty, binId = '', unitCost = 0, refDocNo = '', note = '' }) {
    BranchGuard.assertWarehouseAccess?.(warehouseId);
    const q = Math.abs(Number(qty || 0));
    if (!productId || q <= 0) throw new Error('Select a product and enter Qty > 0');

    const [products, warehouses, bins] = await Promise.all([
      DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('warehouseBins').catch(() => [])
    ]);
    const prod = products.find(p => p.id === productId);
    const wh = warehouses.find(w => w.id === warehouseId);
    if (!prod || !wh) throw new Error('Product or Warehouse not found');

    const binObj = binId ? bins.find(b => b.id === binId) : null;
    const isIn = type === 'IN';

    if (!isIn) {
      const avail = Number(prod.stock?.[wh.id] || 0);
      if (avail < q) throw new Error(`Insufficient On-Hand stock in ${wh.name} (Have ${avail})`);
    }

    prod.stock = prod.stock || {};
    prod.stock[wh.id] = Math.max(0, Number(prod.stock[wh.id] || 0) + (isIn ? q : -q));
    if (binObj) this.adjustProductBinStock(prod, wh.id, binObj.id, isIn ? q : -q);
    await DB.save('products', prod);

    const ref = String(refDocNo || '').trim() || Utils.genDocNo(isIn ? 'DIR-IN' : 'DIR-OUT');
    if (isIn) {
      await FIFO.addLayer({
        productId: prod.id,
        warehouseId: wh.id,
        qty: q,
        unitCost: Number(unitCost || prod.cost || 0),
        date,
        refNo: ref,
        source: 'WMS_DIRECT_IN'
      });
    } else {
      await FIFO.consume({
        productId: prod.id,
        warehouseId: wh.id,
        qty: q,
        fallbackCost: Number(prod.cost || 0)
      });
    }

    const log = await this.logMovement({
      type: isIn ? 'IN' : 'OUT',
      date,
      warehouseId: wh.id,
      warehouseName: wh.name,
      product: prod,
      qty: q,
      fromBin: isIn ? null : (binObj || 'UNASSIGNED'),
      toBin: isIn ? binObj : null,
      refType: 'DIRECT',
      refDocNo: ref,
      note: note || (isIn ? 'Direct Warehouse Receive' : 'Direct Warehouse Dispatch')
    });

    await Audit.log(`WMS_DIRECT_${type}`, 'wms', `${wh.name}: ${prod.sku} ${isIn ? '+' : '-'}${q}`);
    return log;
  },

  // 4. BIN-TO-BIN RELOCATION
  async moveBinToBin({ warehouseId, date = Utils.today(), productId, fromBinId = 'UNASSIGNED', toBinId, qty, note = '' }) {
    BranchGuard.assertWarehouseAccess?.(warehouseId);
    const q = Math.abs(Number(qty || 0));
    if (!productId || !toBinId || q <= 0) throw new Error('Select Product, Target Bin, and Qty > 0');
    if (fromBinId === toBinId) throw new Error('Source Bin and Target Bin must be different');

    const [products, warehouses, bins] = await Promise.all([
      DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('warehouseBins').catch(() => [])
    ]);
    const prod = products.find(p => p.id === productId);
    const wh = warehouses.find(w => w.id === warehouseId);
    const toBin = bins.find(b => b.id === toBinId);
    const fromBin = fromBinId === 'UNASSIGNED' ? 'UNASSIGNED' : bins.find(b => b.id === fromBinId);
    if (!prod || !wh || !toBin) throw new Error('Invalid product, warehouse, or target bin');

    const breakdown = this.getProductBinBreakdown(prod, wh.id, bins);
    const maxMovable = fromBinId === 'UNASSIGNED'
      ? breakdown.unassignedQty
      : this.getProductBinQty(prod, wh.id, fromBinId);

    if (q > maxMovable) {
      throw new Error(`Only ${maxMovable} unit(s) available in source ${fromBinId === 'UNASSIGNED' ? 'Unassigned Stock' : fromBin?.code || 'Bin'}`);
    }

    if (fromBinId !== 'UNASSIGNED') {
      this.adjustProductBinStock(prod, wh.id, fromBinId, -q);
    }
    this.adjustProductBinStock(prod, wh.id, toBin.id, q);
    await DB.save('products', prod);

    const log = await this.logMovement({
      type: 'MOVE',
      date,
      warehouseId: wh.id,
      warehouseName: wh.name,
      product: prod,
      qty: q,
      fromBin,
      toBin,
      refType: 'RELOCATE',
      refDocNo: `${fromBinId === 'UNASSIGNED' ? 'UNASSIGNED' : (fromBin?.code || '')} -> ${toBin.code}`,
      note: note || 'Bin relocation'
    });

    await Audit.log('WMS_BIN_MOVE', 'wms', `${wh.name}: ${prod.sku} x${q} -> ${toBin.code}`);
    return log;
  },

  printBinLabel(bin, companyName = 'SmartBiz ERP') {
    if (!bin) return;
    const area = document.getElementById('print-area');
    if (!area) return;

    let qrHtml = '';
    if (typeof window.qrcode === 'function') {
      const qr = window.qrcode(0, 'M');
      qr.addData(String(bin.code || ''));
      qr.make();
      qrHtml = qr.createSvgTag({ scalable: true, margin: 1 })
        .replace('<svg ', '<svg style="width:110px;height:110px;display:block;margin:6px auto;" ');
    }

    area.innerHTML = `
      <div style="width:90mm;margin:10mm auto;padding:5mm;border:2px solid #0f172a;border-radius:6px;text-align:center;">
        <div style="font-size:10px;font-weight:700;text-transform:uppercase;color:#475569;">${companyName} • ${bin.warehouseName || ''}</div>
        <div style="font-size:22px;font-weight:900;letter-spacing:0.05em;margin:3px 0;color:#0f172a;">${bin.code}</div>
        <div style="font-size:11px;color:#334155;margin-bottom:4px;">Zone: ${bin.zone || '-'} | Rack: ${bin.rack || '-'} | Shelf: ${bin.shelf || '-'} | Bin: ${bin.bin || '-'}</div>
        ${qrHtml || '<svg id="wms-bin-bc" style="margin:0 auto;display:block;"></svg>'}
      </div>`;

    if (!qrHtml && window.JsBarcode) {
      try { JsBarcode('#wms-bin-bc', bin.code, { format: 'CODE128', width: 2, height: 50, fontSize: 13 }); } catch (_) {}
    }
    setTimeout(() => window.print(), 160);
  },

  printDailySheet({ date, warehouseName, logs = [], settings = {} }) {
    const totalIn = logs.filter(l => l.type === 'IN').reduce((a, x) => a + Number(x.qty || 0), 0);
    const totalOut = logs.filter(l => l.type === 'OUT').reduce((a, x) => a + Number(x.qty || 0), 0);
    const totalMove = logs.filter(l => l.type === 'MOVE').reduce((a, x) => a + Number(x.qty || 0), 0);

    const bodyHTML = `
      <table>
        <thead>
          <tr><th>Time / Ref</th><th>Type</th><th>Product / SKU</th><th>Bin Route</th><th style="text-align:right;">Qty</th><th>Operator / Note</th></tr>
        </thead>
        <tbody>
          ${!logs.length
            ? '<tr><td colspan="6" style="text-align:center;">No warehouse movements recorded for this date.</td></tr>'
            : logs.map(l => `
                <tr>
                  <td><strong>${l.logNo}</strong><div style="font-size:10px;color:#64748b;">${(l.timestamp || '').slice(11, 16)} • ${l.refDocNo || '-'}</div></td>
                  <td style="font-weight:700;">${l.type}</td>
                  <td><strong>${l.productName}</strong><div style="font-size:10px;color:#64748b;">${l.sku || ''}</div></td>
                  <td>${l.fromBinCode || '-'} → ${l.toBinCode || '-'}</td>
                  <td style="text-align:right;font-weight:700;">${l.type === 'OUT' ? '-' : l.type === 'IN' ? '+' : ''}${l.qty}</td>
                  <td>${l.operatorName || '-'}${l.note ? `<div style="font-size:10px;color:#64748b;">${l.note}</div>` : ''}</td>
                </tr>`).join('')}
        </tbody>
      </table>`;

    Utils.printDocument({
      title: 'DAILY WAREHOUSE MOVEMENT SHEET',
      docNo: `WMS-${date}`,
      date,
      statusBadge: warehouseName.toUpperCase(),
      partyTitle: 'Location / Warehouse',
      partyName: warehouseName,
      partyMeta: `Total Movements: ${logs.length} | In: +${totalIn} | Out: -${totalOut} | Relocations: ${totalMove}`,
      bodyHTML,
      totalsHTML: `<div>Total Received (IN): <strong>+${totalIn}</strong></div><div>Total Dispatched (OUT): <strong>-${totalOut}</strong></div><div>Bin Moves: <strong>${totalMove}</strong></div>`,
      settings,
      forceA4: true
    });
  }
};
// === END OF wms-engine.js ===
