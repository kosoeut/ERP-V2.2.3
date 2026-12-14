import { DB } from './db.js';
import { Utils } from './utils.js';

export const FIFO = {
  async addLayer({ productId, warehouseId, qty, unitCost = 0, date = null, refNo = '', source = 'PURCHASE' }) {
    const q = Number(qty || 0);
    if (!productId || !warehouseId || q <= 0) return null;
    return DB.save('fifoLayers', {
      productId,
      warehouseId,
      origQty: q,
      remQty: q,
      unitCost: Number(unitCost || 0),
      date: date || Utils.today(),
      refNo: String(refNo || ''),
      source: String(source || 'PURCHASE'),
      createdAt: new Date().toISOString()
    });
  },

  async consume({ productId, warehouseId, qty, fallbackCost = 0 }) {
    let need = Number(qty || 0);
    if (!productId || !warehouseId || need <= 0) {
      return { totalCost: 0, avgUnitCost: Number(fallbackCost || 0), breakdown: [] };
    }

    const allLayers = await DB.getAll('fifoLayers');
    const matching = allLayers
      .filter(l => l.productId === productId && l.warehouseId === warehouseId && Number(l.remQty || 0) > 0)
      .sort((a, b) => (a.date || '').localeCompare(b.date || '') || (a.createdAt || '').localeCompare(b.createdAt || ''));

    let totalCost = 0;
    const breakdown = [];

    for (const layer of matching) {
      if (need <= 0) break;
      const avail = Number(layer.remQty || 0);
      const take = Math.min(avail, need);
      if (take <= 0) continue;

      layer.remQty = +(avail - take).toFixed(4);
      await DB.save('fifoLayers', layer);

      const uCost = Number(layer.unitCost || 0);
      totalCost += take * uCost;
      breakdown.push({ layerId: layer.id, qty: take, unitCost: uCost, warehouseId });
      need = +(need - take).toFixed(4);
    }

    if (need > 0) {
      const fb = Number(fallbackCost || 0);
      totalCost += need * fb;
      breakdown.push({ layerId: null, qty: need, unitCost: fb, warehouseId, fallback: true });
    }

    const origQty = Number(qty || 1);
    return {
      totalCost: Math.round(totalCost),
      avgUnitCost: origQty > 0 ? totalCost / origQty : Number(fallbackCost || 0),
      breakdown
    };
  },

  async reverseConsumption(breakdown = []) {
    if (!Array.isArray(breakdown) || !breakdown.length) return;
    const allLayers = await DB.getAll('fifoLayers');
    for (const b of breakdown) {
      if (!b?.layerId || !Number(b.qty)) continue;
      const layer = allLayers.find(l => l.id === b.layerId);
      if (layer) {
        layer.remQty = +(Number(layer.remQty || 0) + Number(b.qty)).toFixed(4);
        await DB.save('fifoLayers', layer);
      }
    }
  },

  async removeByRef(refNo) {
    if (!refNo) return;
    const allLayers = await DB.getAll('fifoLayers');
    for (const l of allLayers.filter(x => x.refNo === refNo)) {
      await DB.remove('fifoLayers', l.id);
    }
  },

  async transfer({ productId, fromId, toId, qty, refNo = '', fallbackCost = 0, date = null }) {
    const res = await this.consume({ productId, warehouseId: fromId, qty, fallbackCost });
    const dt = date || Utils.today();
    for (const b of res.breakdown) {
      if (Number(b.qty) > 0) {
        await this.addLayer({
          productId,
          warehouseId: toId,
          qty: b.qty,
          unitCost: b.unitCost,
          date: dt,
          refNo,
          source: 'TRANSFER'
        });
      }
    }
    return res;
  },

  async getValuationReport() {
    const [products, warehouses, layers] = await Promise.all([
      DB.getAll('products'),
      DB.getAll('warehouses'),
      DB.getAll('fifoLayers')
    ]);

    const activeLayers = layers
      .filter(l => Number(l.remQty || 0) > 0)
      .sort((a, b) => (a.date || '').localeCompare(b.date || ''));

    let grandFifoValue = 0;

    const byProduct = products.map(p => {
      const pLayers = activeLayers.filter(l => l.productId === p.id);
      const stockQty = warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
      const layerQty = pLayers.reduce((s, l) => s + Number(l.remQty || 0), 0);
      const layerVal = pLayers.reduce((s, l) => s + (Number(l.remQty || 0) * Number(l.unitCost || 0)), 0);

      let fifoValue = layerVal;
      if (stockQty > layerQty) {
        fifoValue += (stockQty - layerQty) * Number(p.cost || 0);
      }
      const fifoAvgCost = stockQty > 0 ? fifoValue / stockQty : Number(p.cost || 0);
      const retailValue = stockQty * Number(p.price || 0);
      grandFifoValue += fifoValue;

      return {
        productId: p.id,
        sku: p.sku || '',
        name: p.name || '',
        qty: stockQty,
        fifoAvgCost,
        fifoValue,
        retailValue,
        layerCount: pLayers.length
      };
    });

    return {
      byProduct,
      activeLayers,
      grandFifoValue
    };
  }
};
// === END OF fifo.js ===