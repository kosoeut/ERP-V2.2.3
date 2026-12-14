import { DB } from './db.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';

function addMonths(dateStr, months) {
  const m = Number(months || 0);
  if (!dateStr || m <= 0) return '';
  const d = new Date(dateStr);
  d.setMonth(d.getMonth() + m);
  return d.toISOString().split('T')[0];
}

function daysBetween(fromStr, toStr) {
  if (!fromStr || !toStr) return null;
  const a = new Date(fromStr);
  const b = new Date(toStr);
  return Math.floor((b - a) / 86400000);
}

export const SerialEngine = {
  getExpiryState(rec) {
    if (!rec?.expiryDate) return { cls: 'bg-slate-100 text-slate-500', label: 'No Expiry' };
    const diff = daysBetween(Utils.today(), rec.expiryDate);
    if (diff < 0) return { cls: 'bg-rose-100 text-rose-700', label: `Expired (${rec.expiryDate})` };
    if (diff <= 30) return { cls: 'bg-amber-100 text-amber-800', label: `${diff}d left (${rec.expiryDate})` };
    return { cls: 'bg-emerald-100 text-emerald-700', label: rec.expiryDate };
  },

  getWarrantyState(rec) {
    if (!rec?.warrantyEnd) return { cls: 'bg-slate-100 text-slate-500', label: 'Not Started' };
    const diff = daysBetween(Utils.today(), rec.warrantyEnd);
    if (diff < 0) return { cls: 'bg-slate-200 text-slate-600', label: 'Expired' };
    return { cls: 'bg-emerald-100 text-emerald-700', label: `Active (${diff}d)` };
  },

  async getAlerts(withinDays = 30) {
    const serials = await DB.getAll('serials');
    const today = Utils.today();
    const expiredStock = [];
    const expiringStock = [];

    for (const s of serials) {
      if (s.status !== 'In Stock' || !s.expiryDate) continue;
      const diff = daysBetween(today, s.expiryDate);
      if (diff < 0) expiredStock.push(s);
      else if (diff <= withinDays) expiringStock.push(s);
    }
    return { expiredStock, expiringStock };
  },

  async registerBatch({ productId, warehouseId, batchNo = '', expiryDate = '', warrantyMonths = 0, note = '', serialNumbers = [] }) {
    const [products, warehouses, existing] = await Promise.all([
      DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('serials')
    ]);
    const prod = products.find(p => p.id === productId);
    const wh = warehouses.find(w => w.id === warehouseId);
    if (!prod) throw new Error('Product not found');

    const existingSet = new Set(existing.map(x => String(x.serialNo || '').trim().toLowerCase()));
    const created = [];

    for (const rawSn of serialNumbers) {
      const sn = String(rawSn || '').trim();
      if (!sn) continue;
      if (existingSet.has(sn.toLowerCase())) {
        throw new Error(`Duplicate serial number already exists: ${sn}`);
      }
      existingSet.add(sn.toLowerCase());
      const saved = await DB.save('serials', {
        serialNo: sn,
        productId: prod.id,
        productName: prod.name,
        sku: prod.sku || '',
        warehouseId: wh?.id || warehouseId || '',
        warehouseName: wh?.name || '',
        batchNo: String(batchNo || '').trim(),
        expiryDate: expiryDate || '',
        warrantyMonths: Number(warrantyMonths || 0),
        warrantyEnd: '',
        status: 'In Stock',
        saleInvoiceNo: '',
        customerName: '',
        soldDate: '',
        note: String(note || '').trim(),
        claims: []
      });
      created.push(saved);
    }

    if (created.length) {
      await Audit.log('SERIAL_BATCH_ADDED', 'inventory', `${prod.sku}: +${created.length} serial(s)`);
    }
    return created;
  },

  async assignToSale({ serialId, invoiceNo, customerName, soldDate, warrantyMonths }) {
    const list = await DB.getAll('serials');
    const rec = list.find(x => x.id === serialId);
    if (!rec) throw new Error('Serial record not found');
    const dt = soldDate || Utils.today();
    const wm = Number(warrantyMonths ?? rec.warrantyMonths ?? 0);
    rec.status = 'Sold';
    rec.saleInvoiceNo = String(invoiceNo || '').trim();
    rec.customerName = String(customerName || '').trim();
    rec.soldDate = dt;
    rec.warrantyMonths = wm;
    rec.warrantyEnd = wm > 0 ? addMonths(dt, wm) : '';
    await DB.save('serials', rec);
    await Audit.log('SERIAL_SOLD', 'inventory', `${rec.serialNo} -> ${rec.saleInvoiceNo}`);
    return rec;
  },

  async logWarrantyClaim({ serialId, issue, resolution = '', status = 'Claimed' }) {
    const list = await DB.getAll('serials');
    const rec = list.find(x => x.id === serialId);
    if (!rec) throw new Error('Serial record not found');
    rec.claims = rec.claims || [];
    rec.claims.push({
      date: Utils.today(),
      issue: String(issue || '').trim(),
      resolution: String(resolution || '').trim()
    });
    rec.status = status || 'Claimed';
    await DB.save('serials', rec);
    await Audit.log('SERIAL_CLAIM', 'inventory', `${rec.serialNo}: ${rec.status}`);
    return rec;
  }
};
// === END OF serial-engine.js ===