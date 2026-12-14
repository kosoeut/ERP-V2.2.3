export const BranchGuard = {
  getAllowedIds() {
    const emp = window.ERP?.currentEmployee;
    if (!emp) return ['all'];
    const perms = emp.permissions || [];
    if (perms.includes('all')) return ['all'];
    const whs = emp.allowedWarehouses;
    if (!Array.isArray(whs) || !whs.length || whs.includes('all')) return ['all'];
    return whs.map(String);
  },

  isAllAllowed() {
    return this.getAllowedIds().includes('all');
  },

  filterWarehouses(warehouses = []) {
    if (this.isAllAllowed()) return warehouses;
    const allowed = this.getAllowedIds();
    const filtered = warehouses.filter(w => allowed.includes(String(w.id)));
    return filtered.length ? filtered : warehouses;
  },

  filterRecords(records = []) {
    if (this.isAllAllowed()) return records;
    const allowed = this.getAllowedIds();
    return records.filter(r => {
      if (!r) return false;
      if (r.warehouseId && allowed.includes(String(r.warehouseId))) return true;
      if (Array.isArray(r.items) && r.items.some(i => i.warehouseId && allowed.includes(String(i.warehouseId)))) return true;
      return !r.warehouseId;
    });
  },

  getDefaultWarehouseId(warehouses = []) {
    const scoped = this.filterWarehouses(warehouses);
    return scoped[0]?.id || warehouses[0]?.id || '';
  },

  assertWarehouseAccess(warehouseId) {
    if (!warehouseId || this.isAllAllowed()) return true;
    const allowed = this.getAllowedIds();
    if (!allowed.includes(String(warehouseId))) {
      throw new Error('You do not have permission to access this warehouse/branch.');
    }
    return true;
  }
};
// === END OF branch-guard.js ===