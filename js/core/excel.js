import { Utils } from './utils.js';

const PRESET_FIELDS = {
  products: [
    'SKU', 'Name', 'Barcode', 'Category', 'Unit', 'Cost', 'Price',
    'ReorderLevel', 'Stock', 'Warehouse', 'ImageUrl', 'Description'
  ],
  customers: [
    'Code', 'Name', 'Phone', 'Email', 'Address', 'PriceTier',
    'CreditLimit', 'MemberCode', 'PointsBalance', 'Note'
  ],
  suppliers: [
    'Code', 'Name', 'Contact', 'Phone', 'Email', 'Address', 'Note'
  ],
  sales: [
    'Date', 'SKU', 'ProductName', 'Customer', 'Warehouse', 'Qty', 'Price'
  ],
  purchases: [
    'Date', 'SKU', 'ProductName', 'Supplier', 'Warehouse', 'Qty', 'Cost'
  ],
  users: [
    'Name', 'Email', 'Phone', 'Tier', 'Department', 'CommissionPct'
  ],
  categories: [
    'Layer1', 'Layer2', 'Layer3'
  ],
  warehouses: [
    'Code', 'Name', 'Location', 'Phone'
  ],
  expenses: [
    'Date', 'Category', 'Amount', 'PaymentMethod', 'Note'
  ],
  generic: [
    'Code', 'Name', 'SKU', 'ProductName', 'Qty', 'Price', 'Cost',
    'Date', 'Phone', 'Email', 'Address', 'Warehouse', 'Customer', 'Supplier', 'Note'
  ]
};

const NUMERIC_FIELDS = new Set([
  'Cost', 'Price', 'Qty', 'Stock', 'ReorderLevel',
  'CreditLimit', 'PointsBalance', 'CommissionPct', 'Amount', 'Layer'
]);

const ALIAS_MAP = {
  sku: 'SKU', itemcode: 'SKU', productcode: 'SKU', partno: 'SKU',
  name: 'Name', itemname: 'Name', title: 'Name',
  productname: 'ProductName', product: 'ProductName', item: 'ProductName', description: 'Description',
  barcode: 'Barcode', qr: 'Barcode', qrcode: 'Barcode', ean: 'Barcode',
  category: 'Category', cat: 'Category', group: 'Category',
  unit: 'Unit', uom: 'Unit',
  cost: 'Cost', unitcost: 'Cost', costprice: 'Cost', purchaseprice: 'Cost', buyprice: 'Cost',
  price: 'Price', unitprice: 'Price', sellingprice: 'Price', saleprice: 'Price',
  qty: 'Qty', quantity: 'Qty', count: 'Qty',
  stock: 'Stock', onhand: 'Stock', openingstock: 'Stock', balance: 'Stock',
  reorder: 'ReorderLevel', reorderlevel: 'ReorderLevel', minstock: 'ReorderLevel',
  warehouse: 'Warehouse', location: 'Warehouse', branch: 'Warehouse', wh: 'Warehouse',
  customer: 'Customer', customername: 'Customer', client: 'Customer', buyer: 'Customer',
  supplier: 'Supplier', suppliername: 'Supplier', vendor: 'Supplier',
  contact: 'Contact', contactperson: 'Contact',
  phone: 'Phone', tel: 'Phone', mobile: 'Phone', phoneno: 'Phone',
  email: 'Email', mail: 'Email',
  address: 'Address', addr: 'Address',
  code: 'Code', id: 'Code',
  date: 'Date', orderdate: 'Date',
  note: 'Note', notes: 'Note', remark: 'Note', remarks: 'Note',
  tier: 'Tier', role: 'Tier', pricetier: 'PriceTier',
  department: 'Department', dept: 'Department',
  commission: 'CommissionPct', commissionpct: 'CommissionPct',
  creditlimit: 'CreditLimit', membercode: 'MemberCode', points: 'PointsBalance', pointsbalance: 'PointsBalance',
  layer1: 'Layer1', layer2: 'Layer2', layer3: 'Layer3', layer: 'Layer',
  amount: 'Amount', paymentmethod: 'PaymentMethod'
  imageurl: 'ImageUrl', image: 'ImageUrl', photo: 'ImageUrl', photourl: 'ImageUrl', img: 'ImageUrl',
};

// Cross-field fallback groups so any module reading r.name / r.Name / r.SellingPrice gets the mapped value
const READ_FALLBACKS = {
  name: ['Name', 'ProductName'],
  productname: ['ProductName', 'Name'],
  sku: ['SKU', 'Code'],
  code: ['Code', 'SKU'],
  price: ['Price', 'SellingPrice'],
  sellingprice: ['Price'],
  unitprice: ['Price'],
  cost: ['Cost', 'CostPrice'],
  costprice: ['Cost'],
  unitcost: ['Cost'],
  stock: ['Stock', 'Qty'],
  openingstock: ['Stock', 'Qty'],
  qty: ['Qty', 'Stock'],
  reorderlevel: ['ReorderLevel', 'MinStock'],
  minstock: ['ReorderLevel'],
  warehouse: ['Warehouse', 'Location'],
  location: ['Location', 'Warehouse', 'Address'],
  note: ['Note', 'Description']
};

function normKey(str) {
  return String(str || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
}

function detectPresetKey(hint = '') {
  const combined = `${hint || ''} ${document.getElementById('page-title')?.textContent || ''}`.toLowerCase();
  if (combined.includes('product') || combined.includes('stock') || combined.includes('inventory')) return 'products';
  if (combined.includes('customer') || combined.includes('member')) return 'customers';
  if (combined.includes('supplier')) return 'suppliers';
  if (combined.includes('purchase') || combined.includes('po_')) return 'purchases';
  if (combined.includes('sale') || combined.includes('so_')) return 'sales';
  if (combined.includes('user') || combined.includes('employee')) return 'users';
  if (combined.includes('categor')) return 'categories';
  if (combined.includes('warehouse')) return 'warehouses';
  if (combined.includes('expense')) return 'expenses';
  return 'generic';
}

function cleanValue(targetKey, val) {
  if (val === null || val === undefined) return '';
  if (NUMERIC_FIELDS.has(targetKey)) {
    if (typeof val === 'number') return val;
    const stripped = String(val).replace(/,/g, '').trim();
    if (stripped !== '' && !Number.isNaN(Number(stripped))) return Number(stripped);
    return stripped;
  }
  return typeof val === 'string' ? val.trim() : val;
}

function wrapSmartRow(rawObj) {
  const normIndex = {};
  for (const k of Object.keys(rawObj)) {
    normIndex[normKey(k)] = k;
  }
  return new Proxy(rawObj, {
    get(target, prop, receiver) {
      if (typeof prop !== 'string' || prop in target) {
        return Reflect.get(target, prop, receiver);
      }
      const nk = normKey(prop);
      if (normIndex[nk]) return target[normIndex[nk]];
      const alts = READ_FALLBACKS[nk];
      if (alts) {
        for (const alt of alts) {
          if (alt in target && target[alt] !== '') return target[alt];
          const altNk = normKey(alt);
          if (normIndex[altNk] && target[normIndex[altNk]] !== '') return target[normIndex[altNk]];
        }
      }
      return undefined;
    }
  });
}

function flattenRowForExport(row) {
  const out = {};
  for (const [k, v] of Object.entries(row || {})) {
    if (v === null || v === undefined) {
      out[k] = '';
    } else if (Array.isArray(v)) {
      out[k] = v.map(x => (typeof x === 'object' ? (x.name || x.sku || x.code || JSON.stringify(x)) : x)).join(', ');
    } else if (typeof v === 'object') {
      out[k] = Object.entries(v).map(([sk, sv]) => `${sk}:${sv}`).join(' | ');
    } else {
      out[k] = v;
    }
  }
  return out;
}

function exportCsvFallback(rows, filename, headerOverride = null) {
  const keys = headerOverride || [...new Set(rows.flatMap(r => Object.keys(r)))];
  const esc = (val) => {
    const s = String(val ?? '');
    return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const csv = '\uFEFF' + [
    keys.map(esc).join(','),
    ...rows.map(r => keys.map(k => esc(r[k])).join(','))
  ].join('\r\n');

  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename.replace(/\.xlsx$/i, '.csv');
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 500);
}

function parseCsvText(text) {
  const clean = String(text || '').replace(/^\uFEFF/, '');
  const lines = [];
  let row = [], cell = '', inQuotes = false;

  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    const next = clean[i + 1];
    if (inQuotes) {
      if (ch === '"' && next === '"') { cell += '"'; i++; }
      else if (ch === '"') { inQuotes = false; }
      else { cell += ch; }
    } else {
      if (ch === '"') { inQuotes = true; }
      else if (ch === ',') { row.push(cell.trim()); cell = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && next === '\n') i++;
        row.push(cell.trim());
        if (row.some(c => c !== '')) lines.push(row);
        row = []; cell = '';
      } else { cell += ch; }
    }
  }
  row.push(cell.trim());
  if (row.some(c => c !== '')) lines.push(row);
  if (lines.length < 2) return [];

  const headers = lines[0].map((h, i) => h || `Column_${i + 1}`);
  return lines.slice(1).map(cols => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = cols[i] ?? ''; });
    return obj;
  });
}

function autoMatchTarget(excelHeader, targetFields) {
  const n = normKey(excelHeader);
  if (!n) return '';
  const exact = targetFields.find(f => normKey(f) === n);
  if (exact) return exact;
  const alias = ALIAS_MAP[n];
  if (alias && targetFields.includes(alias)) return alias;
  if (alias) return alias;
  return excelHeader.trim();
}

export const ExcelTool = {
  exportTemplate(presetKey = '', filename = '') {
    const key = presetKey || detectPresetKey(filename);
    const headers = PRESET_FIELDS[key] || PRESET_FIELDS.generic;
    const safeName = filename || `Template_${key}_${Utils.today()}.xlsx`;

    if (window.XLSX && window.XLSX.utils) {
      const ws = window.XLSX.utils.aoa_to_sheet([headers]);
      ws['!cols'] = headers.map(h => ({ wch: Math.max(15, h.length + 4) }));
      const wb = window.XLSX.utils.book_new();
      window.XLSX.utils.book_append_sheet(wb, ws, key.slice(0, 31));
      window.XLSX.writeFile(wb, safeName);
      Utils.toast(`ဒေတာမရှိသေး၍ ${key.toUpperCase()} Column Template (${safeName}) ထုတ်ပေးလိုက်ပါပြီ။`, 'info');
    } else {
      exportCsvFallback([], safeName, headers);
      Utils.toast(`CSV Column Template (${safeName}) ထုတ်ပေးလိုက်ပါပြီ။`, 'info');
    }
  },

  exportJSON(data = [], filename = 'export.xlsx', sheetName = 'Data') {
    try {
      const safeName = filename || `Export_${Utils.today()}.xlsx`;

      // If no records exist yet, export an Excel template with matching column headers
      if (!Array.isArray(data) || !data.length) {
        const preset = detectPresetKey(`${sheetName} ${safeName}`);
        return this.exportTemplate(preset, safeName);
      }

      const flat = data.map(flattenRowForExport);
      if (window.XLSX && window.XLSX.utils) {
        const ws = window.XLSX.utils.json_to_sheet(flat);
        const cols = Object.keys(flat[0] || {});
        ws['!cols'] = cols.map(h => ({ wch: Math.max(14, h.length + 4) }));
        const wb = window.XLSX.utils.book_new();
        window.XLSX.utils.book_append_sheet(wb, ws, String(sheetName || 'Data').slice(0, 31));
        window.XLSX.writeFile(wb, safeName);
        Utils.toast(`Exported ${flat.length} row(s) to ${safeName}`);
      } else {
        exportCsvFallback(flat, safeName);
        Utils.toast(`CSV ဖိုင်အဖြစ် Export ထုတ်ပေးလိုက်ပါသည် (${flat.length} rows)`, 'info');
      }
    } catch (err) {
      console.error('Excel export error:', err);
      Utils.toast(`Export failed: ${err.message}`, 'error');
    }
  },

  importFile(file, onMappedRows, options = {}) {
    if (!file) return;
    document.querySelectorAll('input[type="file"]').forEach(inp => {
      if (inp.files?.[0] === file) {
        setTimeout(() => { try { inp.value = ''; } catch (_) {} }, 100);
      }
    });

    const isCsv = /\.csv$/i.test(file.name);
    const reader = new FileReader();

    reader.onerror = () => Utils.toast('ဖိုင်ဖတ်ရာတွင် အမှားဖြစ်နေပါသည်။', 'error');
    reader.onload = (e) => {
      try {
        let rawRows = [];
        if (isCsv && !window.XLSX) {
          rawRows = parseCsvText(e.target.result);
        } else if (window.XLSX) {
          const wb = window.XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
          const firstSheet = wb.SheetNames[0];
          if (!firstSheet) return Utils.toast('Excel ဖိုင်ထဲတွင် Sheet မတွေ့ပါ။', 'error');
          rawRows = window.XLSX.utils.sheet_to_json(wb.Sheets[firstSheet], { defval: '' });
        } else {
          return Utils.toast('Excel (.xlsx) ဖတ်ရန် SheetJS library မရှိပါ။ CSV ဖိုင်အဖြစ် ပြောင်းတင်ပါ။', 'error');
        }

        rawRows = rawRows.filter(r => Object.values(r).some(v => String(v ?? '').trim() !== ''));
        if (!rawRows.length) {
          return Utils.toast('ဖိုင်ထဲတွင် Import လုပ်စရာ ဒေတာအတန်း မတွေ့ပါ။', 'error');
        }

        this.openMappingModal(rawRows, file.name, onMappedRows, options);
      } catch (err) {
        console.error('Excel parse error:', err);
        Utils.toast(`ဖိုင်ဖတ်မရပါ: ${err.message}`, 'error');
      }
    };

    if (isCsv && !window.XLSX) reader.readAsText(file, 'UTF-8');
    else reader.readAsArrayBuffer(file);
  },

  openMappingModal(rawRows, fileName, onMappedRows, options = {}) {
    const excelHeaders = [...new Set(rawRows.flatMap(r => Object.keys(r)))];
    let presetKey = options.preset || detectPresetKey(fileName);

    const getTargets = () => {
      const base = options.targetFields || PRESET_FIELDS[presetKey] || PRESET_FIELDS.generic;
      return [...new Set([...base, ...PRESET_FIELDS.generic])];
    };

    const buildBody = () => {
      const targets = getTargets();
      const previewRows = rawRows.slice(0, 3);

      return `
        <div class="space-y-3.5 text-xs">
          <div class="p-3 rounded-xl bg-blue-50 border border-blue-200 flex flex-wrap justify-between items-center gap-2">
            <div>
              <div class="font-bold text-blue-900"><i class="fa-solid fa-file-excel text-emerald-600 mr-1.5"></i>${fileName}</div>
              <div class="text-[11px] text-blue-700 mt-0.5">တွေ့ရှိသည့် အတန်း: <strong>${rawRows.length} rows</strong> • Column: <strong>${excelHeaders.length} ခု</strong></div>
            </div>
            <div class="flex flex-wrap items-center gap-1.5">
              <label class="font-semibold text-blue-900">Import Type:</label>
              <select id="xls-preset-sel" class="input-field text-xs py-1 w-32 bg-white">
                <option value="products" ${presetKey === 'products' ? 'selected' : ''}>Products</option>
                <option value="customers" ${presetKey === 'customers' ? 'selected' : ''}>Customers</option>
                <option value="suppliers" ${presetKey === 'suppliers' ? 'selected' : ''}>Suppliers</option>
                <option value="sales" ${presetKey === 'sales' ? 'selected' : ''}>Sales Orders</option>
                <option value="purchases" ${presetKey === 'purchases' ? 'selected' : ''}>Purchase Orders</option>
                <option value="users" ${presetKey === 'users' ? 'selected' : ''}>Users</option>
                <option value="categories" ${presetKey === 'categories' ? 'selected' : ''}>Categories</option>
                <option value="warehouses" ${presetKey === 'warehouses' ? 'selected' : ''}>Warehouses</option>
                <option value="generic" ${presetKey === 'generic' ? 'selected' : ''}>Generic / Other</option>
              </select>
              <button type="button" id="btn-xls-dl-tpl" class="btn-secondary text-[11px] py-1 px-2 bg-white">
                <i class="fa-solid fa-download text-emerald-600"></i> Template
              </button>
            </div>
          </div>

          <div class="border rounded-xl overflow-hidden">
            <div class="px-3 py-2 bg-slate-100 border-b font-bold text-slate-700">
              Column Heading Mapping (Excel ခေါင်းစဉ် → ERP Field တွဲချိတ်ပါ)
            </div>
            <div class="max-h-60 overflow-y-auto divide-y">
              ${excelHeaders.map((h, idx) => {
                const suggested = autoMatchTarget(h, targets);
                const sample = String(rawRows[0]?.[h] ?? '').slice(0, 40);
                const isCustom = suggested && !targets.includes(suggested);
                return `
                  <div class="p-2.5 flex flex-wrap sm:flex-nowrap items-center justify-between gap-2 hover:bg-slate-50">
                    <div class="min-w-0 flex-1">
                      <div class="font-bold text-slate-800 truncate">${h}</div>
                      <div class="text-[10px] text-slate-400 truncate">Sample: ${sample || '(empty)'}</div>
                    </div>
                    <i class="fa-solid fa-arrow-right text-slate-300 hidden sm:inline"></i>
                    <div class="w-full sm:w-56 shrink-0">
                      <select data-xls-map="${idx}" class="input-field text-xs py-1 font-semibold">
                        <option value="__SKIP__">-- Skip (မသွင်းပါ) --</option>
                        ${targets.map(t => `<option value="${t}" ${suggested === t ? 'selected' : ''}>${t}</option>`).join('')}
                        ${isCustom ? `<option value="${h}" selected>Keep: "${h}"</option>` : `<option value="${h}">Keep Original: "${h}"</option>`}
                      </select>
                    </div>
                  </div>`;
              }).join('')}
            </div>
          </div>

          <div class="border rounded-xl overflow-x-auto">
            <div class="px-3 py-1.5 bg-slate-50 border-b text-[11px] font-bold text-slate-600">Preview (ပထမ ၃ ကြောင်း)</div>
            <table class="w-full text-[11px] text-left">
              <thead class="bg-slate-50 border-b text-slate-500">
                <tr>${excelHeaders.map(h => `<th class="p-2 whitespace-nowrap">${h}</th>`).join('')}</tr>
              </thead>
              <tbody class="divide-y">
                ${previewRows.map(r => `<tr>${excelHeaders.map(h => `<td class="p-2 whitespace-nowrap max-w-[140px] truncate">${r[h] ?? ''}</td>`).join('')}</tr>`).join('')}
              </tbody>
            </table>
          </div>

          <div class="flex justify-end gap-2 pt-2 border-t">
            <button type="button" onclick="window.ERP?.closeModal?.()" class="btn-secondary">Cancel</button>
            <button type="button" id="btn-xls-confirm" class="btn-primary">
              <i class="fa-solid fa-file-import"></i> Confirm &amp; Import (${rawRows.length} rows)
            </button>
          </div>
        </div>
      `;
    };

    const mountModal = () => {
      Utils.openModal('Excel Column Heading Mapping', buildBody(), 'xl');

      document.getElementById('xls-preset-sel').onchange = (e) => {
        presetKey = e.target.value;
        mountModal();
      };

      document.getElementById('btn-xls-dl-tpl').onclick = () => {
        this.exportTemplate(presetKey);
      };

      document.getElementById('btn-xls-confirm').onclick = async () => {
        const btn = document.getElementById('btn-xls-confirm');
        const mapping = {};
        document.querySelectorAll('[data-xls-map]').forEach(sel => {
          const origHeader = excelHeaders[Number(sel.dataset.xlsMap)];
          const targetKey = sel.value;
          if (targetKey && targetKey !== '__SKIP__') {
            mapping[origHeader] = targetKey;
          }
        });

        if (!Object.keys(mapping).length) {
          return Utils.toast('အနည်းဆုံး Column ၁ ခုကို ERP Field နှင့် တွဲချိတ်ပေးပါ။', 'error');
        }

        const mappedRows = rawRows.map(r => {
          const obj = {};
          for (const [origH, targetK] of Object.entries(mapping)) {
            obj[targetK] = cleanValue(targetK, r[origH]);
          }
          return wrapSmartRow(obj);
        });

        btn.disabled = true;
        btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Importing ${mappedRows.length} rows...`;

        try {
          if (typeof onMappedRows === 'function') {
            await onMappedRows(mappedRows);
          }
          Utils.closeModal();
          Utils.toast(`Import ပြီးစီးပါပြီ (${mappedRows.length} rows processed)!`);
        } catch (err) {
          console.error('Import callback error:', err);
          btn.disabled = false;
          btn.innerHTML = `<i class="fa-solid fa-file-import"></i> Confirm &amp; Import (${rawRows.length} rows)`;
          Utils.toast(`Import error: ${err.message}`, 'error');
        }
      };
    };

    mountModal();
  }
};
// === END OF excel.js ===
