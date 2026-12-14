import { Utils } from './utils.js';

export const ExcelTool = {
  exportJSON(data, filename = 'export.xlsx', sheetName = 'Data') {
    if (!window.XLSX) return Utils.toast('Excel library not loaded', 'error');
    const safeData = data && data.length ? data : [{ Notice: 'No records found' }];
    const ws = XLSX.utils.json_to_sheet(safeData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
    XLSX.writeFile(wb, filename);
    Utils.toast(`Exported ${filename}`);
  },

  exportMultiSheet(sheetsMap, filename = 'ERP_Report.xlsx') {
    if (!window.XLSX) return Utils.toast('Excel library not loaded', 'error');
    const wb = XLSX.utils.book_new();
    Object.entries(sheetsMap).forEach(([name, rows]) => {
      const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ Notice: 'Empty' }]);
      XLSX.utils.book_append_sheet(wb, ws, name.slice(0, 31));
    });
    XLSX.writeFile(wb, filename);
    Utils.toast(`Exported ${filename}`);
  },

  importFile(file, callback) {
    if (!file) return;
    if (!window.XLSX) return Utils.toast('Excel library not loaded', 'error');
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
        await callback(rows);
        Utils.toast(`Imported ${rows.length} rows successfully!`);
      } catch (err) {
        Utils.toast('Invalid Excel/CSV format', 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  }
};