// Core merge logic. Works in the browser (window.ExcelMerger) and in Node (module.exports).
(function (root) {
  const MAX_NAME = 31; // Excel's sheet-name length limit
  const INVALID = /[\\\/\?\*\[\]:]/g; // characters Excel does not allow in sheet names

  function clean(s) {
    return String(s == null ? '' : s).replace(INVALID, '_').replace(/\s+/g, ' ').trim();
  }

  // "Report 2024.xlsx" -> "Report 2024"
  function baseFileName(fileName) {
    return clean(String(fileName || '').replace(/\.[^.]+$/, '')) || 'file';
  }

  // Builds "<file> <sheet>" that fits in maxLen characters.
  // The file part is shortened first, so the sheet name stays readable.
  function combine(filePart, sheetPart, maxLen) {
    const file = clean(filePart);
    const sheet = clean(sheetPart) || 'Sheet';
    if (!file) return sheet.slice(0, maxLen);
    const full = file + ' ' + sheet;
    if (full.length <= maxLen) return full;
    const room = maxLen - 1 - sheet.length; // space left for the file part
    if (room >= 6) return file.slice(0, room).trimEnd() + ' ' + sheet;
    // Sheet name itself is long: keep a short file prefix and cut the sheet name.
    const f = file.slice(0, Math.min(file.length, 8)).trimEnd();
    return (f + ' ' + sheet).slice(0, maxLen).trimEnd();
  }

  // Returns a sheet name unique among `used` (case-insensitive, like Excel).
  // "excel 1 A" -> "excel 1 A", then "excel 1 A(1)", "excel 1 A(2)", ...
  function uniqueName(filePart, sheetPart, used) {
    const first = combine(filePart, sheetPart, MAX_NAME);
    if (!used.has(first.toLowerCase())) {
      used.add(first.toLowerCase());
      return first;
    }
    for (let n = 1; ; n++) {
      const suffix = '(' + n + ')';
      const candidate = combine(filePart, sheetPart, MAX_NAME - suffix.length) + suffix;
      if (!used.has(candidate.toLowerCase())) {
        used.add(candidate.toLowerCase());
        return candidate;
      }
    }
  }

  // files: [{ name, buffer }] where buffer is an ArrayBuffer/Buffer of an .xlsx file.
  // options.prefixFileName (default true): name sheets "<file name> <sheet name>".
  // Returns { workbook, sheets: [{ file, from, to }] }
  async function mergeWorkbooks(ExcelJS, files, onProgress, options) {
    const prefix = !options || options.prefixFileName !== false;
    const out = new ExcelJS.Workbook();
    out.creator = 'Excel Merger';
    out.created = new Date();
    const used = new Set();
    const sheets = [];

    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      const src = new ExcelJS.Workbook();
      await src.xlsx.load(f.buffer);
      const filePart = prefix ? baseFileName(f.name) : '';

      // Keep the original tab order of each file
      const srcSheets = src.worksheets.slice().sort((a, b) => a.orderNo - b.orderNo);
      for (const ws of srcSheets) {
        const newName = uniqueName(filePart, ws.name, used);
        const target = out.addWorksheet(newName);
        const model = Object.assign({}, ws.model, {
          name: newName,
          id: target.id,
          orderNo: target.orderNo,
          mergeCells: ws.model.merges,
        });
        // Tables are workbook-scoped and may collide between files; drop them to stay safe.
        model.tables = [];
        target.model = model;
        target.name = newName;
        sheets.push({ file: f.name, from: ws.name, to: newName });
      }
      if (onProgress) onProgress(i + 1, files.length, f.name);
    }
    return { workbook: out, sheets };
  }

  const api = { uniqueName, combine, baseFileName, mergeWorkbooks };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ExcelMerger = api;
})(typeof window !== 'undefined' ? window : globalThis);
