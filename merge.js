// Core merge logic. Works in the browser (window.ExcelMerger) and in Node (module.exports).
(function (root) {
  const MAX_NAME = 31; // Excel's sheet-name length limit
  const INVALID = /[\\\/\?\*\[\]:]/g; // characters Excel does not allow in sheet names

  // Returns a sheet name that is unique (case-insensitive, like Excel) among `used`.
  // "A" -> "A", then "A(1)", "A(2)", ...
  function uniqueName(name, used) {
    let base = String(name || 'Sheet').replace(INVALID, '_').trim() || 'Sheet';
    base = base.slice(0, MAX_NAME);
    if (!used.has(base.toLowerCase())) {
      used.add(base.toLowerCase());
      return base;
    }
    for (let n = 1; ; n++) {
      const suffix = '(' + n + ')';
      const candidate = base.slice(0, MAX_NAME - suffix.length) + suffix;
      if (!used.has(candidate.toLowerCase())) {
        used.add(candidate.toLowerCase());
        return candidate;
      }
    }
  }

  // files: [{ name, buffer }] where buffer is an ArrayBuffer/Buffer of an .xlsx file.
  // Returns { workbook, sheets: [{ file, from, to }] }
  async function mergeWorkbooks(ExcelJS, files, onProgress) {
    const out = new ExcelJS.Workbook();
    out.creator = 'Excel Merger';
    out.created = new Date();
    const used = new Set();
    const sheets = [];

    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      const src = new ExcelJS.Workbook();
      await src.xlsx.load(f.buffer);

      // Keep the original tab order of each file
      const srcSheets = src.worksheets.slice().sort((a, b) => a.orderNo - b.orderNo);
      for (const ws of srcSheets) {
        const newName = uniqueName(ws.name, used);
        const target = out.addWorksheet(newName);
        const model = Object.assign({}, ws.model, {
          name: newName,
          id: target.id,
          orderNo: target.orderNo,
          mergeCells: ws.model.merges,
        });
        // Defined names / tables are workbook-scoped and may collide; drop tables to stay safe.
        model.tables = [];
        target.model = model;
        target.name = newName;
        sheets.push({ file: f.name, from: ws.name, to: newName });
      }
      if (onProgress) onProgress(i + 1, files.length, f.name);
    }
    return { workbook: out, sheets };
  }

  const api = { uniqueName, mergeWorkbooks };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ExcelMerger = api;
})(typeof window !== 'undefined' ? window : globalThis);
