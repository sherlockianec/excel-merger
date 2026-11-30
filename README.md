# Excel Merger

A small website that combines up to 50 Excel files into one workbook.

- Every sheet from every file is copied, keeping the order of the files and the order of the tabs in each file.
- If a sheet name is already used, the next copy gets a number: `A`, `A(1)`, `A(2)`, …
- Formatting, formulas, column widths and merged cells are kept for `.xlsx` / `.xlsm` files. `.xls` and `.csv` files are converted first, so only their values are kept.
- Everything runs in your browser. Files are never uploaded to a server.

Example:

| File | Sheets |
|------|--------|
| excel 1 | A, B |
| excel 2 | A, B |
| **Result** | A, B, A(1), B(1) |

Hosted with GitHub Pages. Built with [ExcelJS](https://github.com/exceljs/exceljs) and [SheetJS](https://sheetjs.com/).
