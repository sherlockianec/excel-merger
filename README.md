# Excel Merger

A small website that combines up to 100 Excel files into one workbook.

**Live site:** https://sherlockianec.github.io/excel-merger/

- Every sheet from every file is copied, keeping the order of the files and the order of the tabs in each file.
- Each sheet is named `<file name> <sheet name>`, e.g. `excel 1 A`. This can be turned off on the page.
- If a name is already used, the next copy gets a number: `excel 1 A`, `excel 1 A(1)`, `excel 1 A(2)`, …
- Excel allows only 31 characters in a sheet name, so long file names are shortened (the sheet name is kept as much as possible).
- Formatting, formulas, column widths and merged cells are kept for `.xlsx` / `.xlsm` files. `.xls` and `.csv` files are converted first, so only their values are kept.
- Everything runs in your browser. Files are never uploaded to a server.

| Files (in list order) | Sheets |
|------|--------|
| excel 1 | A, B, C |
| excel 2 | D, E |
| excel 3 | F, G, H, I, J |
| **Result** | excel 1 A, excel 1 B, excel 1 C, excel 2 D, excel 2 E, excel 3 F … excel 3 J |

| Files (in list order) | Sheets |
|------|--------|
| excel 1 (2 MB) | A, B |
| excel 1 (1 MB) | A, B |
| **Result** | excel 1 A, excel 1 B, excel 1 A(1), excel 1 B(1) |

Built with [ExcelJS](https://github.com/exceljs/exceljs) and [SheetJS](https://sheetjs.com/).
