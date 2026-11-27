# Surgical OOXML Modification Over General Spreadsheet Libraries

We manipulate `.xlsx`/`.xlsm`/`.xltx`/`.xltm` archives directly at the ZIP/XML level (`fflate` + surgical text span replacement) instead of using full-workbook object libraries like `SheetJS`, `exceljs`, or `openpyxl`.

## Considered Options

- **Full-model spreadsheet libraries (`SheetJS` / `exceljs` / `openpyxl`)**: Parse the entire workbook into memory objects and re-serialize on save. Frequently drops or mutates pivot caches, `x14` extensions, slicer styles, WPS private XML attributes, or VBA macro binaries (`vbaProject.bin`).
- **Surgical ZIP + XML editing (chosen)**: Decode and rewrite only `xl/workbook.xml`, affected worksheet/chart XMLs, and external link relationship files; pass every untouched archive entry through byte-for-byte.

## Consequences

- Styles, charts, conditional formats, drawings, and VBA macros remain 100% intact across edits.
- We maintain our own lightweight Excel formula tokenizer and XML span scanner (`src/core/`), which also gives us exact control over `x14`/`xm:f` wrappers, `fullCalcOnLoad="1"`, and 1-based external link index remapping (`[2]` → `[1]`).
