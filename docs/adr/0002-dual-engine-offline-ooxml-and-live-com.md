# Dual Engine (Offline OOXML + Windows Native COM) Over Office Add-ins

We ship a standalone Tauri desktop application combining two complementary engines — an offline OOXML engine for lossless file/batch editing and a native Windows COM Live Link engine (`GetActiveObject` + ROT + `SAFEARRAY`) for active Excel/WPS sessions — rather than building an Office.js, VSTO, or WPS add-in.

## Considered Options

- **Office.js / VSTO / WPS JS Add-in**: Embedded inside the spreadsheet UI, but Excel and WPS have incompatible add-in ecosystems, WPS Personal lacks VBA by default, and add-ins cannot batch-audit closed folders or strip orphaned `xl/externalLinks` XML registrations.
- **Offline-only tool**: 100% cross-app and batch-capable, but cannot see unsaved edits in an open workbook, sync immediately into an open window, or jump the cursor to referenced cells.
- **Dual engine inside one desktop app (chosen)**: Live Link handles real-time navigation, selection-to-name creation, and in-memory edits on open Excel/WPS workbooks (including `.xls`/`.xlsb`), while the offline OOXML engine handles batch folder audits, L2 chart/pivot/control inspection, and orphan external link eradication.

## Consequences

- Works with both Microsoft Excel and WPS Spreadsheets without installing fragile add-ins or requiring VBA macros.
- Live Link changes stay strictly in application memory until the user explicitly saves, preserving "close without saving" as a zero-risk rollback path.
- Core formula tokenization logic exists in both TypeScript (`src/core/formulaTokenizer.ts`) and Rust (`src-tauri/src/live_com.rs`) so both engines respect string literals, structured table references, and 3-way scope transitions consistently.
