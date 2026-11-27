# 表格名称管理器 / Sheet Name Manager

Domain vocabulary for inspecting, auditing, refactoring, and cleaning Defined Names in Microsoft Excel and WPS Spreadsheets workbooks.

## Language

### Core Entities

**Workbook**:
A spreadsheet file (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, or a live open workbook) containing worksheets, Defined Names, formulas, and optional external references.
_Avoid_: Spreadsheet, document, file (when referring to the logical container)

**Defined Name**:
A named identifier stored in a Workbook that resolves to a cell range, constant value, or formula expression (including `LAMBDA` functions).
_Avoid_: Tag, bookmark, label, named range (too narrow — excludes constants and formulas)

**Built-in Name**:
A reserved Defined Name managed by Excel or WPS itself (including `_xlnm.*` print/filter names and `_xlfn.*` / `_xlpm.*` / `_xlws.*` engine compatibility names) that is protected from accidental deletion by default.
_Avoid_: System tag, internal variable

**Scope**:
The visibility boundary of a Defined Name — either Workbook-level (globally visible across all sheets) or Worksheet-level (local to a single sheet).
_Avoid_: Namespace, context, level

**Scope Shadowing**:
The resolution rule where an unqualified Defined Name inside a worksheet binds to that worksheet's local Defined Name before falling back to a Workbook-level Defined Name with the same identifier.
_Avoid_: Override, name hiding

### Diagnostics & External References

**Broken Name**:
A Defined Name whose formula contains an Excel error literal (`#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, etc.) or whose Scope references a non-existent worksheet index.
_Avoid_: Corrupted tag, dead link

**External Link**:
A Workbook-level registration pointing to another spreadsheet file, referenced inside formulas by a 1-based bracket index (e.g. `[1]Sheet1!$A$1`).
_Avoid_: Remote file, cross-file shortcut

**Orphan External Link**:
An External Link registration that remains stored in the Workbook even though zero formulas, Defined Names, charts, controls, or pivots still reference its index — often causing unwanted "Update Links" prompts on open.
_Avoid_: Ghost link, leftover link

**Unused Name**:
A non-built-in Defined Name that has zero incoming references across all scanned Workbook locations (cells, Defined Names, validations, conditional formats, sparklines, charts, controls, query tables, and pivots).
_Avoid_: Dead name, orphan name

**Hidden Name**:
A Defined Name marked non-visible (`hidden="1"` / `Visible=False`) so native Excel and WPS Name Manager dialogs conceal it while it continues to travel with copied sheets.
_Avoid_: Invisible tag, secret name

### Operations & Modes

**Reverse Reference Lookup**:
Scanning a Workbook to locate every formula, chart, validation, control, query table, or pivot source that consumes a given Defined Name.
_Avoid_: Usage search, find all

**Inline Replacement**:
Deleting a referenced Defined Name safely by substituting its underlying range, constant, or parenthesized formula expression directly into every consuming formula first, avoiding `#NAME?` errors.
_Avoid_: Unfold, expand and delete, dereference

**Surgical Write**:
Modifying only the specific XML parts affected by Defined Name edits inside a Workbook archive while copying all untouched parts (styles, media, pivot caches, VBA macros) byte-for-byte.
_Avoid_: Repack, rebuild

**Live Link**:
Direct real-time attachment to an already-running Microsoft Excel or WPS Spreadsheets session, enabling range selection jumps and in-memory edits without auto-overwriting disk files.
_Avoid_: Plugin mode, add-in mode
