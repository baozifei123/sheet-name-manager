# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Commands

Package manager is `pnpm` (v10 in CI; Node 22). Rust crate lives in `src-tauri/`.

### Development & Build
- `pnpm install` — install JS dependencies
- `pnpm dev` — start Vite web preview (`http://localhost:1420`, browser fallback mode without COM/native dialogs)
- `pnpm tauri:dev` — start full Tauri v2 desktop app in dev mode
- `pnpm build` — type-check (`tsc`, strict with `noUnusedLocals`/`noUnusedParameters`) and build frontend to `dist/`
- `pnpm exec tauri build --no-bundle` — build standalone Windows executable (`src-tauri/target/release/sheet-name-manager.exe`)
- `pnpm tauri:build` — build NSIS installer

### Tests & Linting (all run in `.github/workflows/ci.yml`)
- `pnpm test` — run Vitest suite once (`tests/**/*.test.ts`, Node environment)
- `pnpm test:watch` — run Vitest in watch mode
- `pnpm exec vitest run tests/core.test.ts -t "<pattern>"` — run a single TypeScript test or describe block
- `cargo test --manifest-path src-tauri/Cargo.toml` — run Rust unit tests
- `cargo test --manifest-path src-tauri/Cargo.toml <test_name>` — run a single Rust test (e.g. `splits_com_names_with_quotes_and_scopes`)
- `cargo clippy --manifest-path src-tauri/Cargo.toml --all-targets -- -D warnings` — Rust lint check (CI treats all warnings as errors)

### Versioning & Release
- `pnpm bump <x.y.z>` — runs `scripts/bump-version.mjs` to synchronize version across `package.json`, `src-tauri/Cargo.toml`, `src-tauri/tauri.conf.json`, and `src-tauri/Cargo.lock`. CI fails if these diverge. `__APP_VERSION__` is injected from `package.json` by `vite.config.ts`.
- Pushing a `v*` git tag triggers `.github/workflows/release.yml`, which verifies the tag matches `package.json`, runs TS + Rust tests, builds `--no-bundle`, generates `SHA256SUMS.txt`, and extracts release notes from the matching `## [x.y.z]` section of `CHANGELOG.md`.
- Binary outputs (`.exe`, `release/`, `src-tauri/target/`) are gitignored and must not be committed. Conventional Commits are used; `main` stays releasable with short `feat/*`, `fix/*`, `docs/*` branches.

## Architecture

Sheet Name Manager (`表格名称管理器`) is a Tauri v2 + React 19 + TypeScript + Tailwind CSS v4 desktop app for inspecting, refactoring, and cleaning Defined Names in Microsoft Excel and WPS Spreadsheets. Architectural decisions are recorded in `docs/adr/` and canonical domain terms in `GLOSSARY.md` (use *Defined Name*, *Scope Shadowing*, *Orphan External Link*, *Inline Replacement*, *Surgical Write*, *Live Link*).

### Dual-Engine Design (`docs/adr/0001`, `docs/adr/0002`)

1. **Offline Surgical OOXML Engine (`src/core/`)** — Handles `.xlsx`/`.xlsm`/`.xltx`/`.xltm` directly at the ZIP/XML level via `fflate` rather than full-workbook libraries (SheetJS/exceljs), so styles, media, pivot caches, `x14` extensions, and `vbaProject.bin` are copied byte-for-byte.
   - `xml.ts`: Lightweight XML element span finder (`findElementsByLocalName`) and offset-based `applyTextReplacements` so only touched tags change.
   - `formulaTokenizer.ts`: Excel formula lexer and resolver supporting Scope Shadowing, quoted sheet prefixes, structured table references (`Table1[Col]`), error token detection, external link `[n]` index extraction/remapping, name/scope rewrites, and Inline Replacement expansion.
   - `ooxmlParser.ts`: Validates archive format (detecting OLE2 `.xls`/encrypted workbooks and `.xlsb` via `OoxmlError`), parses `xl/workbook.xml` + `.rels`, runs diagnostics (broken, external, hidden, unused, conflict, built-in), and performs L1 + L2 Reverse Reference Lookup across cell `<f>`, `<xm:f>`, other Defined Names, data validations, conditional formatting, sparklines, charts (`chart*.xml`/`chartEx*.xml`), form controls/drawings, query tables, and pivot caches.
   - `ooxmlWriter.ts`: Applies a `WritePlan` surgically — rewrites `<definedNames>` in schema-valid order, propagates renames/scope changes/Inline Replacements into formulas (highlighting non-rewritable PivotTable sources in `pivotWarnings`), strips Orphan External Links from `workbook.xml`, `workbook.xml.rels`, `[Content_Types].xml`, and ZIP entries while remapping surviving 1-based `[n]` indices, and sets `<calcPr fullCalcOnLoad="1"/>` when formulas change.
   - `nameValidation.ts` & `ioFormat.ts`: Excel name syntax validation, Built-in Name detection (`_xlnm.*`, `_xlfn.*`, `_xlpm.*`, `_xlws.*`), cleanup rule filtering (`selectNamesForCleanup`), CSV/JSON import/export, and Markdown/CSV batch reports.

2. **Live Link Windows COM Engine (`src-tauri/src/live_com.rs`, commands registered in `src-tauri/src/lib.rs`)** — Attaches to running Excel / WPS sessions (`Excel.Application`, `KET.Application`, `ET.Application`) via Windows `#[cfg(windows)]` COM (`GetActiveObject`/ROT + `SAFEARRAY`), with non-Windows error stubs.
   - Uses RAII `ComGuard` (`CoInitializeEx`/`CoUninitialize`) and `AppPerfGuard` (temporarily disables `ScreenUpdating` and sets manual calculation during batch formula writes).
   - All Live Link mutations stay in Excel/WPS memory unless the user explicitly invokes save (`live_save_workbook`).
   - `src-tauri/src/lib.rs` also exposes filesystem commands for offline mode, notably `read_file_shared` using Windows `FILE_SHARE_READ | WRITE | DELETE` (`0x7`) so open workbooks can be read without sharing violations while reporting `isOpenInApp`.

### Cross-Language Formula Parity Invariant

Formula tokenization, identifier rewriting across 3-way scope transitions (workbook ↔ worksheet, sheet A → sheet B), and Inline Replacement parenthesization are implemented in **both** `src/core/formulaTokenizer.ts` (TypeScript) and `src-tauri/src/live_com.rs` (Rust). Whenever changing Excel formula parsing, scope qualification, or inline substitution rules, update both implementations and verify parity in `tests/core.test.ts` and `src-tauri/src/live_com.rs` (`mod tests`).

### Platform Bridge & Frontend (`src/platform/`, `src/components/`, `src/App.tsx`)

- `src/platform/bridge.ts` is the sole boundary between React and Tauri (`invoke`, native dialogs, `setWindowAlwaysOnTop`, `openPath`). It checks `isTauriRuntime()` (`'__TAURI_INTERNALS__' in window`) and falls back to browser file inputs, blob downloads, and ZIP bundles for `pnpm dev` preview.
- `src/App.tsx` switches between three workspaces: `LiveWorkspace` (auto-selected on desktop startup if open Excel/WPS workbooks are found), `SingleFileWorkspace`, and `BatchWorkspace`. Native drag-and-drop paths expand directories via `expand_dropped_paths`.
- UI copy is strictly bilingual (`zh` / `en`) in `src/i18n.ts`; new UI strings must be added to both dictionaries in `Translations`.
- Tauri permissions are configured in `src-tauri/capabilities/default.json` (must be updated if adding new Tauri plugin APIs or window capabilities).
