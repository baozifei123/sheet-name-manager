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

Sheet Name Manager (`Office·WPS 名称书签助手`) is a Tauri v2 + React 19 + TypeScript + Tailwind CSS v4 desktop app for inspecting, refactoring, filling, and cleaning Defined Names in Microsoft Excel / WPS Spreadsheets and Bookmarks in Microsoft Word / WPS Writer. Architectural decisions are recorded in `docs/adr/` (`0001`–`0003`) and canonical domain terms in `GLOSSARY.md`.

### Dual-Engine Design (`docs/adr/0001`, `docs/adr/0002`, `docs/adr/0003`)

1. **Offline Surgical OOXML Engines (`src/core/` & `src/core/docx/`)** — Handle `.xlsx`/`.xlsm`/`.xltx`/`.xltm` and `.docx`/`.docm`/`.dotx`/`.dotm` directly at the ZIP/XML level via `fflate` rather than full-document libraries, so styles, media, pivot caches, `x14` extensions, and `vbaProject.bin` are copied byte-for-byte.
   - Spreadsheets (`src/core/`): `xml.ts`, `formulaTokenizer.ts`, `ooxmlParser.ts`, `ooxmlWriter.ts`, `nameValidation.ts`, `ioFormat.ts`.
   - Documents (`src/core/docx/`): `validation.ts` (1–40 char Word rules, Protected `_Toc*`/`_Ref*`/`_Hlt*` vs Junk `_Hlk*`/`_GoBack`/`OLE_LINK*`), `fieldParser.ts` (multi-run complex field state machine for `REF`/`PAGEREF`/`NOTEREF`/`HYPERLINK \l`), `docxParser.ts` (body/headers/footers/footnotes/endnotes + Cross-Structure Bookmark guard + Dangling Reference detection), `docxWriter.ts` (marker-only bookmark deletion, single-paragraph `<w:rPr>` style-inheriting value fill, `<w:updateFields w:val="true"/>`), `ioFormat.ts` (CSV/JSON export and batch fill).

2. **Live Link Windows COM Engines (`src-tauri/src/live_com.rs` & `src-tauri/src/live_word.rs`, commands in `src-tauri/src/lib.rs`)** — Attach to running Excel/WPS Spreadsheets (`Excel.Application`/`KET.Application`/ROT + `SAFEARRAY`) and Word/WPS Writer (`Word.Application`/`KWPS.Application`/ROT with `ShowHiddenGuard` and `Normal.dotm` filtering) via Windows `#[cfg(windows)]` COM, with non-Windows error stubs.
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
