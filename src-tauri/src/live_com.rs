use serde::{Deserialize, Serialize};
use std::collections::HashMap;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWorkbookInfo {
    pub host_prog_id: String,
    pub host_label: String,
    pub name: String,
    pub full_name: String,
    pub saved: bool,
    pub read_only: bool,
    pub is_active: bool,
    pub sheet_count: usize,
    pub name_count: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveNameItem {
    /// Full COM name (includes sheet prefix like "Sheet1!MyName" for worksheet-scoped names)
    pub full_name: String,
    /// Display name without sheet prefix
    pub short_name: String,
    /// None = workbook scope, Some(sheetName) = worksheet scope
    pub scope_sheet: Option<String>,
    /// Formula without leading '='
    pub refers_to: String,
    pub hidden: bool,
    pub comment: String,
    pub is_built_in: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWorkbookSnapshot {
    pub workbook: LiveWorkbookInfo,
    pub sheets: Vec<String>,
    pub names: Vec<LiveNameItem>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveReferenceItem {
    /// 'cell' | 'definedName' | 'dataValidation'
    pub source_type: String,
    pub sheet_name: Option<String>,
    /// Cell address (e.g. "$B$5" or "B5") or defined name
    pub location: String,
    pub formula: String,
    pub match_start: usize,
    pub match_end: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveReferenceScanResult {
    /// Map of LiveNameItem.full_name -> list of references
    pub references_by_name: HashMap<String, Vec<LiveReferenceItem>>,
    pub scanned_formula_cells: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveEditResult {
    pub updated_formulas: usize,
    pub skipped_array_formulas: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveSelectionInfo {
    pub sheet_name: String,
    pub address: String,
    pub refers_to: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveInlineDeleteResult {
    pub deleted_count: usize,
    pub updated_formulas: usize,
    pub skipped_array_formulas: usize,
}

#[derive(Debug, Clone)]
pub struct FormulaIdentifierHit {
    pub target_full_name: String,
    pub start: usize,
    pub end: usize,
}

/// Split COM `Name.Name` (e.g. "'My Sheet'!TaxRate" or "Sheet1!TaxRate" or "GlobalName")
/// into (scope_sheet, short_name).
pub fn split_com_name(full_name: &str, known_sheets: &[String]) -> (Option<String>, String) {
    if let Some(bang) = find_unquoted_bang(full_name) {
        let raw_prefix = &full_name[..bang];
        let short = full_name[bang + 1..].to_string();
        let sheet =
            if raw_prefix.starts_with('\'') && raw_prefix.ends_with('\'') && raw_prefix.len() >= 2 {
                raw_prefix[1..raw_prefix.len() - 1].replace("''", "'")
            } else {
                raw_prefix.to_string()
            };
        let matched = known_sheets
            .iter()
            .find(|s| s.eq_ignore_ascii_case(&sheet))
            .cloned()
            .unwrap_or(sheet);
        (Some(matched), short)
    } else {
        (None, full_name.to_string())
    }
}

fn find_unquoted_bang(s: &str) -> Option<usize> {
    let bytes = s.as_bytes();
    let mut in_single = false;
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'\'' {
            if in_single && i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                i += 2;
                continue;
            }
            in_single = !in_single;
        } else if !in_single && bytes[i] == b'!' {
            return Some(i);
        }
        i += 1;
    }
    None
}

/// Quote a sheet name for Excel formula/COM prefix when needed.
pub fn format_sheet_prefix(sheet: &str) -> String {
    let needs_quote = sheet.is_empty()
        || sheet.chars().any(|c| !c.is_alphanumeric() && c != '_')
        || sheet
            .chars()
            .next()
            .map(|c| c.is_ascii_digit())
            .unwrap_or(false);
    if needs_quote {
        format!("'{}'", sheet.replace('\'', "''"))
    } else {
        sheet.to_string()
    }
}

/// Find all defined-name usages inside an Excel formula (without leading '='),
/// respecting string literals, quoted sheet names, structured table refs, and scope shadowing.
pub fn find_identifiers_in_formula(
    formula: &str,
    candidates: &[LiveNameItem],
    current_sheet: Option<&str>,
) -> Vec<FormulaIdentifierHit> {
    if formula.is_empty() || candidates.is_empty() {
        return Vec::new();
    }

    let mut by_short: HashMap<String, Vec<&LiveNameItem>> = HashMap::new();
    for item in candidates {
        by_short
            .entry(item.short_name.to_lowercase())
            .or_default()
            .push(item);
    }

    let chars: Vec<(usize, char)> = formula.char_indices().collect();
    let len = chars.len();
    let mut i = 0;
    let mut hits = Vec::new();
    let mut prev_non_ws_is_bang = false;
    let mut prev_bang_sheet: Option<String> = None;

    while i < len {
        let (byte_pos, ch) = chars[i];
        if ch.is_whitespace() {
            i += 1;
            continue;
        }

        // String literal "..."
        if ch == '"' {
            i += 1;
            while i < len {
                if chars[i].1 == '"' {
                    if i + 1 < len && chars[i + 1].1 == '"' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            prev_non_ws_is_bang = false;
            prev_bang_sheet = None;
            continue;
        }

        // Quoted sheet prefix '...'
        if ch == '\'' {
            let start = byte_pos;
            i += 1;
            while i < len {
                if chars[i].1 == '\'' {
                    if i + 1 < len && chars[i + 1].1 == '\'' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            let end = if i < len { chars[i].0 } else { formula.len() };
            let raw = &formula[start..end];
            let inner = if raw.len() >= 2 {
                raw[1..raw.len() - 1].replace("''", "'")
            } else {
                String::new()
            };
            let mut j = i;
            while j < len && chars[j].1.is_whitespace() {
                j += 1;
            }
            if j < len && chars[j].1 == '!' {
                prev_non_ws_is_bang = true;
                prev_bang_sheet = if inner.contains('[') { None } else { Some(inner) };
                i = j + 1;
            } else {
                prev_non_ws_is_bang = false;
                prev_bang_sheet = None;
            }
            continue;
        }

        // Bracketed structured ref / external workbook [...]
        if ch == '[' {
            let mut depth = 0;
            while i < len {
                if chars[i].1 == '[' {
                    depth += 1;
                } else if chars[i].1 == ']' {
                    depth -= 1;
                    if depth == 0 {
                        i += 1;
                        break;
                    }
                }
                i += 1;
            }
            prev_non_ws_is_bang = false;
            prev_bang_sheet = None;
            continue;
        }

        // Identifier
        if ch.is_alphabetic() || ch == '_' || ch == '\\' || ch == '$' {
            let start = byte_pos;
            i += 1;
            while i < len {
                let c = chars[i].1;
                if c.is_alphanumeric() || c == '_' || c == '.' || c == '$' || c == '?' || c == '\\' {
                    i += 1;
                } else {
                    break;
                }
            }
            let end = if i < len { chars[i].0 } else { formula.len() };
            let ident = &formula[start..end];

            let mut j = i;
            while j < len && chars[j].1.is_whitespace() {
                j += 1;
            }
            if j < len && chars[j].1 == '!' {
                prev_non_ws_is_bang = true;
                prev_bang_sheet = Some(ident.to_string());
                i = j + 1;
                continue;
            }
            let is_table_name = j < len && chars[j].1 == '[';

            if !is_table_name && !ident.contains('$') {
                let (check_start, check_name) = if ident.to_ascii_lowercase().starts_with("_xlfn.") {
                    (start + 6, &ident[6..])
                } else {
                    (start, ident)
                };

                if let Some(group) = by_short.get(&check_name.to_lowercase()) {
                    let matched: Option<&&LiveNameItem> = if prev_non_ws_is_bang {
                        match &prev_bang_sheet {
                            None => None, // External workbook qualifier
                            Some(q_sheet) => group
                                .iter()
                                .find(|item| {
                                    item.scope_sheet
                                        .as_deref()
                                        .map(|s| s.eq_ignore_ascii_case(q_sheet))
                                        .unwrap_or(false)
                                })
                                .or_else(|| group.iter().find(|item| item.scope_sheet.is_none())),
                        }
                    } else {
                        current_sheet
                            .and_then(|cs| {
                                group.iter().find(|item| {
                                    item.scope_sheet
                                        .as_deref()
                                        .map(|s| s.eq_ignore_ascii_case(cs))
                                        .unwrap_or(false)
                                })
                            })
                            .or_else(|| group.iter().find(|item| item.scope_sheet.is_none()))
                    };

                    if let Some(target) = matched {
                        // Convert UTF-8 byte offsets to UTF-16 code unit indices for JS string slicing
                        let js_start = formula[..check_start].encode_utf16().count();
                        let js_end = formula[..end].encode_utf16().count();
                        hits.push(FormulaIdentifierHit {
                            target_full_name: target.full_name.clone(),
                            start: js_start,
                            end: js_end,
                        });
                    }
                }
            }

            prev_non_ws_is_bang = false;
            prev_bang_sheet = None;
            continue;
        }

        prev_non_ws_is_bang = false;
        prev_bang_sheet = None;
        i += 1;
    }

    hits
}

/// Format a RefersTo body for safe inline substitution into another formula.
/// Wraps compound expressions (top-level +, -, *, /, ^, &, =, <, >, ,) in parentheses
/// while keeping atomic cell ranges, constants, and single function calls clean.
pub fn format_inline_expression(refers_to: &str) -> String {
    let trimmed = refers_to.trim();
    let body = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
    if body.is_empty() {
        return "\"\"".to_string();
    }

    let chars: Vec<char> = body.chars().collect();
    let len = chars.len();
    let mut i = 0;
    let mut paren_depth: i32 = 0;
    let mut has_top_level_op = false;

    while i < len {
        let ch = chars[i];
        if ch == '"' {
            i += 1;
            while i < len {
                if chars[i] == '"' {
                    if i + 1 < len && chars[i + 1] == '"' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            continue;
        }
        if ch == '\'' {
            i += 1;
            while i < len {
                if chars[i] == '\'' {
                    if i + 1 < len && chars[i + 1] == '\'' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            continue;
        }
        if ch == '(' {
            paren_depth += 1;
        } else if ch == ')' {
            paren_depth = (paren_depth - 1).max(0);
        } else if paren_depth == 0
            && matches!(ch, '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ',')
            && !(i == 0 && (ch == '+' || ch == '-'))
        {
            has_top_level_op = true;
            break;
        }
        i += 1;
    }

    if has_top_level_op {
        format!("({body})")
    } else {
        body.to_string()
    }
}

/// Replace occurrences of a defined name inside a formula with its inlined expression,
/// always stripping any local sheet qualifier such as `'Sheet2'!LocalTax` or `Sheet1!GlobalTax`.
pub fn rewrite_formula_identifier_inline(
    formula: &str,
    old_short_name: &str,
    old_scope_sheet: Option<&str>,
    inlined_expr: &str,
    current_sheet: &str,
) -> (String, usize) {
    rewrite_formula_identifier_core(
        formula,
        old_short_name,
        inlined_expr,
        old_scope_sheet,
        None,
        current_sheet,
        true,
    )
}

/// Convert 1-based Excel column number (1 -> A, 26 -> Z, 27 -> AA) to column letters.
pub fn col_to_letters(mut col: i32) -> String {
    let mut chars = Vec::new();
    while col > 0 {
        let rem = (col - 1) % 26;
        chars.push((b'A' + rem as u8) as char);
        col = (col - 1) / 26;
    }
    chars.into_iter().rev().collect()
}

/// Safe tokenizer-based formula renamer for live COM formula synchronization.
/// Handles plain renames AND all three scope transitions:
/// 1. Workbook -> Sheet: adds 'TargetSheet'! prefix on other sheets
/// 2. Sheet -> Workbook: strips old 'OldSheet'! prefix
/// 3. SheetA -> SheetB: replaces 'SheetA'! with 'SheetB'! (or strips inside SheetB, adds inside SheetA)
pub fn rewrite_formula_identifier(
    formula: &str,
    old_short_name: &str,
    new_short_name: &str,
    old_scope_sheet: Option<&str>,
    new_scope_sheet: Option<&str>,
    current_sheet: &str,
) -> (String, usize) {
    rewrite_formula_identifier_core(
        formula,
        old_short_name,
        new_short_name,
        old_scope_sheet,
        new_scope_sheet,
        current_sheet,
        false,
    )
}

fn rewrite_formula_identifier_core(
    formula: &str,
    old_short_name: &str,
    new_short_name: &str,
    old_scope_sheet: Option<&str>,
    new_scope_sheet: Option<&str>,
    current_sheet: &str,
    inline_mode: bool,
) -> (String, usize) {
    let name_changed = old_short_name != new_short_name;
    let scope_changed = match (old_scope_sheet, new_scope_sheet) {
        (None, None) => false,
        (Some(a), Some(b)) => !a.eq_ignore_ascii_case(b),
        _ => true,
    };
    if formula.is_empty() || (!inline_mode && !name_changed && !scope_changed) {
        return (formula.to_string(), 0);
    }

    // Fast pre-check (case-insensitive substring) to avoid tokenizing unrelated cells
    if !formula.to_lowercase().contains(&old_short_name.to_lowercase()) {
        return (formula.to_string(), 0);
    }

    let chars: Vec<(usize, char)> = formula.char_indices().collect();
    let len = chars.len();
    let mut i = 0;
    let mut replacements: Vec<(usize, usize, String)> = Vec::new();
    let mut prev_non_ws_is_bang = false;
    let mut prev_bang_sheet: Option<String> = None;
    let mut prev_qualifier_start: Option<usize> = None;

    while i < len {
        let (byte_pos, ch) = chars[i];
        if ch.is_whitespace() {
            i += 1;
            continue;
        }

        if ch == '"' {
            i += 1;
            while i < len {
                if chars[i].1 == '"' {
                    if i + 1 < len && chars[i + 1].1 == '"' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            prev_non_ws_is_bang = false;
            prev_bang_sheet = None;
            prev_qualifier_start = None;
            continue;
        }

        if ch == '\'' {
            let start = byte_pos;
            i += 1;
            while i < len {
                if chars[i].1 == '\'' {
                    if i + 1 < len && chars[i + 1].1 == '\'' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            let end = if i < len { chars[i].0 } else { formula.len() };
            let raw = &formula[start..end];
            let inner = if raw.len() >= 2 {
                raw[1..raw.len() - 1].replace("''", "'")
            } else {
                String::new()
            };
            let mut j = i;
            while j < len && chars[j].1.is_whitespace() {
                j += 1;
            }
            if j < len && chars[j].1 == '!' {
                prev_non_ws_is_bang = true;
                prev_bang_sheet = if inner.contains('[') { None } else { Some(inner) };
                prev_qualifier_start = Some(start);
                i = j + 1;
            } else {
                prev_non_ws_is_bang = false;
                prev_bang_sheet = None;
                prev_qualifier_start = None;
            }
            continue;
        }

        if ch == '[' {
            let mut depth = 0;
            while i < len {
                if chars[i].1 == '[' {
                    depth += 1;
                } else if chars[i].1 == ']' {
                    depth -= 1;
                    if depth == 0 {
                        i += 1;
                        break;
                    }
                }
                i += 1;
            }
            prev_non_ws_is_bang = false;
            prev_bang_sheet = None;
            prev_qualifier_start = None;
            continue;
        }

        if ch.is_alphabetic() || ch == '_' || ch == '\\' || ch == '$' {
            let start = byte_pos;
            i += 1;
            while i < len {
                let c = chars[i].1;
                if c.is_alphanumeric() || c == '_' || c == '.' || c == '$' || c == '?' || c == '\\' {
                    i += 1;
                } else {
                    break;
                }
            }
            let end = if i < len { chars[i].0 } else { formula.len() };
            let ident = &formula[start..end];

            let mut j = i;
            while j < len && chars[j].1.is_whitespace() {
                j += 1;
            }
            if j < len && chars[j].1 == '!' {
                prev_non_ws_is_bang = true;
                prev_bang_sheet = Some(ident.to_string());
                prev_qualifier_start = Some(start);
                i = j + 1;
                continue;
            }
            let is_table_name = j < len && chars[j].1 == '[';

            if !is_table_name && !ident.contains('$') {
                let (check_start, check_name) = if ident.to_ascii_lowercase().starts_with("_xlfn.") {
                    (start + 6, &ident[6..])
                } else {
                    (start, ident)
                };

                if check_name.eq_ignore_ascii_case(old_short_name) {
                    let scope_matches = match (prev_non_ws_is_bang, &prev_bang_sheet, old_scope_sheet) {
                        (true, None, _) => false,
                        (true, Some(q_sheet), Some(target_sheet)) => {
                            q_sheet.eq_ignore_ascii_case(target_sheet)
                        }
                        (true, Some(_), None) => true,
                        (false, _, Some(target_sheet)) => {
                            current_sheet.eq_ignore_ascii_case(target_sheet)
                        }
                        (false, _, None) => true,
                    };
                    if scope_matches {
                        let (rep_start, replacement) = if inline_mode {
                            let rep_start = if prev_non_ws_is_bang {
                                prev_qualifier_start.unwrap_or(check_start)
                            } else {
                                check_start
                            };
                            (rep_start, new_short_name.to_string())
                        } else if scope_changed {
                            let rep_start = if prev_non_ws_is_bang {
                                prev_qualifier_start.unwrap_or(check_start)
                            } else {
                                check_start
                            };
                            let rep = match new_scope_sheet {
                                None => new_short_name.to_string(),
                                Some(target_new_sheet) => {
                                    if current_sheet.eq_ignore_ascii_case(target_new_sheet) {
                                        new_short_name.to_string()
                                    } else {
                                        format!(
                                            "{}!{}",
                                            format_sheet_prefix(target_new_sheet),
                                            new_short_name
                                        )
                                    }
                                }
                            };
                            (rep_start, rep)
                        } else {
                            (check_start, new_short_name.to_string())
                        };

                        if replacement != formula[rep_start..end] {
                            replacements.push((rep_start, end, replacement));
                        }
                    }
                }
            }

            prev_non_ws_is_bang = false;
            prev_bang_sheet = None;
            prev_qualifier_start = None;
            continue;
        }

        prev_non_ws_is_bang = false;
        prev_bang_sheet = None;
        prev_qualifier_start = None;
        i += 1;
    }

    if replacements.is_empty() {
        return (formula.to_string(), 0);
    }

    let count = replacements.len();
    let mut out = formula.to_string();
    for (start, end, rep) in replacements.into_iter().rev() {
        out.replace_range(start..end, &rep);
    }
    (out, count)
}

#[cfg(windows)]
mod win_com {
    use super::*;
    use std::ffi::OsStr;
    use std::os::windows::ffi::OsStrExt;
    use windows::core::{BSTR, GUID, PCWSTR};
    use windows::Win32::Foundation::VARIANT_BOOL;
    use windows::Win32::System::Com::{
        CLSIDFromProgID, CoInitializeEx, CoUninitialize, CreateBindCtx, GetRunningObjectTable,
        IDispatch, IMoniker, COINIT_APARTMENTTHREADED, DISPATCH_FLAGS, DISPATCH_METHOD,
        DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPPARAMS,
    };
    use windows::Win32::System::Ole::{
        GetActiveObject, SafeArrayGetDim, SafeArrayGetElement, SafeArrayGetLBound,
        SafeArrayGetUBound, DISPID_PROPERTYPUT,
    };
    use windows::Win32::System::Variant::{
        VariantClear, VARIANT, VT_ARRAY, VT_BOOL, VT_BSTR, VT_DISPATCH, VT_EMPTY, VT_I4, VT_R8,
        VT_VARIANT,
    };

    const LOCALE_USER_DEFAULT: u32 = 0x0400;
    const XL_CALCULATION_MANUAL: i32 = -4135;
    const XL_CELL_TYPE_FORMULAS: i32 = -4123;
    const XL_CELL_TYPE_ALL_VALIDATION: i32 = -4174;

    const CANDIDATE_PROG_IDS: &[(&str, &str)] = &[
        ("Excel.Application", "Excel / WPS"),
        ("KET.Application", "WPS Spreadsheets"),
        ("ET.Application", "WPS Spreadsheets"),
    ];

    struct ComGuard {
        should_uninit: bool,
    }

    impl ComGuard {
        fn init() -> Self {
            unsafe {
                let hr = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
                Self {
                    should_uninit: hr.is_ok(),
                }
            }
        }
    }

    impl Drop for ComGuard {
        fn drop(&mut self) {
            if self.should_uninit {
                unsafe { CoUninitialize() };
            }
        }
    }

    /// RAII guard that suspends ScreenUpdating & auto-calculation during batch formula rewrites,
    /// guaranteeing restoration even on early return or COM error.
    struct AppPerfGuard {
        app: IDispatch,
        prev_screen_updating: Option<bool>,
        prev_calculation: Option<i32>,
    }

    impl AppPerfGuard {
        fn enter(app: &IDispatch) -> Self {
            let prev_screen_updating = get_prop(app, "ScreenUpdating").ok().and_then(|v| v.as_bool());
            let prev_calculation = get_prop(app, "Calculation").ok().and_then(|v| v.as_i32());
            let _ = put_prop(app, "ScreenUpdating", SafeVariant::from_bool(false));
            let _ = put_prop(app, "Calculation", SafeVariant::from_i32(XL_CALCULATION_MANUAL));
            Self {
                app: app.clone(),
                prev_screen_updating,
                prev_calculation,
            }
        }
    }

    impl Drop for AppPerfGuard {
        fn drop(&mut self) {
            if let Some(calc) = self.prev_calculation {
                let _ = put_prop(&self.app, "Calculation", SafeVariant::from_i32(calc));
            }
            if let Some(su) = self.prev_screen_updating {
                let _ = put_prop(&self.app, "ScreenUpdating", SafeVariant::from_bool(su));
            } else {
                let _ = put_prop(&self.app, "ScreenUpdating", SafeVariant::from_bool(true));
            }
        }
    }

    struct SafeVariant(VARIANT);

    impl SafeVariant {
        fn empty() -> Self {
            Self(VARIANT::default())
        }
        fn from_str(s: &str) -> Self {
            Self(VARIANT::from(BSTR::from(s)))
        }
        fn from_i32(v: i32) -> Self {
            Self(VARIANT::from(v))
        }
        fn from_bool(v: bool) -> Self {
            Self(VARIANT::from(v))
        }

        fn as_string(&self) -> Option<String> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_BSTR {
                    Some(self.0.Anonymous.Anonymous.Anonymous.bstrVal.to_string())
                } else if vt == VT_I4 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.lVal.to_string())
                } else if vt == VT_R8 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.dblVal.to_string())
                } else if vt == VT_EMPTY {
                    Some(String::new())
                } else {
                    None
                }
            }
        }

        fn as_i32(&self) -> Option<i32> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_I4 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.lVal)
                } else if vt == VT_R8 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.dblVal as i32)
                } else {
                    None
                }
            }
        }

        fn as_bool(&self) -> Option<bool> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_BOOL {
                    let raw: VARIANT_BOOL = self.0.Anonymous.Anonymous.Anonymous.boolVal;
                    Some(raw.as_bool())
                } else if vt == VT_I4 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.lVal != 0)
                } else {
                    None
                }
            }
        }

        fn as_dispatch(&self) -> Option<IDispatch> {
            unsafe {
                if self.0.Anonymous.Anonymous.vt == VT_DISPATCH {
                    self.0
                        .Anonymous
                        .Anonymous
                        .Anonymous
                        .pdispVal
                        .as_ref()
                        .cloned()
                } else {
                    None
                }
            }
        }

        /// Bulk-read formulas from a Range.Formula VARIANT:
        /// - Single cell -> VT_BSTR -> vec![(1, 1, formula)]
        /// - Multi-cell area -> VT_ARRAY | VT_VARIANT (2D 1-based SAFEARRAY) -> vec![(relRow, relCol, formula)]
        ///
        /// One single COM IPC reads tens of thousands of cells in milliseconds!
        fn extract_formula_grid(&self) -> Option<Vec<(i32, i32, String)>> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_BSTR {
                    let s = self.0.Anonymous.Anonymous.Anonymous.bstrVal.to_string();
                    return Some(vec![(1, 1, s)]);
                }
                if vt == (VT_ARRAY | VT_VARIANT) {
                    let psa = self.0.Anonymous.Anonymous.Anonymous.parray;
                    if psa.is_null() {
                        return Some(Vec::new());
                    }
                    let dim = SafeArrayGetDim(psa);
                    if dim == 2 {
                        let r_lo = SafeArrayGetLBound(psa, 1).ok()?;
                        let r_hi = SafeArrayGetUBound(psa, 1).ok()?;
                        let c_lo = SafeArrayGetLBound(psa, 2).ok()?;
                        let c_hi = SafeArrayGetUBound(psa, 2).ok()?;
                        let mut grid = Vec::with_capacity(((r_hi - r_lo + 1) * (c_hi - c_lo + 1)).max(0) as usize);
                        for r in r_lo..=r_hi {
                            for c in c_lo..=c_hi {
                                let indices = [r, c];
                                let mut elem = SafeVariant::empty();
                                if SafeArrayGetElement(
                                    psa,
                                    indices.as_ptr(),
                                    &mut elem.0 as *mut VARIANT as *mut core::ffi::c_void,
                                )
                                .is_ok()
                                {
                                    if let Some(s) = elem.as_string() {
                                        if s.starts_with('=') {
                                            grid.push((r - r_lo + 1, c - c_lo + 1, s));
                                        }
                                    }
                                }
                            }
                        }
                        return Some(grid);
                    }
                }
                None
            }
        }
    }

    impl Drop for SafeVariant {
        fn drop(&mut self) {
            unsafe {
                let _ = VariantClear(&mut self.0);
            }
        }
    }

    fn to_wide_null(s: &str) -> Vec<u16> {
        OsStr::new(s).encode_wide().chain(std::iter::once(0)).collect()
    }

    fn get_dispid(disp: &IDispatch, name: &str) -> Result<i32, String> {
        let mut wide = to_wide_null(name);
        let mut dispid: i32 = 0;
        let ptr = PCWSTR(wide.as_mut_ptr());
        unsafe {
            disp.GetIDsOfNames(&GUID::zeroed(), &ptr, 1, LOCALE_USER_DEFAULT, &mut dispid)
                .map_err(|e| format!("COM GetIDsOfNames({name}) failed: {e}"))?;
        }
        Ok(dispid)
    }

    fn invoke_raw(
        disp: &IDispatch,
        name: &str,
        flags: DISPATCH_FLAGS,
        args: &mut [SafeVariant],
        is_put: bool,
    ) -> Result<SafeVariant, String> {
        let dispid = get_dispid(disp, name)?;
        let mut raw_args: Vec<VARIANT> = args
            .iter()
            .rev()
            .map(|v| unsafe { std::ptr::read(&v.0) })
            .collect();
        let mut put_dispid = DISPID_PROPERTYPUT;
        let params = DISPPARAMS {
            rgvarg: if raw_args.is_empty() {
                std::ptr::null_mut()
            } else {
                raw_args.as_mut_ptr()
            },
            rgdispidNamedArgs: if is_put {
                &mut put_dispid
            } else {
                std::ptr::null_mut()
            },
            cArgs: raw_args.len() as u32,
            cNamedArgs: if is_put { 1 } else { 0 },
        };

        let mut result = SafeVariant::empty();
        let invoke_res = unsafe {
            disp.Invoke(
                dispid,
                &GUID::zeroed(),
                LOCALE_USER_DEFAULT,
                flags,
                &params,
                if is_put { None } else { Some(&mut result.0) },
                None,
                None,
            )
        };

        for v in raw_args {
            std::mem::forget(v);
        }

        invoke_res.map_err(|e| format!("COM Invoke({name}) failed: {e}"))?;
        Ok(result)
    }

    fn get_prop(disp: &IDispatch, name: &str) -> Result<SafeVariant, String> {
        invoke_raw(disp, name, DISPATCH_PROPERTYGET, &mut [], false)
    }

    fn get_indexed(
        disp: &IDispatch,
        name: &str,
        mut args: Vec<SafeVariant>,
    ) -> Result<SafeVariant, String> {
        invoke_raw(
            disp,
            name,
            DISPATCH_PROPERTYGET | DISPATCH_METHOD,
            &mut args,
            false,
        )
    }

    fn call_method(
        disp: &IDispatch,
        name: &str,
        mut args: Vec<SafeVariant>,
    ) -> Result<SafeVariant, String> {
        invoke_raw(disp, name, DISPATCH_METHOD, &mut args, false)
    }

    fn put_prop(disp: &IDispatch, name: &str, val: SafeVariant) -> Result<(), String> {
        let mut args = vec![val];
        let _ = invoke_raw(disp, name, DISPATCH_PROPERTYPUT, &mut args, true)?;
        Ok(())
    }

    fn attach_active_app(prog_id: &str) -> Option<IDispatch> {
        let wide = to_wide_null(prog_id);
        let clsid = unsafe { CLSIDFromProgID(PCWSTR(wide.as_ptr())).ok()? };
        let mut unk = None;
        unsafe {
            GetActiveObject(&clsid, None, &mut unk).ok()?;
        }
        let unk = unk?;
        windows::core::Interface::cast::<IDispatch>(&unk).ok()
    }

    /// Discover all open spreadsheet workbooks across ALL running Excel/WPS processes via the
    /// Windows Running Object Table (ROT), plus standard GetActiveObject instances.
    fn collect_all_open_workbooks() -> Vec<(String, IDispatch, IDispatch)> {
        let mut out: Vec<(String, IDispatch, IDispatch)> = Vec::new();
        let mut seen = std::collections::HashSet::<String>::new();

        // 1. Standard GetActiveObject for Excel / WPS ProgIDs
        for (prog_id, _) in CANDIDATE_PROG_IDS {
            let Some(app) = attach_active_app(prog_id) else {
                continue;
            };
            let Ok(wbs_var) = get_prop(&app, "Workbooks") else {
                continue;
            };
            let Some(wbs) = wbs_var.as_dispatch() else {
                continue;
            };
            let count = get_prop(&wbs, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=count {
                let Ok(wb_var) = get_indexed(&wbs, "Item", vec![SafeVariant::from_i32(i)]) else {
                    continue;
                };
                let Some(wb) = wb_var.as_dispatch() else {
                    continue;
                };
                let name = get_prop(&wb, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                let full = get_prop(&wb, "FullName")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_else(|| name.clone());
                let dedup = format!("{}|{}", full.to_lowercase(), name.to_lowercase());
                if !name.is_empty() && seen.insert(dedup) {
                    out.push(((*prog_id).to_string(), app.clone(), wb));
                }
            }
        }

        // 2. Enumerate Windows Running Object Table (ROT) to catch secondary Excel/WPS instances
        unsafe {
            if let (Ok(rot), Ok(bind_ctx)) = (GetRunningObjectTable(0), CreateBindCtx(0)) {
                if let Ok(enum_moniker) = rot.EnumRunning() {
                    let mut monikers: [Option<IMoniker>; 1] = [None];
                    let mut fetched = 0u32;
                    while enum_moniker.Next(&mut monikers, Some(&mut fetched)).is_ok() && fetched == 1
                    {
                        if let Some(moniker) = monikers[0].take() {
                            let display_name = moniker
                                .GetDisplayName(&bind_ctx, None)
                                .ok()
                                .and_then(|pw| pw.to_string().ok())
                                .unwrap_or_default();
                            let lower = display_name.to_ascii_lowercase();
                            let looks_like_sheet = lower.ends_with(".xlsx")
                                || lower.ends_with(".xlsm")
                                || lower.ends_with(".xls")
                                || lower.ends_with(".xlsb")
                                || lower.ends_with(".xltx")
                                || lower.ends_with(".xltm");
                            if looks_like_sheet {
                                if let Ok(unk) = rot.GetObject(&moniker) {
                                    if let Ok(wb) = windows::core::Interface::cast::<IDispatch>(&unk)
                                    {
                                        if let Some(app) =
                                            get_prop(&wb, "Application").ok().and_then(|v| v.as_dispatch())
                                        {
                                            let name = get_prop(&wb, "Name")
                                                .ok()
                                                .and_then(|v| v.as_string())
                                                .unwrap_or_default();
                                            let full = get_prop(&wb, "FullName")
                                                .ok()
                                                .and_then(|v| v.as_string())
                                                .unwrap_or_else(|| display_name.clone());
                                            let dedup = format!(
                                                "{}|{}",
                                                full.to_lowercase(),
                                                name.to_lowercase()
                                            );
                                            if !name.is_empty() && seen.insert(dedup) {
                                                out.push((format!("ROT:{full}"), app, wb));
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        out
    }

    fn resolve_app_and_workbook(
        host_prog_id: &str,
        workbook_name: &str,
    ) -> Result<(IDispatch, IDispatch), String> {
        // Fast path via GetActiveObject when not ROT-specific
        if !host_prog_id.starts_with("ROT:") {
            if let Some(app) = attach_active_app(host_prog_id) {
                if let Ok(wb) = find_workbook(&app, workbook_name) {
                    return Ok((app, wb));
                }
            }
        }

        // Fallback / ROT path: scan all open workbooks across instances
        for (_key, app, wb) in collect_all_open_workbooks() {
            let name = get_prop(&wb, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
            let full = get_prop(&wb, "FullName").ok().and_then(|v| v.as_string()).unwrap_or_default();
            if name.eq_ignore_ascii_case(workbook_name) || full.eq_ignore_ascii_case(workbook_name)
            {
                return Ok((app, wb));
            }
        }

        Err(format!(
            "Workbook is no longer open in Excel/WPS: {workbook_name}"
        ))
    }

    fn detect_host_label(app: &IDispatch, fallback: &str) -> String {
        get_prop(app, "Name")
            .ok()
            .and_then(|v| v.as_string())
            .filter(|s| !s.trim().is_empty())
            .unwrap_or_else(|| fallback.to_string())
    }

    fn read_workbook_info(
        app: &IDispatch,
        wb: &IDispatch,
        host_prog_id: &str,
    ) -> Option<LiveWorkbookInfo> {
        let host_label = detect_host_label(app, "Excel / WPS");
        let active_key = get_prop(app, "ActiveWorkbook")
            .ok()
            .and_then(|v| v.as_dispatch())
            .and_then(|awb| {
                let n = get_prop(&awb, "Name").ok()?.as_string()?;
                let f = get_prop(&awb, "FullName")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_else(|| n.clone());
                Some(format!("{}|{}", f.to_lowercase(), n.to_lowercase()))
            });

        let name = get_prop(wb, "Name").ok()?.as_string()?;
        let full_name = get_prop(wb, "FullName")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_else(|| name.clone());
        let saved = get_prop(wb, "Saved").ok().and_then(|v| v.as_bool()).unwrap_or(true);
        let read_only = get_prop(wb, "ReadOnly")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(false);

        let sheet_count = get_prop(wb, "Worksheets")
            .ok()
            .and_then(|v| v.as_dispatch())
            .and_then(|ws| get_prop(&ws, "Count").ok())
            .and_then(|v| v.as_i32())
            .unwrap_or(0)
            .max(0) as usize;

        let name_count = get_prop(wb, "Names")
            .ok()
            .and_then(|v| v.as_dispatch())
            .and_then(|ns| get_prop(&ns, "Count").ok())
            .and_then(|v| v.as_i32())
            .unwrap_or(0)
            .max(0) as usize;

        let key = format!("{}|{}", full_name.to_lowercase(), name.to_lowercase());
        let is_active = active_key.as_ref().map(|a| a == &key).unwrap_or(false);

        Some(LiveWorkbookInfo {
            host_prog_id: host_prog_id.to_string(),
            host_label,
            name,
            full_name,
            saved,
            read_only,
            is_active,
            sheet_count,
            name_count,
        })
    }

    fn find_workbook(app: &IDispatch, workbook_name: &str) -> Result<IDispatch, String> {
        let wbs = get_prop(app, "Workbooks")?
            .as_dispatch()
            .ok_or("Workbooks collection unavailable")?;
        let count = get_prop(&wbs, "Count")?.as_i32().unwrap_or(0);
        for i in 1..=count {
            if let Ok(wb_var) = get_indexed(&wbs, "Item", vec![SafeVariant::from_i32(i)]) {
                if let Some(wb) = wb_var.as_dispatch() {
                    let name = get_prop(&wb, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                    let full = get_prop(&wb, "FullName").ok().and_then(|v| v.as_string()).unwrap_or_default();
                    if name.eq_ignore_ascii_case(workbook_name)
                        || full.eq_ignore_ascii_case(workbook_name)
                    {
                        return Ok(wb);
                    }
                }
            }
        }
        Err(format!("Workbook not found: {workbook_name}"))
    }

    fn find_name_object(wb: &IDispatch, full_name: &str) -> Result<IDispatch, String> {
        let names = get_prop(wb, "Names")?
            .as_dispatch()
            .ok_or("Workbook.Names unavailable")?;
        let count = get_prop(&names, "Count")?.as_i32().unwrap_or(0);
        for i in 1..=count {
            if let Ok(n_var) = get_indexed(&names, "Item", vec![SafeVariant::from_i32(i)]) {
                if let Some(n_disp) = n_var.as_dispatch() {
                    let n = get_prop(&n_disp, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                    if n.eq_ignore_ascii_case(full_name) {
                        return Ok(n_disp);
                    }
                }
            }
        }
        Err(format!("Defined name not found: {full_name}"))
    }

    fn collect_sheets_and_names(wb: &IDispatch) -> (Vec<String>, Vec<LiveNameItem>) {
        let mut sheets = Vec::new();
        if let Some(ws_col) = get_prop(wb, "Worksheets").ok().and_then(|v| v.as_dispatch()) {
            let ws_count = get_prop(&ws_col, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=ws_count {
                if let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                {
                    if let Some(sname) = get_prop(&ws, "Name").ok().and_then(|v| v.as_string()) {
                        sheets.push(sname);
                    }
                }
            }
        }

        let mut names = Vec::new();
        if let Some(names_col) = get_prop(wb, "Names").ok().and_then(|v| v.as_dispatch()) {
            let n_count = get_prop(&names_col, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=n_count {
                let Some(n_disp) = get_indexed(&names_col, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let full_name = get_prop(&n_disp, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                if full_name.is_empty() {
                    continue;
                }
                let raw_refers_to = get_prop(&n_disp, "RefersTo")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                let refers_to = raw_refers_to.strip_prefix('=').unwrap_or(&raw_refers_to).to_string();
                let visible = get_prop(&n_disp, "Visible").ok().and_then(|v| v.as_bool()).unwrap_or(true);
                let comment = get_prop(&n_disp, "Comment").ok().and_then(|v| v.as_string()).unwrap_or_default();

                let (scope_sheet, short_name) = split_com_name(&full_name, &sheets);
                let lower_short = short_name.to_ascii_lowercase();
                let is_built_in = lower_short.starts_with("_xlnm.")
                    || lower_short.starts_with("_xlfn.")
                    || lower_short.starts_with("_xlpm.")
                    || lower_short.starts_with("_xlws.")
                    || matches!(
                        lower_short.as_str(),
                        "print_area"
                            | "print_titles"
                            | "_filterdatabase"
                            | "criteria"
                            | "extract"
                            | "database"
                    );

                names.push(LiveNameItem {
                    full_name,
                    short_name,
                    scope_sheet,
                    refers_to,
                    hidden: !visible,
                    comment,
                    is_built_in,
                });
            }
        }

        (sheets, names)
    }

    pub fn list_open_workbooks() -> Result<Vec<LiveWorkbookInfo>, String> {
        let _guard = ComGuard::init();
        let mut results: Vec<LiveWorkbookInfo> = collect_all_open_workbooks()
            .into_iter()
            .filter_map(|(host_id, app, wb)| read_workbook_info(&app, &wb, &host_id))
            .collect();
        results.sort_by(|a, b| b.is_active.cmp(&a.is_active).then(a.name.cmp(&b.name)));
        Ok(results)
    }

    pub fn get_workbook_snapshot(
        host_prog_id: &str,
        workbook_name: &str,
    ) -> Result<LiveWorkbookSnapshot, String> {
        let _guard = ComGuard::init();
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let workbook = read_workbook_info(&app, &wb, host_prog_id)
            .ok_or("Failed to inspect workbook metadata")?;
        let (sheets, names) = collect_sheets_and_names(&wb);
        Ok(LiveWorkbookSnapshot {
            workbook,
            sheets,
            names,
        })
    }

    /// Scan all defined names, formula cells, and data validation cells in the open workbook
    /// to build a live reference reverse-lookup map.
    pub fn scan_references(
        host_prog_id: &str,
        workbook_name: &str,
    ) -> Result<LiveReferenceScanResult, String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let (_sheets, names) = collect_sheets_and_names(&wb);

        let mut references_by_name: HashMap<String, Vec<LiveReferenceItem>> = HashMap::new();
        for n in &names {
            references_by_name.insert(n.full_name.clone(), Vec::new());
        }

        // 1. Other defined names referencing defined names
        for dn in &names {
            let hits = find_identifiers_in_formula(&dn.refers_to, &names, dn.scope_sheet.as_deref());
            for hit in hits {
                if hit.target_full_name.eq_ignore_ascii_case(&dn.full_name) {
                    continue;
                }
                if let Some(list) = references_by_name.get_mut(&hit.target_full_name) {
                    list.push(LiveReferenceItem {
                        source_type: "definedName".to_string(),
                        sheet_name: dn.scope_sheet.clone(),
                        location: dn.short_name.clone(),
                        formula: dn.refers_to.clone(),
                        match_start: hit.start,
                        match_end: hit.end,
                    });
                }
            }
        }

        let mut scanned_formula_cells = 0usize;

        // 2. Worksheet formula cells + data validations
        if let Some(ws_col) = get_prop(&wb, "Worksheets").ok().and_then(|v| v.as_dispatch()) {
            let ws_count = get_prop(&ws_col, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=ws_count {
                let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let ws_name = get_prop(&ws, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                let Some(used) = get_prop(&ws, "UsedRange").ok().and_then(|v| v.as_dispatch()) else {
                    continue;
                };

                // 2a. Formula cells via SpecialCells(xlCellTypeFormulas) + bulk SAFEARRAY read (100x faster!)
                if let Some(formula_cells) = call_method(
                    &used,
                    "SpecialCells",
                    vec![SafeVariant::from_i32(XL_CELL_TYPE_FORMULAS)],
                )
                .ok()
                .and_then(|v| v.as_dispatch())
                {
                    if let Some(areas) = get_prop(&formula_cells, "Areas").ok().and_then(|v| v.as_dispatch()) {
                        let area_count = get_prop(&areas, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                        for a in 1..=area_count {
                            let Some(area) = get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                                .ok()
                                .and_then(|v| v.as_dispatch())
                            else {
                                continue;
                            };
                            let base_row = get_prop(&area, "Row").ok().and_then(|v| v.as_i32()).unwrap_or(1);
                            let base_col = get_prop(&area, "Column").ok().and_then(|v| v.as_i32()).unwrap_or(1);

                            if let Some(grid) = get_prop(&area, "Formula").ok().and_then(|v| v.extract_formula_grid()) {
                                for (rel_r, rel_c, raw_f) in grid {
                                    if !raw_f.starts_with('=') {
                                        continue;
                                    }
                                    scanned_formula_cells += 1;
                                    let body = &raw_f[1..];
                                    let hits = find_identifiers_in_formula(body, &names, Some(&ws_name));
                                    if hits.is_empty() {
                                        continue;
                                    }
                                    let addr = format!(
                                        "{}{}",
                                        col_to_letters(base_col + rel_c - 1),
                                        base_row + rel_r - 1
                                    );
                                    for hit in hits {
                                        if let Some(list) = references_by_name.get_mut(&hit.target_full_name) {
                                            list.push(LiveReferenceItem {
                                                source_type: "cell".to_string(),
                                                sheet_name: Some(ws_name.clone()),
                                                location: addr.clone(),
                                                formula: body.to_string(),
                                                match_start: hit.start,
                                                match_end: hit.end,
                                            });
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // 2b. Data validation cells via SpecialCells(xlCellTypeAllValidation)
                if let Some(dv_cells) = call_method(
                    &used,
                    "SpecialCells",
                    vec![SafeVariant::from_i32(XL_CELL_TYPE_ALL_VALIDATION)],
                )
                .ok()
                .and_then(|v| v.as_dispatch())
                {
                    if let Some(areas) = get_prop(&dv_cells, "Areas").ok().and_then(|v| v.as_dispatch()) {
                        let area_count = get_prop(&areas, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                        for a in 1..=area_count {
                            let Some(area) = get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                                .ok()
                                .and_then(|v| v.as_dispatch())
                            else {
                                continue;
                            };
                            // Inspect the first cell of each contiguous validation area to avoid scanning 10,000 identical rows
                            let Some(first_cell) = get_indexed(&area, "Item", vec![SafeVariant::from_i32(1)])
                                .ok()
                                .and_then(|v| v.as_dispatch())
                            else {
                                continue;
                            };
                            let Some(val_obj) = get_prop(&first_cell, "Validation").ok().and_then(|v| v.as_dispatch()) else {
                                continue;
                            };
                            let area_addr = get_indexed(
                                &area,
                                "Address",
                                vec![SafeVariant::from_bool(false), SafeVariant::from_bool(false)],
                            )
                            .ok()
                            .and_then(|v| v.as_string())
                            .unwrap_or_else(|| "Validation".to_string());

                            for f_prop in ["Formula1", "Formula2"] {
                                let Some(raw_f) = get_prop(&val_obj, f_prop).ok().and_then(|v| v.as_string()) else {
                                    continue;
                                };
                                let body = raw_f.strip_prefix('=').unwrap_or(&raw_f);
                                if body.is_empty() {
                                    continue;
                                }
                                let hits = find_identifiers_in_formula(body, &names, Some(&ws_name));
                                for hit in hits {
                                    if let Some(list) = references_by_name.get_mut(&hit.target_full_name) {
                                        list.push(LiveReferenceItem {
                                            source_type: "dataValidation".to_string(),
                                            sheet_name: Some(ws_name.clone()),
                                            location: area_addr.clone(),
                                            formula: body.to_string(),
                                            match_start: hit.start,
                                            match_end: hit.end,
                                        });
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        Ok(LiveReferenceScanResult {
            references_by_name,
            scanned_formula_cells,
        })
    }

    pub fn goto_name(host_prog_id: &str, workbook_name: &str, full_name: &str) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let name_obj = find_name_object(&wb, full_name)?;

        let range = get_prop(&name_obj, "RefersToRange")
            .map_err(|_| "This defined name does not point to a valid cell range (it may be a constant, formula, external link, or #REF! error).".to_string())?
            .as_dispatch()
            .ok_or("Target range is empty")?;

        let _ = call_method(&wb, "Activate", vec![]);
        if let Some(ws) = get_prop(&range, "Worksheet").ok().and_then(|v| v.as_dispatch()) {
            let _ = call_method(&ws, "Activate", vec![]);
        }
        let _ = call_method(&range, "Select", vec![]);
        Ok(())
    }

    /// Jump directly to a referenced cell or range on a specific worksheet inside the open workbook.
    pub fn goto_cell(
        host_prog_id: &str,
        workbook_name: &str,
        sheet_name: &str,
        address: &str,
    ) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let ws_col = get_prop(&wb, "Worksheets")?
            .as_dispatch()
            .ok_or("Worksheets unavailable")?;
        let ws = get_indexed(&ws_col, "Item", vec![SafeVariant::from_str(sheet_name)])?
            .as_dispatch()
            .ok_or_else(|| format!("Worksheet not found: {sheet_name}"))?;
        let range = get_indexed(&ws, "Range", vec![SafeVariant::from_str(address)])?
            .as_dispatch()
            .ok_or_else(|| format!("Range not found: {sheet_name}!{address}"))?;

        let _ = call_method(&wb, "Activate", vec![]);
        let _ = call_method(&ws, "Activate", vec![]);
        let _ = call_method(&range, "Select", vec![]);
        Ok(())
    }

    pub fn set_names_visible(
        host_prog_id: &str,
        workbook_name: &str,
        full_names: &[String],
        visible: bool,
    ) -> Result<usize, String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let mut updated = 0usize;
        for full in full_names {
            if let Ok(obj) = find_name_object(&wb, full) {
                if put_prop(&obj, "Visible", SafeVariant::from_bool(visible)).is_ok() {
                    updated += 1;
                }
            }
        }
        Ok(updated)
    }

    pub fn delete_names(
        host_prog_id: &str,
        workbook_name: &str,
        full_names: &[String],
    ) -> Result<usize, String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let mut deleted = 0usize;
        for full in full_names {
            if let Ok(obj) = find_name_object(&wb, full) {
                if call_method(&obj, "Delete", vec![]).is_ok() {
                    deleted += 1;
                }
            }
        }
        Ok(deleted)
    }

    pub fn add_name(
        host_prog_id: &str,
        workbook_name: &str,
        name: &str,
        refers_to: &str,
        scope_sheet: Option<&str>,
        hidden: bool,
        comment: &str,
    ) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        add_name_on_workbook(&wb, name, refers_to, scope_sheet, hidden, comment)
    }

    fn add_name_on_workbook(
        wb: &IDispatch,
        name: &str,
        refers_to: &str,
        scope_sheet: Option<&str>,
        hidden: bool,
        comment: &str,
    ) -> Result<(), String> {
        let names_col = if let Some(sheet_name) = scope_sheet {
            let ws_col = get_prop(wb, "Worksheets")?
                .as_dispatch()
                .ok_or("Worksheets unavailable")?;
            let ws = get_indexed(&ws_col, "Item", vec![SafeVariant::from_str(sheet_name)])?
                .as_dispatch()
                .ok_or_else(|| format!("Worksheet not found: {sheet_name}"))?;
            get_prop(&ws, "Names")?
                .as_dispatch()
                .ok_or("Worksheet.Names unavailable")?
        } else {
            get_prop(wb, "Names")?
                .as_dispatch()
                .ok_or("Workbook.Names unavailable")?
        };

        let formula_val = if refers_to.starts_with('=') {
            refers_to.to_string()
        } else {
            format!("={refers_to}")
        };

        let created = call_method(
            &names_col,
            "Add",
            vec![SafeVariant::from_str(name), SafeVariant::from_str(&formula_val)],
        )?
        .as_dispatch()
        .ok_or("Failed to create defined name via COM")?;

        if hidden {
            let _ = put_prop(&created, "Visible", SafeVariant::from_bool(false));
        }
        if !comment.is_empty() {
            let _ = put_prop(&created, "Comment", SafeVariant::from_str(comment));
        }
        Ok(())
    }

    // Mirrors the Tauri IPC command surface; splitting into a struct would only move the noise.
    #[allow(clippy::too_many_arguments)]
    pub fn edit_name(
        host_prog_id: &str,
        workbook_name: &str,
        old_full_name: &str,
        new_short_name: &str,
        new_refers_to: &str,
        new_scope_sheet: Option<&str>,
        hidden: bool,
        comment: &str,
        sync_formulas: bool,
    ) -> Result<LiveEditResult, String> {
        let _guard = ComGuard::init();
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let obj = find_name_object(&wb, old_full_name)?;
        let (sheets, _) = collect_sheets_and_names(&wb);
        let (old_scope_sheet, old_short_name) = split_com_name(old_full_name, &sheets);

        let scope_changed = match (&old_scope_sheet, new_scope_sheet) {
            (None, None) => false,
            (Some(a), Some(b)) => !a.eq_ignore_ascii_case(b),
            _ => true,
        };
        let name_changed = old_short_name != new_short_name;

        let target_com_name = match new_scope_sheet {
            Some(sh) => format!("{}!{}", format_sheet_prefix(sh), new_short_name),
            None => new_short_name.to_string(),
        };

        let formula_val = if new_refers_to.starts_with('=') {
            new_refers_to.to_string()
        } else {
            format!("={new_refers_to}")
        };

        if scope_changed {
            // Native Excel/WPS COM cannot change Name.Parent directly — recreate in target scope, then delete old
            add_name_on_workbook(
                &wb,
                new_short_name,
                &formula_val,
                new_scope_sheet,
                hidden,
                comment,
            )?;
            call_method(&obj, "Delete", vec![])?;
        } else {
            put_prop(&obj, "RefersTo", SafeVariant::from_str(&formula_val))?;
            let _ = put_prop(&obj, "Visible", SafeVariant::from_bool(!hidden));
            let _ = put_prop(&obj, "Comment", SafeVariant::from_str(comment));
            if name_changed {
                put_prop(&obj, "Name", SafeVariant::from_str(&target_com_name))?;
            }
        }

        let mut updated_formulas = 0usize;
        let mut skipped_array_formulas = 0usize;

        if sync_formulas && (name_changed || scope_changed) {
            let _perf = AppPerfGuard::enter(&app);

            // 1. Update other defined names' RefersTo formulas
            if let Some(names_col) = get_prop(&wb, "Names").ok().and_then(|v| v.as_dispatch()) {
                let n_count = get_prop(&names_col, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                for i in 1..=n_count {
                    if let Some(other) = get_indexed(&names_col, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    {
                        let other_name = get_prop(&other, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                        if other_name.eq_ignore_ascii_case(&target_com_name) {
                            continue;
                        }
                        let (other_scope, _) = split_com_name(&other_name, &sheets);
                        if let Some(raw_f) = get_prop(&other, "RefersTo").ok().and_then(|v| v.as_string()) {
                            let body = raw_f.strip_prefix('=').unwrap_or(&raw_f);
                            let (rewritten, count) = rewrite_formula_identifier(
                                body,
                                &old_short_name,
                                new_short_name,
                                old_scope_sheet.as_deref(),
                                new_scope_sheet,
                                other_scope.as_deref().unwrap_or(""),
                            );
                            if count > 0 {
                                let _ = put_prop(
                                    &other,
                                    "RefersTo",
                                    SafeVariant::from_str(&format!("={rewritten}")),
                                );
                                updated_formulas += count;
                            }
                        }
                    }
                }
            }

            // 2. Update formula cells (protecting CSE array formulas!)
            if let Some(ws_col) = get_prop(&wb, "Worksheets").ok().and_then(|v| v.as_dispatch()) {
                let ws_count = get_prop(&ws_col, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                for i in 1..=ws_count {
                    let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let ws_name = get_prop(&ws, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                    let Some(used) = get_prop(&ws, "UsedRange").ok().and_then(|v| v.as_dispatch()) else {
                        continue;
                    };
                    let Ok(formula_cells_var) = call_method(
                        &used,
                        "SpecialCells",
                        vec![SafeVariant::from_i32(XL_CELL_TYPE_FORMULAS)],
                    ) else {
                        continue;
                    };
                    let Some(formula_cells) = formula_cells_var.as_dispatch() else {
                        continue;
                    };
                    let Some(areas) = get_prop(&formula_cells, "Areas").ok().and_then(|v| v.as_dispatch()) else {
                        continue;
                    };
                    let area_count = get_prop(&areas, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                    for a in 1..=area_count {
                        let Some(area) = get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                            .ok()
                            .and_then(|v| v.as_dispatch())
                        else {
                            continue;
                        };
                        // Bulk-read entire area via SAFEARRAY, then only touch cells that actually matched!
                        if let Some(grid) = get_prop(&area, "Formula").ok().and_then(|v| v.extract_formula_grid()) {
                            for (rel_r, rel_c, raw_f) in grid {
                                if !raw_f.starts_with('=') {
                                    continue;
                                }
                                let (rewritten, count) = rewrite_formula_identifier(
                                    &raw_f[1..],
                                    &old_short_name,
                                    new_short_name,
                                    old_scope_sheet.as_deref(),
                                    new_scope_sheet,
                                    &ws_name,
                                );
                                if count == 0 {
                                    continue;
                                }
                                let Some(cell) = get_indexed(
                                    &area,
                                    "Cells",
                                    vec![SafeVariant::from_i32(rel_r), SafeVariant::from_i32(rel_c)],
                                )
                                .ok()
                                .and_then(|v| v.as_dispatch())
                                else {
                                    continue;
                                };
                                let has_array = get_prop(&cell, "HasArray")
                                    .ok()
                                    .and_then(|v| v.as_bool())
                                    .unwrap_or(false);
                                if has_array {
                                    skipped_array_formulas += 1;
                                    continue;
                                }
                                if put_prop(
                                    &cell,
                                    "Formula",
                                    SafeVariant::from_str(&format!("={rewritten}")),
                                )
                                .is_ok()
                                {
                                    updated_formulas += count;
                                }
                            }
                        }
                    }
                }
            }
        }

        Ok(LiveEditResult {
            updated_formulas,
            skipped_array_formulas,
        })
    }

    pub fn get_selection(
        host_prog_id: &str,
        workbook_name: &str,
    ) -> Result<Option<LiveSelectionInfo>, String> {
        let _guard = ComGuard::init();
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let Some(sel) = get_prop(&app, "Selection").ok().and_then(|v| v.as_dispatch()) else {
            return Ok(None);
        };
        let Some(ws) = get_prop(&sel, "Worksheet").ok().and_then(|v| v.as_dispatch()) else {
            return Ok(None);
        };
        let Some(sheet_name) = get_prop(&ws, "Name").ok().and_then(|v| v.as_string()) else {
            return Ok(None);
        };
        // Verify selection belongs to the target workbook (fall back to ActiveSheet selection if same workbook)
        if let Some(parent_wb) = get_prop(&ws, "Parent").ok().and_then(|v| v.as_dispatch()) {
            let sel_wb_name = get_prop(&parent_wb, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
            let target_wb_name = get_prop(&wb, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
            if !sel_wb_name.eq_ignore_ascii_case(&target_wb_name) {
                return Ok(None);
            }
        }
        let Some(address) = get_indexed(
            &sel,
            "Address",
            vec![SafeVariant::from_bool(true), SafeVariant::from_bool(true)],
        )
        .ok()
        .and_then(|v| v.as_string()) else {
            return Ok(None);
        };
        if address.is_empty() {
            return Ok(None);
        }
        let prefix = format_sheet_prefix(&sheet_name);
        let refers_to = address
            .split(',')
            .map(|part| format!("{prefix}!{}", part.trim()))
            .collect::<Vec<_>>()
            .join(",");

        Ok(Some(LiveSelectionInfo {
            sheet_name,
            address,
            refers_to,
        }))
    }

    pub fn inline_delete_names(
        host_prog_id: &str,
        workbook_name: &str,
        full_names: &[String],
    ) -> Result<LiveInlineDeleteResult, String> {
        let _guard = ComGuard::init();
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let (sheets, all_names) = collect_sheets_and_names(&wb);
        let _perf = AppPerfGuard::enter(&app);

        let mut deleted_count = 0usize;
        let mut updated_formulas = 0usize;
        let mut skipped_array_formulas = 0usize;

        for full in full_names {
            let Some(target) = all_names
                .iter()
                .find(|n| n.full_name.eq_ignore_ascii_case(full))
            else {
                continue;
            };

            let inlined_expr = format_inline_expression(&target.refers_to);

            // 1. Inline inside other defined names
            if let Some(names_col) = get_prop(&wb, "Names").ok().and_then(|v| v.as_dispatch()) {
                let n_count = get_prop(&names_col, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                for i in 1..=n_count {
                    if let Some(other) = get_indexed(&names_col, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    {
                        let other_name = get_prop(&other, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                        if other_name.eq_ignore_ascii_case(&target.full_name) {
                            continue;
                        }
                        let (other_scope, _) = split_com_name(&other_name, &sheets);
                        if let Some(raw_f) = get_prop(&other, "RefersTo").ok().and_then(|v| v.as_string()) {
                            let body = raw_f.strip_prefix('=').unwrap_or(&raw_f);
                            let (rewritten, count) = rewrite_formula_identifier_inline(
                                body,
                                &target.short_name,
                                target.scope_sheet.as_deref(),
                                &inlined_expr,
                                other_scope.as_deref().unwrap_or(""),
                            );
                            if count > 0 {
                                let _ = put_prop(
                                    &other,
                                    "RefersTo",
                                    SafeVariant::from_str(&format!("={rewritten}")),
                                );
                                updated_formulas += count;
                            }
                        }
                    }
                }
            }

            // 2. Inline inside worksheet formula cells via SAFEARRAY
            if let Some(ws_col) = get_prop(&wb, "Worksheets").ok().and_then(|v| v.as_dispatch()) {
                let ws_count = get_prop(&ws_col, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                for i in 1..=ws_count {
                    let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let ws_name = get_prop(&ws, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                    let Some(used) = get_prop(&ws, "UsedRange").ok().and_then(|v| v.as_dispatch()) else {
                        continue;
                    };
                    let Ok(formula_cells_var) = call_method(
                        &used,
                        "SpecialCells",
                        vec![SafeVariant::from_i32(XL_CELL_TYPE_FORMULAS)],
                    ) else {
                        continue;
                    };
                    let Some(formula_cells) = formula_cells_var.as_dispatch() else {
                        continue;
                    };
                    let Some(areas) = get_prop(&formula_cells, "Areas").ok().and_then(|v| v.as_dispatch()) else {
                        continue;
                    };
                    let area_count = get_prop(&areas, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                    for a in 1..=area_count {
                        let Some(area) = get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                            .ok()
                            .and_then(|v| v.as_dispatch())
                        else {
                            continue;
                        };
                        if let Some(grid) = get_prop(&area, "Formula").ok().and_then(|v| v.extract_formula_grid()) {
                            for (rel_r, rel_c, raw_f) in grid {
                                if !raw_f.starts_with('=') {
                                    continue;
                                }
                                let (rewritten, count) = rewrite_formula_identifier_inline(
                                    &raw_f[1..],
                                    &target.short_name,
                                    target.scope_sheet.as_deref(),
                                    &inlined_expr,
                                    &ws_name,
                                );
                                if count == 0 {
                                    continue;
                                }
                                let Some(cell) = get_indexed(
                                    &area,
                                    "Cells",
                                    vec![SafeVariant::from_i32(rel_r), SafeVariant::from_i32(rel_c)],
                                )
                                .ok()
                                .and_then(|v| v.as_dispatch())
                                else {
                                    continue;
                                };
                                let has_array = get_prop(&cell, "HasArray")
                                    .ok()
                                    .and_then(|v| v.as_bool())
                                    .unwrap_or(false);
                                if has_array {
                                    skipped_array_formulas += 1;
                                    continue;
                                }
                                if put_prop(
                                    &cell,
                                    "Formula",
                                    SafeVariant::from_str(&format!("={rewritten}")),
                                )
                                .is_ok()
                                {
                                    updated_formulas += count;
                                }
                            }
                        }
                    }
                }
            }

            // 3. Delete the defined name object
            if let Ok(obj) = find_name_object(&wb, full) {
                if call_method(&obj, "Delete", vec![]).is_ok() {
                    deleted_count += 1;
                }
            }
        }

        Ok(LiveInlineDeleteResult {
            deleted_count,
            updated_formulas,
            skipped_array_formulas,
        })
    }

    pub fn save_workbook(host_prog_id: &str, workbook_name: &str) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let _ = call_method(&wb, "Save", vec![])?;
        Ok(())
    }
}

#[cfg(windows)]
pub use win_com::{
    add_name, delete_names, edit_name, get_selection, get_workbook_snapshot, goto_cell, goto_name,
    inline_delete_names, list_open_workbooks, save_workbook, scan_references, set_names_visible,
};

#[cfg(not(windows))]
pub fn list_open_workbooks() -> Result<Vec<LiveWorkbookInfo>, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn get_workbook_snapshot(_h: &str, _w: &str) -> Result<LiveWorkbookSnapshot, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn scan_references(_h: &str, _w: &str) -> Result<LiveReferenceScanResult, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn goto_name(_h: &str, _w: &str, _f: &str) -> Result<(), String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn goto_cell(_h: &str, _w: &str, _s: &str, _a: &str) -> Result<(), String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn set_names_visible(_h: &str, _w: &str, _f: &[String], _v: bool) -> Result<usize, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn delete_names(_h: &str, _w: &str, _f: &[String]) -> Result<usize, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn add_name(_h: &str, _w: &str, _n: &str, _r: &str, _s: Option<&str>, _hi: bool, _c: &str) -> Result<(), String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn edit_name(
    _h: &str,
    _w: &str,
    _of: &str,
    _ns: &str,
    _nr: &str,
    _nsc: Option<&str>,
    _hi: bool,
    _c: &str,
    _sf: bool,
) -> Result<LiveEditResult, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn get_selection(_h: &str, _w: &str) -> Result<Option<LiveSelectionInfo>, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn inline_delete_names(
    _h: &str,
    _w: &str,
    _f: &[String],
) -> Result<LiveInlineDeleteResult, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn save_workbook(_h: &str, _w: &str) -> Result<(), String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn splits_com_names_with_quotes_and_scopes() {
        let sheets = vec!["利润表".to_string(), "Summary Sheet".to_string()];
        assert_eq!(split_com_name("Revenue", &sheets), (None, "Revenue".to_string()));
        assert_eq!(
            split_com_name("利润表!LocalTax", &sheets),
            (Some("利润表".to_string()), "LocalTax".to_string())
        );
        assert_eq!(
            split_com_name("'Summary Sheet'!LocalTax", &sheets),
            (Some("Summary Sheet".to_string()), "LocalTax".to_string())
        );
    }

    #[test]
    fn rewrites_formula_identifiers_and_scope_narrowing_safely() {
        let (out, count) = rewrite_formula_identifier(
            r#"IF(Table1[Revenue]>0, "Revenue", Revenue + RevenueTotal + 'Summary Sheet'!TaxRate)"#,
            "Revenue",
            "NetRevenue",
            None,
            None,
            "利润表",
        );
        assert_eq!(count, 1);
        assert_eq!(
            out,
            r#"IF(Table1[Revenue]>0, "Revenue", NetRevenue + RevenueTotal + 'Summary Sheet'!TaxRate)"#
        );

        // Narrowing Workbook TaxRate -> 'Summary Sheet' adds qualifier on other sheet
        let (out2, count2) = rewrite_formula_identifier(
            "TaxRate * 100",
            "TaxRate",
            "TaxRate",
            None,
            Some("Summary Sheet"),
            "利润表",
        );
        assert_eq!(count2, 1);
        assert_eq!(out2, "'Summary Sheet'!TaxRate * 100");

        // Widening 'Summary Sheet'!TaxRate -> Workbook strips redundant qualifier
        let (out3, count3) = rewrite_formula_identifier(
            "'Summary Sheet'!TaxRate * 100",
            "TaxRate",
            "GlobalTax",
            Some("Summary Sheet"),
            None,
            "利润表",
        );
        assert_eq!(count3, 1);
        assert_eq!(out3, "GlobalTax * 100");

        // Moving SheetA -> 'Sheet B' swaps prefix on SheetC and strips inside 'Sheet B'
        let (out4, count4) = rewrite_formula_identifier(
            "SheetA!Rate + 1",
            "Rate",
            "Rate",
            Some("SheetA"),
            Some("Sheet B"),
            "Sheet B",
        );
        assert_eq!(count4, 1);
        assert_eq!(out4, "Rate + 1");

        assert_eq!(col_to_letters(1), "A");
        assert_eq!(col_to_letters(26), "Z");
        assert_eq!(col_to_letters(27), "AA");
        assert_eq!(col_to_letters(703), "AAA");

        assert_eq!(
            format_inline_expression("'利润表'!$B$2:$B$10"),
            "'利润表'!$B$2:$B$10"
        );
        assert_eq!(format_inline_expression("A1+B1"), "(A1+B1)");
        let (inlined_formula, inlined_count) = rewrite_formula_identifier_inline(
            "2*TotalCost + '利润表'!TotalCost",
            "TotalCost",
            None,
            &format_inline_expression("'利润表'!$C$2+'利润表'!$D$2"),
            "利润表",
        );
        assert_eq!(inlined_count, 2);
        assert_eq!(
            inlined_formula,
            "2*('利润表'!$C$2+'利润表'!$D$2) + ('利润表'!$C$2+'利润表'!$D$2)"
        );
    }

    #[test]
    fn finds_identifiers_with_utf16_offsets_for_chinese_names() {
        let names = vec![LiveNameItem {
            full_name: "营业收入".to_string(),
            short_name: "营业收入".to_string(),
            scope_sheet: None,
            refers_to: "'利润表'!$B$2:$B$10".to_string(),
            hidden: false,
            comment: String::new(),
            is_built_in: false,
        }];
        let formula = r#"SUM(营业收入)*0.13"#;
        let hits = find_identifiers_in_formula(formula, &names, Some("利润表"));
        assert_eq!(hits.len(), 1);
        // UTF-16 code units: "SUM(" is 4, "营业收入" is 4 -> [4, 8)
        assert_eq!((hits[0].start, hits[0].end), (4, 8));
    }

    #[cfg(windows)]
    #[test]
    #[ignore]
    fn wps_live_e2e_smoke_test() {
        let test_path = std::env::var("SNM_SMOKE_XLSX")
            .expect("Set SNM_SMOKE_XLSX to a temporary .xlsx path before running smoke test");
        let wbs = list_open_workbooks().expect("list_open_workbooks failed");
        println!("Open workbooks detected: {:?}", wbs);
        let wb = wbs
            .iter()
            .find(|w| {
                w.full_name.eq_ignore_ascii_case(&test_path)
                    || test_path.to_lowercase().ends_with(&w.name.to_lowercase())
            })
            .expect("Smoke test workbook not found in running WPS/Excel");

        let snap = get_workbook_snapshot(&wb.host_prog_id, &wb.name)
            .expect("get_workbook_snapshot failed");
        println!("Sheets: {:?}, Names count: {}", snap.sheets, snap.names.len());
        assert!(snap.sheets.iter().any(|s| s == "利润表"));
        assert!(snap.names.iter().any(|n| n.short_name == "Revenue"));
        assert!(snap.names.iter().any(|n| n.short_name == "HiddenTag" && n.hidden));

        let refs = scan_references(&wb.host_prog_id, &wb.name).expect("scan_references failed");
        println!(
            "Scanned formula cells: {}, refs: {:?}",
            refs.scanned_formula_cells, refs.references_by_name
        );
        let rev_refs = refs
            .references_by_name
            .get("Revenue")
            .expect("Revenue entry missing");
        assert!(!rev_refs.is_empty(), "Expected live references for Revenue");

        let sel = get_selection(&wb.host_prog_id, &wb.name).expect("get_selection failed");
        println!("Current selection: {:?}", sel);

        add_name(
            &wb.host_prog_id,
            &wb.name,
            "AddedLiveName",
            "'利润表'!$A$1:$A$3",
            None,
            false,
            "smoke",
        )
        .expect("add_name failed");

        let edit_res = edit_name(
            &wb.host_prog_id,
            &wb.name,
            "Revenue",
            "NetRevenue",
            "'利润表'!$B$2:$B$5",
            None,
            false,
            "renamed",
            true,
        )
        .expect("edit_name rename failed");
        println!("Rename result (WPS auto-syncs Name.Name natively): {:?}", edit_res);

        // Verify live formula in E2 now references NetRevenue (whether updated natively by WPS or by our fallback)
        let refs_after_rename =
            scan_references(&wb.host_prog_id, &wb.name).expect("scan after rename failed");
        let net_rev_refs = refs_after_rename
            .references_by_name
            .get("NetRevenue")
            .expect("NetRevenue refs missing after rename");
        println!("Refs for NetRevenue after rename: {:?}", net_rev_refs);
        assert!(
            net_rev_refs.iter().any(|r| r.location == "E2" && r.formula == "SUM(NetRevenue)"),
            "Expected E2 formula to become SUM(NetRevenue)"
        );

        // Verify scope move (Workbook -> Worksheet '利润表')
        let scope_res = edit_name(
            &wb.host_prog_id,
            &wb.name,
            "NetRevenue",
            "LocalRevenue",
            "'利润表'!$B$2:$B$5",
            Some("利润表"),
            false,
            "moved scope",
            true,
        )
        .expect("scope move edit_name failed");
        println!("Scope move result: {:?}", scope_res);
        assert!(
            scope_res.updated_formulas >= 1,
            "Expected >=1 rewritten formula on cross-scope move"
        );

        let inline_res = inline_delete_names(
            &wb.host_prog_id,
            &wb.name,
            &["TotalCost".to_string()],
        )
        .expect("inline_delete_names failed");
        println!("Inline delete result: {:?}", inline_res);
        assert_eq!(inline_res.deleted_count, 1);
        assert!(inline_res.updated_formulas >= 1);

        let snap_after = get_workbook_snapshot(&wb.host_prog_id, &wb.name)
            .expect("snapshot after edits failed");
        assert!(snap_after
            .names
            .iter()
            .any(|n| n.short_name == "LocalRevenue" && n.scope_sheet.as_deref() == Some("利润表")));
        assert!(snap_after.names.iter().any(|n| n.short_name == "AddedLiveName"));
        assert!(!snap_after.names.iter().any(|n| n.short_name == "TotalCost"));
        // Verify WPS internal _xlfn.* name is safely flagged as built-in!
        for n in &snap_after.names {
            if n.short_name.to_ascii_lowercase().starts_with("_xlfn.") {
                assert!(n.is_built_in, "_xlfn.* internal name must be protected as built-in");
            }
        }
        println!("WPS 12.1 live COM smoke test PASSED completely!");
    }
}
