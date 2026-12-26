use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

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
    pub skipped_protected_cells: usize,
    pub failed_formula_cells: usize,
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
    pub skipped_protected_cells: usize,
    pub retained_names: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveNameValueItem {
    pub id: String,
    pub name: String,
    pub scope_name: String,
    pub refers_to: String,
    pub kind: String,
    pub numeric_value: Option<f64>,
    pub raw_text: String,
    pub display_text: String,
    pub date1904: bool,
    pub note: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWorkbookNameValuesResult {
    pub file_name: String,
    pub date1904: bool,
    pub values: Vec<LiveNameValueItem>,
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
        let sheet = if raw_prefix.starts_with('\'')
            && raw_prefix.ends_with('\'')
            && raw_prefix.len() >= 2
        {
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

fn is_cell_reference_like(name: &str) -> bool {
    let bytes = name.as_bytes();
    if bytes.is_empty() {
        return false;
    }

    // A1-style: 1..=3 ASCII letters followed by 1..=7 ASCII digits, col 1..=16384 (XFD), row 1..=1048576
    let mut letter_end = 0usize;
    while letter_end < bytes.len() && bytes[letter_end].is_ascii_alphabetic() {
        letter_end += 1;
    }
    if (1..=3).contains(&letter_end)
        && letter_end < bytes.len()
        && bytes.len() - letter_end <= 7
        && bytes[letter_end..].iter().all(|b| b.is_ascii_digit())
    {
        let mut col: u32 = 0;
        for &b in &bytes[..letter_end] {
            col = col * 26 + ((b.to_ascii_uppercase() - b'A') as u32 + 1);
        }
        if let Ok(row) = name[letter_end..].parse::<u32>() {
            if (1..=16_384).contains(&col) && (1..=1_048_576).contains(&row) {
                return true;
            }
        }
    }

    // R1C1-style: ^[Rr]\d*[Cc]\d*$
    if matches!(bytes[0], b'R' | b'r') {
        let mut idx = 1;
        while idx < bytes.len() && bytes[idx].is_ascii_digit() {
            idx += 1;
        }
        if idx < bytes.len() && matches!(bytes[idx], b'C' | b'c') {
            idx += 1;
            if bytes[idx..].iter().all(|b| b.is_ascii_digit()) {
                return true;
            }
        }
    }

    false
}

/// Quote a sheet name for Excel formula/COM prefix when needed.
pub fn format_sheet_prefix(sheet: &str) -> String {
    let needs_quote = sheet.is_empty()
        || sheet.chars().any(|c| !c.is_alphanumeric() && c != '_')
        || sheet
            .chars()
            .next()
            .map(|c| c.is_ascii_digit())
            .unwrap_or(false)
        || is_cell_reference_like(sheet);
    if needs_quote {
        format!("'{}'", sheet.replace('\'', "''"))
    } else {
        sheet.to_string()
    }
}

#[derive(Debug, Clone)]
struct ScannedIdent {
    /// Byte offset of identifier match start (after optional `_xlfn.`)
    check_start: usize,
    /// Byte offset of identifier end
    end: usize,
    /// Identifier text without optional `_xlfn.` prefix
    check_name: String,
    /// Whether preceded by a `!` qualifier
    has_bang: bool,
    /// Local sheet name before `!`, or None if external workbook qualifier (`[1]Sheet1!` / `'[1]Sheet'!`)
    bang_sheet: Option<String>,
    /// Start byte offset of sheet qualifier token (when `has_bang` is true)
    qualifier_start: Option<usize>,
}

#[derive(Debug, Clone)]
enum LightTokKind {
    Ident,
    Str,
    Bracket,
    Op(char),
    Other,
}

#[derive(Debug, Clone)]
struct LightTok {
    kind: LightTokKind,
    start: usize,
    end: usize,
}

fn tokenize_light(formula: &str) -> Vec<LightTok> {
    let chars: Vec<(usize, char)> = formula.char_indices().collect();
    let len = chars.len();
    let mut i = 0usize;
    let mut out = Vec::new();
    while i < len {
        let (byte_pos, ch) = chars[i];
        if ch.is_whitespace() {
            i += 1;
            continue;
        }
        if ch == '"' {
            let start = byte_pos;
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
            let end = if i < len { chars[i].0 } else { formula.len() };
            out.push(LightTok {
                kind: LightTokKind::Str,
                start,
                end,
            });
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
            out.push(LightTok {
                kind: LightTokKind::Other,
                start,
                end,
            });
            continue;
        }
        if ch == '[' {
            let start = byte_pos;
            let mut depth = 0i32;
            while i < len {
                if chars[i].1 == '\'' && i + 1 < len {
                    i += 2;
                    continue;
                }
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
            let end = if i < len { chars[i].0 } else { formula.len() };
            out.push(LightTok {
                kind: LightTokKind::Bracket,
                start,
                end,
            });
            continue;
        }
        if ch.is_alphabetic() || ch == '_' || ch == '\\' || ch == '$' {
            let start = byte_pos;
            i += 1;
            while i < len {
                let c = chars[i].1;
                if c.is_alphanumeric() || c == '_' || c == '.' || c == '$' || c == '?' || c == '\\'
                {
                    i += 1;
                } else {
                    break;
                }
            }
            let end = if i < len { chars[i].0 } else { formula.len() };
            out.push(LightTok {
                kind: LightTokKind::Ident,
                start,
                end,
            });
            continue;
        }
        let end = if i + 1 < len {
            chars[i + 1].0
        } else {
            formula.len()
        };
        if matches!(ch, '(' | ')' | ',' | '!' | '&') {
            out.push(LightTok {
                kind: LightTokKind::Op(ch),
                start: byte_pos,
                end,
            });
        } else {
            out.push(LightTok {
                kind: LightTokKind::Other,
                start: byte_pos,
                end,
            });
        }
        i += 1;
    }
    out
}

fn strip_xlfn_lower(ident: &str) -> String {
    let lower = ident.to_lowercase();
    if let Some(rest) = lower.strip_prefix("_xlfn.") {
        rest.to_string()
    } else {
        lower
    }
}

/// Compute start byte offsets of identifier tokens shadowed by local `LET(...)` / `LAMBDA(...)` bindings.
/// Mirrors TypeScript `computeLocalShadowedTokenIndices` exactly.
fn compute_local_shadowed_byte_starts(formula: &str) -> HashSet<usize> {
    let tokens = tokenize_light(formula);
    let mut match_close: HashMap<usize, usize> = HashMap::new();
    let mut stack: Vec<usize> = Vec::new();
    for (idx, t) in tokens.iter().enumerate() {
        match t.kind {
            LightTokKind::Op('(') => stack.push(idx),
            LightTokKind::Op(')') => {
                if let Some(open) = stack.pop() {
                    match_close.insert(open, idx);
                }
            }
            _ => {}
        }
    }

    fn split_args(tokens: &[LightTok], open: usize, close: usize) -> Vec<(usize, usize)> {
        let mut args = Vec::new();
        let mut start = open + 1;
        let mut depth = 0i32;
        for (i, t) in tokens.iter().enumerate().take(close).skip(open + 1) {
            match t.kind {
                LightTokKind::Op('(') => depth += 1,
                LightTokKind::Op(')') => depth = (depth - 1).max(0),
                LightTokKind::Op(',') if depth == 0 => {
                    args.push((start, i));
                    start = i + 1;
                }
                _ => {}
            }
        }
        args.push((start, close));
        args
    }

    fn single_unqualified_ident(
        formula: &str,
        tokens: &[LightTok],
        start: usize,
        end: usize,
    ) -> Option<usize> {
        if end != start + 1 {
            return None;
        }
        if matches!(tokens[start].kind, LightTokKind::Ident)
            && !formula[tokens[start].start..tokens[start].end].contains('$')
        {
            Some(start)
        } else {
            None
        }
    }

    fn walk(
        formula: &str,
        tokens: &[LightTok],
        match_close: &HashMap<usize, usize>,
        start: usize,
        end: usize,
        active_shadows: &HashSet<String>,
        out: &mut HashSet<usize>,
    ) {
        let mut i = start;
        while i < end {
            if matches!(tokens[i].kind, LightTokKind::Ident) {
                let raw = &formula[tokens[i].start..tokens[i].end];
                let lower = strip_xlfn_lower(raw);
                let next_is_open =
                    i + 1 < end && matches!(tokens[i + 1].kind, LightTokKind::Op('('));
                if (lower == "let" || lower == "lambda") && next_is_open {
                    if let Some(&close_idx) = match_close.get(&(i + 1)) {
                        if close_idx < end {
                            let args = split_args(tokens, i + 1, close_idx);
                            if lower == "let" && args.len() >= 3 {
                                let mut local = active_shadows.clone();
                                let pair_count = (args.len() - 1) / 2;
                                for p in 0..pair_count {
                                    let (ns, ne) = args[p * 2];
                                    let (vs, ve) = args[p * 2 + 1];
                                    if let Some(decl_idx) =
                                        single_unqualified_ident(formula, tokens, ns, ne)
                                    {
                                        out.insert(tokens[decl_idx].start);
                                        walk(formula, tokens, match_close, vs, ve, &local, out);
                                        let decl_name = strip_xlfn_lower(
                                            &formula[tokens[decl_idx].start..tokens[decl_idx].end],
                                        );
                                        local.insert(decl_name);
                                    } else {
                                        walk(formula, tokens, match_close, ns, ne, &local, out);
                                        walk(formula, tokens, match_close, vs, ve, &local, out);
                                    }
                                }
                                for &(rs, re) in args.iter().skip(pair_count * 2) {
                                    walk(formula, tokens, match_close, rs, re, &local, out);
                                }
                                i = close_idx + 1;
                                continue;
                            }
                            if lower == "lambda" && args.len() >= 2 {
                                let mut local = active_shadows.clone();
                                for &(ps, pe) in args.iter().take(args.len() - 1) {
                                    if let Some(decl_idx) =
                                        single_unqualified_ident(formula, tokens, ps, pe)
                                    {
                                        out.insert(tokens[decl_idx].start);
                                        let decl_name = strip_xlfn_lower(
                                            &formula[tokens[decl_idx].start..tokens[decl_idx].end],
                                        );
                                        local.insert(decl_name);
                                    } else {
                                        walk(formula, tokens, match_close, ps, pe, &local, out);
                                    }
                                }
                                let (bs, be) = args[args.len() - 1];
                                walk(formula, tokens, match_close, bs, be, &local, out);
                                i = close_idx + 1;
                                continue;
                            }
                        }
                    }
                }

                if !active_shadows.is_empty() && active_shadows.contains(&lower) {
                    let preceded_by_bang =
                        i > 0 && matches!(tokens[i - 1].kind, LightTokKind::Op('!'));
                    let followed_by_bang =
                        i + 1 < tokens.len() && matches!(tokens[i + 1].kind, LightTokKind::Op('!'));
                    let followed_by_bracket =
                        i + 1 < tokens.len() && matches!(tokens[i + 1].kind, LightTokKind::Bracket);
                    if !preceded_by_bang && !followed_by_bang && !followed_by_bracket {
                        out.insert(tokens[i].start);
                    }
                }
            }
            i += 1;
        }
    }

    let mut shadowed = HashSet::new();
    let empty = HashSet::new();
    walk(
        formula,
        &tokens,
        &match_close,
        0,
        tokens.len(),
        &empty,
        &mut shadowed,
    );
    shadowed
}

/// Unified single-pass Excel formula scanner shared by both reference lookup and formula rewriting.
/// Handles strings, quoted sheets, external brackets `[1]Sheet1!Name`, escaped `']` in structured
/// table refs, 3D sheet ranges `Sheet1:Sheet3!A1`, cell addresses, `_xlfn.` prefixes,
/// and local `LET`/`LAMBDA` parameter shadowing.
fn scan_formula_identifiers(formula: &str) -> Vec<ScannedIdent> {
    if formula.is_empty() {
        return Vec::new();
    }

    let lower_ascii = formula.to_ascii_lowercase();
    let local_shadowed: Option<HashSet<usize>> =
        if lower_ascii.contains("let") || lower_ascii.contains("lambda") {
            Some(compute_local_shadowed_byte_starts(formula))
        } else {
            None
        };

    let chars: Vec<(usize, char)> = formula.char_indices().collect();
    let len = chars.len();
    let mut i = 0usize;
    let mut out = Vec::new();

    let mut prev_non_ws_is_bang = false;
    let mut prev_bang_sheet: Option<String> = None;
    let mut prev_qualifier_start: Option<usize> = None;
    let mut prev_token_was_bracket = false;

    while i < len {
        let (byte_pos, ch) = chars[i];
        if ch.is_whitespace() {
            i += 1;
            continue;
        }

        // String literal "..." with "" escape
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
            prev_token_was_bracket = false;
            continue;
        }

        // Quoted sheet prefix '...' with '' escape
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
                prev_bang_sheet = if inner.contains('[') || prev_token_was_bracket {
                    None
                } else {
                    Some(inner)
                };
                prev_qualifier_start = Some(start);
                prev_token_was_bracket = false;
                i = j + 1;
            } else {
                prev_non_ws_is_bang = false;
                prev_bang_sheet = None;
                prev_qualifier_start = None;
                prev_token_was_bracket = false;
            }
            continue;
        }

        // Bracket block [...] (external workbook [1] or structured table ref with ' escape)
        if ch == '[' {
            let mut depth = 0i32;
            while i < len {
                if chars[i].1 == '\'' && i + 1 < len {
                    i += 2;
                    continue;
                }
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
            prev_token_was_bracket = true;
            continue;
        }

        // Identifier
        if ch.is_alphabetic() || ch == '_' || ch == '\\' || ch == '$' {
            let start = byte_pos;
            i += 1;
            while i < len {
                let c = chars[i].1;
                if c.is_alphanumeric() || c == '_' || c == '.' || c == '$' || c == '?' || c == '\\'
                {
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

            // Sheet qualifier before '!' (e.g. Sheet1!Name or [1]Sheet1!Name)
            if j < len && chars[j].1 == '!' {
                prev_non_ws_is_bang = true;
                prev_bang_sheet = if prev_token_was_bracket {
                    None
                } else {
                    Some(ident.to_string())
                };
                prev_qualifier_start = Some(start);
                prev_token_was_bracket = false;
                i = j + 1;
                continue;
            }

            // First sheet of a 3D range (e.g. Sheet1:Sheet3!A1)
            let mut is_3d_sheet_start = false;
            if j < len && chars[j].1 == ':' {
                let mut k = j + 1;
                while k < len && chars[k].1.is_whitespace() {
                    k += 1;
                }
                if k < len {
                    if chars[k].1 == '\'' {
                        k += 1;
                        while k < len {
                            if chars[k].1 == '\'' {
                                if k + 1 < len && chars[k + 1].1 == '\'' {
                                    k += 2;
                                    continue;
                                }
                                k += 1;
                                break;
                            }
                            k += 1;
                        }
                    } else if chars[k].1.is_alphabetic() || chars[k].1 == '_' {
                        k += 1;
                        while k < len {
                            let c = chars[k].1;
                            if c.is_alphanumeric() || c == '_' || c == '.' {
                                k += 1;
                            } else {
                                break;
                            }
                        }
                    }
                    while k < len && chars[k].1.is_whitespace() {
                        k += 1;
                    }
                    if k < len && chars[k].1 == '!' {
                        is_3d_sheet_start = true;
                    }
                }
            }

            let is_table_name = j < len && chars[j].1 == '[';
            let is_local_shadowed = local_shadowed
                .as_ref()
                .map(|s| s.contains(&start))
                .unwrap_or(false);

            if !is_3d_sheet_start && !is_table_name && !is_local_shadowed && !ident.contains('$') {
                let (check_start, check_name) = if ident.to_ascii_lowercase().starts_with("_xlfn.")
                {
                    (start + 6, &ident[6..])
                } else {
                    (start, ident)
                };

                if !is_cell_reference_like(check_name) {
                    out.push(ScannedIdent {
                        check_start,
                        end,
                        check_name: check_name.to_string(),
                        has_bang: prev_non_ws_is_bang,
                        bang_sheet: prev_bang_sheet.clone(),
                        qualifier_start: prev_qualifier_start,
                    });
                }
            }

            prev_non_ws_is_bang = false;
            prev_bang_sheet = None;
            prev_qualifier_start = None;
            prev_token_was_bracket = false;
            continue;
        }

        prev_non_ws_is_bang = false;
        prev_bang_sheet = None;
        prev_qualifier_start = None;
        prev_token_was_bracket = false;
        i += 1;
    }

    out
}

/// Find all defined-name usages inside an Excel formula (without leading '='),
/// respecting string literals, quoted sheet names, external brackets, 3D ranges,
/// structured table refs, and scope shadowing.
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

    let mut hits = Vec::new();
    for tok in scan_formula_identifiers(formula) {
        let Some(group) = by_short.get(&tok.check_name.to_lowercase()) else {
            continue;
        };

        let matched: Option<&&LiveNameItem> = if tok.has_bang {
            match &tok.bang_sheet {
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
            let js_start = formula[..tok.check_start].encode_utf16().count();
            let js_end = formula[..tok.end].encode_utf16().count();
            hits.push(FormulaIdentifierHit {
                target_full_name: target.full_name.clone(),
                start: js_start,
                end: js_end,
            });
        }
    }

    hits
}

/// Scan `INDIRECT(...)` calls for string-literal exact matches or dynamic prefix-concat matches
/// against defined names (mirrors TypeScript `findIndirectNameRefsInFormula`).
pub fn find_indirect_refs_in_formula(
    formula: &str,
    candidates: &[LiveNameItem],
    current_sheet: Option<&str>,
) -> Vec<FormulaIdentifierHit> {
    if formula.is_empty() || candidates.is_empty() {
        return Vec::new();
    }
    if !formula.to_ascii_lowercase().contains("indirect") {
        return Vec::new();
    }

    let mut by_short: HashMap<String, Vec<&LiveNameItem>> = HashMap::new();
    for item in candidates {
        by_short
            .entry(item.short_name.to_lowercase())
            .or_default()
            .push(item);
    }

    let parse_sheet_and_name = |raw: &str| -> (Option<String>, String, bool) {
        let trimmed = raw.trim();
        if let Some(rest) = trimmed.strip_prefix('\'') {
            // Find closing quote before '!'
            let bytes = rest.as_bytes();
            let mut idx = 0usize;
            let mut sheet = String::new();
            while idx < bytes.len() {
                if bytes[idx] == b'\'' {
                    if idx + 1 < bytes.len() && bytes[idx + 1] == b'\'' {
                        sheet.push('\'');
                        idx += 2;
                        continue;
                    }
                    if idx + 1 < bytes.len() && bytes[idx + 1] == b'!' {
                        if sheet.contains('[') {
                            return (None, String::new(), true);
                        }
                        let name_part = rest[idx + 2..].trim().to_string();
                        return (Some(sheet), name_part, false);
                    }
                    break;
                }
                let ch = rest[idx..].chars().next().unwrap();
                sheet.push(ch);
                idx += ch.len_utf8();
            }
        }
        if let Some(bang_idx) = trimmed.find('!') {
            let sheet_raw = trimmed[..bang_idx].trim();
            if sheet_raw.contains('[') {
                return (None, String::new(), true);
            }
            if !sheet_raw.is_empty() {
                return (
                    Some(sheet_raw.to_string()),
                    trimmed[bang_idx + 1..].trim().to_string(),
                    false,
                );
            }
        }
        (None, trimmed.to_string(), false)
    };

    let tokens = tokenize_light(formula);
    let mut hits = Vec::new();
    let mut seen_targets: HashSet<String> = HashSet::new();

    for i in 0..tokens.len() {
        if !matches!(tokens[i].kind, LightTokKind::Ident) {
            continue;
        }
        let lower = strip_xlfn_lower(&formula[tokens[i].start..tokens[i].end]);
        if lower != "indirect" {
            continue;
        }
        if i + 1 >= tokens.len() || !matches!(tokens[i + 1].kind, LightTokKind::Op('(')) {
            continue;
        }

        let mut depth = 0i32;
        let mut first_arg_end: Option<usize> = None;
        for (j, tok) in tokens.iter().enumerate().skip(i + 2) {
            match tok.kind {
                LightTokKind::Op('(') => depth += 1,
                LightTokKind::Op(')') => {
                    if depth == 0 {
                        first_arg_end = Some(j);
                        break;
                    }
                    depth -= 1;
                }
                LightTokKind::Op(',') if depth == 0 => {
                    first_arg_end = Some(j);
                    break;
                }
                _ => {}
            }
        }
        let Some(arg_end) = first_arg_end else {
            continue;
        };

        let mut is_dynamic_concat = false;
        let mut str_tokens: Vec<&LightTok> = Vec::new();
        for tok in tokens.iter().take(arg_end).skip(i + 2) {
            match tok.kind {
                LightTokKind::Str => str_tokens.push(tok),
                LightTokKind::Op('&') => is_dynamic_concat = true,
                LightTokKind::Ident => {
                    let s = strip_xlfn_lower(&formula[tok.start..tok.end]);
                    if s == "concat" || s == "concatenate" || s == "textjoin" {
                        is_dynamic_concat = true;
                    }
                }
                _ => {}
            }
        }

        for str_tok in str_tokens {
            let raw_str = &formula[str_tok.start..str_tok.end];
            if raw_str.len() < 2 {
                continue;
            }
            let unescaped = raw_str[1..raw_str.len() - 1].replace("\"\"", "\"");
            let (q_sheet, name_part, is_external) = parse_sheet_and_name(&unescaped);
            if is_external || name_part.is_empty() || is_cell_reference_like(&name_part) {
                continue;
            }
            let lower_part = name_part.to_lowercase();
            let js_start = formula[..str_tok.start].encode_utf16().count();
            let js_end = formula[..str_tok.end].encode_utf16().count();

            // 1. Exact match
            if let Some(group) = by_short.get(&lower_part) {
                let resolved = if let Some(ref qs) = q_sheet {
                    group
                        .iter()
                        .find(|item| {
                            item.scope_sheet
                                .as_deref()
                                .map(|s| s.eq_ignore_ascii_case(qs))
                                .unwrap_or(false)
                        })
                        .or_else(|| group.iter().find(|item| item.scope_sheet.is_none()))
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
                if let Some(target) = resolved {
                    if seen_targets.insert(target.full_name.to_lowercase()) {
                        hits.push(FormulaIdentifierHit {
                            target_full_name: target.full_name.clone(),
                            start: js_start,
                            end: js_end,
                        });
                    }
                }
            }

            // 2. Prefix concat match (e.g. INDIRECT("Rev_" & $B$1))
            if is_dynamic_concat
                && name_part.chars().count() >= 2
                && !name_part
                    .chars()
                    .any(|c| matches!(c, '!' | ':' | '[' | ']') || c.is_whitespace())
            {
                for item in candidates {
                    if !item.short_name.to_lowercase().starts_with(&lower_part) {
                        continue;
                    }
                    let scope_matches = if let Some(ref qs) = q_sheet {
                        item.scope_sheet.is_none()
                            || item
                                .scope_sheet
                                .as_deref()
                                .map(|s| s.eq_ignore_ascii_case(qs))
                                .unwrap_or(false)
                    } else {
                        item.scope_sheet.is_none()
                            || current_sheet
                                .and_then(|cs| {
                                    item.scope_sheet
                                        .as_deref()
                                        .map(|s| s.eq_ignore_ascii_case(cs))
                                })
                                .unwrap_or(false)
                    };
                    if scope_matches && seen_targets.insert(item.full_name.to_lowercase()) {
                        hits.push(FormulaIdentifierHit {
                            target_full_name: item.full_name.clone(),
                            start: js_start,
                            end: js_end,
                        });
                    }
                }
            }
        }
    }

    hits
}

/// Format a RefersTo body for safe inline substitution into another formula.
/// Wraps compound expressions (top-level +, -, *, /, ^, &, =, <, >, ,, or range intersection space)
/// in parentheses while keeping atomic cell ranges, constants, and single function calls clean.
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
    let mut prev_ends_expr = false;

    while i < len {
        let ch = chars[i];
        if ch.is_whitespace() {
            let mut j = i + 1;
            while j < len && chars[j].is_whitespace() {
                j += 1;
            }
            if paren_depth == 0 && prev_ends_expr && j < len {
                let next_ch = chars[j];
                let next_starts_expr = next_ch.is_alphabetic()
                    || matches!(next_ch, '_' | '\\' | '$' | '\'' | '[' | '(');
                if next_starts_expr {
                    has_top_level_op = true;
                    break;
                }
            }
            i = j;
            continue;
        }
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
            prev_ends_expr = false;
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
            prev_ends_expr = false;
            continue;
        }
        if ch == '[' {
            let mut depth = 0i32;
            while i < len {
                if chars[i] == '\'' && i + 1 < len {
                    i += 2;
                    continue;
                }
                if chars[i] == '[' {
                    depth += 1;
                } else if chars[i] == ']' {
                    depth -= 1;
                    if depth == 0 {
                        i += 1;
                        break;
                    }
                }
                i += 1;
            }
            prev_ends_expr = true;
            continue;
        }
        if ch == '(' {
            paren_depth += 1;
            prev_ends_expr = false;
        } else if ch == ')' {
            paren_depth = (paren_depth - 1).max(0);
            prev_ends_expr = true;
        } else if paren_depth == 0
            && matches!(
                ch,
                '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ','
            )
            && !(i == 0 && (ch == '+' || ch == '-'))
        {
            has_top_level_op = true;
            break;
        } else {
            prev_ends_expr = ch.is_alphanumeric() || matches!(ch, '_' | '$' | '%' | '.' | '?');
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
#[cfg(test)]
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
        &[],
    )
}

pub fn rewrite_formula_identifier_inline_with_shadows(
    formula: &str,
    old_short_name: &str,
    old_scope_sheet: Option<&str>,
    inlined_expr: &str,
    current_sheet: &str,
    shadowing_sheets: &[String],
) -> (String, usize) {
    rewrite_formula_identifier_core(
        formula,
        old_short_name,
        inlined_expr,
        old_scope_sheet,
        None,
        current_sheet,
        true,
        shadowing_sheets,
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
#[cfg(test)]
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
        &[],
    )
}

#[allow(clippy::too_many_arguments)]
pub fn rewrite_formula_identifier_with_shadows(
    formula: &str,
    old_short_name: &str,
    new_short_name: &str,
    old_scope_sheet: Option<&str>,
    new_scope_sheet: Option<&str>,
    current_sheet: &str,
    shadowing_sheets: &[String],
) -> (String, usize) {
    rewrite_formula_identifier_core(
        formula,
        old_short_name,
        new_short_name,
        old_scope_sheet,
        new_scope_sheet,
        current_sheet,
        false,
        shadowing_sheets,
    )
}

#[allow(clippy::too_many_arguments)]
fn rewrite_formula_identifier_core(
    formula: &str,
    old_short_name: &str,
    new_short_name: &str,
    old_scope_sheet: Option<&str>,
    new_scope_sheet: Option<&str>,
    current_sheet: &str,
    inline_mode: bool,
    shadowing_sheets: &[String],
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
    if !formula
        .to_lowercase()
        .contains(&old_short_name.to_lowercase())
    {
        return (formula.to_string(), 0);
    }

    let is_shadowed = |sheet: &str| {
        !sheet.is_empty()
            && shadowing_sheets
                .iter()
                .any(|s| s.eq_ignore_ascii_case(sheet))
    };

    let mut replacements: Vec<(usize, usize, String)> = Vec::new();
    for tok in scan_formula_identifiers(formula) {
        if !tok.check_name.eq_ignore_ascii_case(old_short_name) {
            continue;
        }
        let scope_matches = match (tok.has_bang, &tok.bang_sheet, old_scope_sheet) {
            (true, None, _) => false, // External workbook qualifier
            (true, Some(q_sheet), Some(target_sheet)) => q_sheet.eq_ignore_ascii_case(target_sheet),
            (true, Some(q_sheet), None) => !is_shadowed(q_sheet),
            (false, _, Some(target_sheet)) => current_sheet.eq_ignore_ascii_case(target_sheet),
            (false, _, None) => !is_shadowed(current_sheet),
        };
        if !scope_matches {
            continue;
        }

        let (rep_start, replacement) = if inline_mode {
            let rep_start = if tok.has_bang {
                tok.qualifier_start.unwrap_or(tok.check_start)
            } else {
                tok.check_start
            };
            (rep_start, new_short_name.to_string())
        } else if scope_changed {
            let rep_start = if tok.has_bang {
                tok.qualifier_start.unwrap_or(tok.check_start)
            } else {
                tok.check_start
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
            (tok.check_start, new_short_name.to_string())
        };

        if replacement != formula[rep_start..tok.end] {
            replacements.push((rep_start, tok.end, replacement));
        }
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

/// Canonical normalized key `(scope_sheet_lower, short_name_lower)` for comparing COM defined names
/// regardless of whether Excel/WPS quotes non-ASCII sheet prefixes (e.g. `'利润表'!Rate` vs `利润表!Rate`).
pub fn normalize_com_name_key(
    full_name: &str,
    known_sheets: &[String],
) -> (Option<String>, String) {
    let (scope, short) = split_com_name(full_name, known_sheets);
    (scope.map(|s| s.to_lowercase()), short.to_lowercase())
}

/// Prevent Excel/WPS `Names.Add` from silently overwriting an existing defined name in the target scope.
pub fn check_name_collision(
    existing: &[LiveNameItem],
    target_scope: Option<&str>,
    target_short: &str,
    ignore_full_name: Option<&str>,
    known_sheets: &[String],
) -> Result<(), String> {
    let target_key = (
        target_scope.map(|s| s.to_lowercase()),
        target_short.to_lowercase(),
    );
    let ignore_key = ignore_full_name.map(|f| normalize_com_name_key(f, known_sheets));

    for item in existing {
        let item_key = (
            item.scope_sheet.as_deref().map(|s| s.to_lowercase()),
            item.short_name.to_lowercase(),
        );
        if ignore_key.as_ref() == Some(&item_key) {
            continue;
        }
        if item_key == target_key {
            let scope_desc = target_scope.unwrap_or("Workbook");
            return Err(format!(
                "目标作用域「{scope_desc}」已存在同名定义名称「{}」，已阻止静默覆盖。",
                item.short_name
            ));
        }
    }
    Ok(())
}

/// Validate that an Excel COM Range represents strictly 1 contiguous cell (preventing `CountLarge`
/// i32 overflow or disjoint multi-area ranges like `A1,C1` from bypassing single-cell safety).
pub fn classify_range_cell_count(
    count_large: Option<f64>,
    areas_count: Option<i32>,
) -> Result<(), String> {
    if areas_count.unwrap_or(1) > 1 {
        return Err(format!(
            "Points to {} disjoint areas rather than a single cell",
            areas_count.unwrap_or(2)
        ));
    }
    match count_large {
        Some(c) if c.is_finite() && (c - 1.0).abs() < f64::EPSILON => Ok(()),
        Some(c) if c.is_finite() && c > 1.0 => Err(format!(
            "Points to {:.0} cells rather than a single cell",
            c
        )),
        _ => Err("Range size could not be verified as a single cell".to_string()),
    }
}

/// Fail-fast preflight before mutating a defined name when formula synchronization is requested.
pub fn validate_edit_preflight(
    protected_hit_sheets: &[String],
    protect_structure: bool,
    scope_changed: bool,
) -> Result<(), String> {
    if scope_changed && protect_structure {
        return Err(
            "工作簿结构受保护（ProtectStructure），无法跨作用域迁移定义名称。请先取消工作簿保护后重试。"
                .to_string(),
        );
    }
    if !protected_hit_sheets.is_empty() {
        return Err(format!(
            "以下受保护工作表包含引用该名称的公式，为防止修改后产生 #NAME? 已中止操作：{}。请先取消工作表保护后重试。",
            protected_hit_sheets.join("、")
        ));
    }
    Ok(())
}

/// Per-name safety tracker for `inline_delete_names`: if any consumer formula could not be safely
/// rewritten (CSE/spilled array, protected worksheet, write failure, or dynamic `INDIRECT` ref),
/// the name MUST be retained instead of deleted to prevent `#NAME?` / `#REF!` corruption.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub struct InlineRetentionTracker {
    pub skipped_array_or_spill: usize,
    pub skipped_protected: usize,
    pub failed_writes: usize,
    pub indirect_refs: usize,
}

impl InlineRetentionTracker {
    pub fn must_retain(&self) -> bool {
        self.skipped_array_or_spill > 0
            || self.skipped_protected > 0
            || self.failed_writes > 0
            || self.indirect_refs > 0
    }
}

/// Partition inline-delete candidates into `(safe_to_delete, must_retain)` based on rewrite outcomes.
pub fn partition_inline_delete_targets(
    target_keys_and_names: &[((Option<String>, String), String)],
    trackers: &HashMap<(Option<String>, String), InlineRetentionTracker>,
) -> (Vec<String>, Vec<String>) {
    let mut deletable = Vec::new();
    let mut retained = Vec::new();
    for (key, full_name) in target_keys_and_names {
        let should_keep = trackers
            .get(key)
            .map(InlineRetentionTracker::must_retain)
            .unwrap_or(false);
        if should_keep {
            retained.push(full_name.clone());
        } else {
            deletable.push(full_name.clone());
        }
    }
    (deletable, retained)
}

#[cfg(windows)]
mod win_com {
    use super::*;
    use crate::com_util::{
        attach_active_app, call_method, enumerate_rot_dispatches, get_indexed, get_prop, put_prop,
        put_prop_restore, ComGuard, DispCache, SafeVariant,
    };
    use windows::Win32::System::Com::IDispatch;

    const XL_CALCULATION_MANUAL: i32 = -4135;
    const XL_CELL_TYPE_FORMULAS: i32 = -4123;
    const XL_CELL_TYPE_ALL_VALIDATION: i32 = -4174;

    const CANDIDATE_PROG_IDS: &[(&str, &str)] = &[
        ("Excel.Application", "Excel / WPS"),
        ("KET.Application", "WPS Spreadsheets"),
        ("ET.Application", "WPS Spreadsheets"),
    ];

    /// RAII guard that suspends ScreenUpdating, EnableEvents, and auto-calculation during batch
    /// formula rewrites, guaranteeing restoration even on early return or COM error.
    struct AppPerfGuard {
        app: IDispatch,
        prev_screen_updating: Option<bool>,
        prev_calculation: Option<i32>,
        prev_enable_events: Option<bool>,
    }

    impl AppPerfGuard {
        fn enter(app: &IDispatch) -> Self {
            let prev_screen_updating = get_prop(app, "ScreenUpdating")
                .ok()
                .and_then(|v| v.as_bool());
            let prev_calculation = get_prop(app, "Calculation").ok().and_then(|v| v.as_i32());
            let prev_enable_events = get_prop(app, "EnableEvents").ok().and_then(|v| v.as_bool());
            let _ = put_prop(app, "ScreenUpdating", SafeVariant::from_bool(false));
            let _ = put_prop(app, "EnableEvents", SafeVariant::from_bool(false));
            let _ = put_prop(
                app,
                "Calculation",
                SafeVariant::from_i32(XL_CALCULATION_MANUAL),
            );
            Self {
                app: app.clone(),
                prev_screen_updating,
                prev_calculation,
                prev_enable_events,
            }
        }
    }

    impl Drop for AppPerfGuard {
        fn drop(&mut self) {
            if let Some(calc) = self.prev_calculation {
                let _ = put_prop_restore(&self.app, "Calculation", SafeVariant::from_i32(calc));
            }
            if let Some(ee) = self.prev_enable_events {
                let _ = put_prop_restore(&self.app, "EnableEvents", SafeVariant::from_bool(ee));
            } else {
                let _ = put_prop_restore(&self.app, "EnableEvents", SafeVariant::from_bool(true));
            }
            if let Some(su) = self.prev_screen_updating {
                let _ = put_prop_restore(&self.app, "ScreenUpdating", SafeVariant::from_bool(su));
            } else {
                let _ = put_prop_restore(&self.app, "ScreenUpdating", SafeVariant::from_bool(true));
            }
        }
    }

    /// Preflight guard: reject write operations when Excel/WPS is busy in cell edit mode or
    /// blocked by a modal dialog (`Application.Ready == false`).
    fn ensure_excel_ready(app: &IDispatch) -> Result<(), String> {
        if let Ok(ready_var) = get_prop(app, "Ready") {
            if ready_var.as_bool() == Some(false) {
                return Err(
                    "Excel/WPS 正处于单元格编辑状态或存在弹窗，请先在表格中按 Esc 或 Enter 退出编辑后重试。"
                        .to_string(),
                );
            }
        }
        Ok(())
    }

    fn is_sheet_protected(ws: &IDispatch) -> bool {
        get_prop(ws, "ProtectContents")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(false)
    }

    fn is_workbook_structure_protected(wb: &IDispatch) -> bool {
        get_prop(wb, "ProtectStructure")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(false)
    }

    fn cell_array_spill_flags(cell: &IDispatch) -> (bool, bool) {
        let has_array = get_prop(cell, "HasArray")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(false);
        let has_spill = get_prop(cell, "HasSpill")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(false);
        (has_array, has_spill)
    }

    /// Prefer Excel 365's `Formula2` (preserves dynamic array semantics without injecting `@`),
    /// falling back gracefully to `Formula` ONLY for non-spilling formulas.
    fn get_area_formula_grid(area: &IDispatch) -> Option<Vec<(i32, i32, String)>> {
        get_prop(area, "Formula2")
            .ok()
            .and_then(|v| v.extract_formula_grid())
            .or_else(|| {
                get_prop(area, "Formula")
                    .ok()
                    .and_then(|v| v.extract_formula_grid())
            })
    }

    fn put_cell_formula_safe(
        cell: &IDispatch,
        formula_with_eq: &str,
        has_spill: bool,
    ) -> Result<(), String> {
        match put_prop(cell, "Formula2", SafeVariant::from_str(formula_with_eq)) {
            Ok(()) => Ok(()),
            Err(err) => {
                if has_spill {
                    // Never fall back to legacy `Formula` on a spilling dynamic array cell,
                    // as Excel would silently inject `@` implicit intersection and truncate results.
                    Err(format!(
                        "Dynamic array spill formula requires Formula2: {err}"
                    ))
                } else {
                    put_prop(cell, "Formula", SafeVariant::from_str(formula_with_eq))
                }
            }
        }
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
            let count = get_prop(&wbs, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
            let mut wbs_cache = DispCache::new(&wbs);
            for i in 1..=count {
                let Ok(wb_var) = wbs_cache.get_indexed("Item", vec![SafeVariant::from_i32(i)])
                else {
                    continue;
                };
                let Some(wb) = wb_var.as_dispatch() else {
                    continue;
                };
                let name = get_prop(&wb, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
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

        // 2. Enumerate Windows Running Object Table (ROT) with CoTaskMemFree cleanup
        for (display_name, wb) in enumerate_rot_dispatches(|lower| {
            lower.ends_with(".xlsx")
                || lower.ends_with(".xlsm")
                || lower.ends_with(".xls")
                || lower.ends_with(".xlsb")
                || lower.ends_with(".xltx")
                || lower.ends_with(".xltm")
        }) {
            if let Some(app) = get_prop(&wb, "Application")
                .ok()
                .and_then(|v| v.as_dispatch())
            {
                let name = get_prop(&wb, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                let full = get_prop(&wb, "FullName")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_else(|| display_name.clone());
                let dedup = format!("{}|{}", full.to_lowercase(), name.to_lowercase());
                if !name.is_empty() && seen.insert(dedup) {
                    out.push((format!("ROT:{full}"), app, wb));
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
            let name = get_prop(&wb, "Name")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            let full = get_prop(&wb, "FullName")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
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
        let saved = get_prop(wb, "Saved")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(true);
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
                    let name = get_prop(&wb, "Name")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    let full = get_prop(&wb, "FullName")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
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

    fn find_name_object(
        wb: &IDispatch,
        full_name: &str,
        known_sheets: &[String],
    ) -> Result<IDispatch, String> {
        let target_key = normalize_com_name_key(full_name, known_sheets);
        let names = get_prop(wb, "Names")?
            .as_dispatch()
            .ok_or("Workbook.Names unavailable")?;
        // Fast direct lookup by COM name first
        if let Ok(n_var) = get_indexed(&names, "Item", vec![SafeVariant::from_str(full_name)]) {
            if let Some(n_disp) = n_var.as_dispatch() {
                let actual = get_prop(&n_disp, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                if normalize_com_name_key(&actual, known_sheets) == target_key {
                    return Ok(n_disp);
                }
            }
        }
        // Fallback linear scan (handles quoted/sheet-qualified quirks on WPS)
        let count = get_prop(&names, "Count")?.as_i32().unwrap_or(0);
        let mut cache = DispCache::new(&names);
        for i in 1..=count {
            if let Ok(n_var) = cache.get_indexed("Item", vec![SafeVariant::from_i32(i)]) {
                if let Some(n_disp) = n_var.as_dispatch() {
                    let n = get_prop(&n_disp, "Name")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    if normalize_com_name_key(&n, known_sheets) == target_key {
                        return Ok(n_disp);
                    }
                }
            }
        }
        Err(format!("Defined name not found: {full_name}"))
    }

    /// Build a one-pass O(N) lookup map of normalized `(scope_lower, short_lower)` -> IDispatch for batch operations.
    fn collect_name_dispatch_map(
        wb: &IDispatch,
        known_sheets: &[String],
    ) -> Result<HashMap<(Option<String>, String), IDispatch>, String> {
        let names = get_prop(wb, "Names")?
            .as_dispatch()
            .ok_or("Workbook.Names unavailable")?;
        let count = get_prop(&names, "Count")?.as_i32().unwrap_or(0);
        let mut map = HashMap::with_capacity(count.max(0) as usize);
        let mut cache = DispCache::new(&names);
        for i in 1..=count {
            if let Ok(n_var) = cache.get_indexed("Item", vec![SafeVariant::from_i32(i)]) {
                if let Some(n_disp) = n_var.as_dispatch() {
                    let n = get_prop(&n_disp, "Name")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    if !n.is_empty() {
                        map.insert(normalize_com_name_key(&n, known_sheets), n_disp);
                    }
                }
            }
        }
        Ok(map)
    }

    fn collect_sheets_and_names(wb: &IDispatch) -> (Vec<String>, Vec<LiveNameItem>) {
        let mut sheets = Vec::new();
        if let Some(ws_col) = get_prop(wb, "Worksheets")
            .ok()
            .and_then(|v| v.as_dispatch())
        {
            let ws_count = get_prop(&ws_col, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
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
            let n_count = get_prop(&names_col, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
            for i in 1..=n_count {
                let Some(n_disp) = get_indexed(&names_col, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let full_name = get_prop(&n_disp, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                if full_name.is_empty() {
                    continue;
                }
                let raw_refers_to = get_prop(&n_disp, "RefersTo")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                let refers_to = raw_refers_to
                    .strip_prefix('=')
                    .unwrap_or(&raw_refers_to)
                    .to_string();
                let visible = get_prop(&n_disp, "Visible")
                    .ok()
                    .and_then(|v| v.as_bool())
                    .unwrap_or(true);
                let comment = get_prop(&n_disp, "Comment")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();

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

        // 1. Other defined names referencing defined names (direct + INDIRECT dynamic refs)
        for dn in &names {
            let hits =
                find_identifiers_in_formula(&dn.refers_to, &names, dn.scope_sheet.as_deref());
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
            for hit in
                find_indirect_refs_in_formula(&dn.refers_to, &names, dn.scope_sheet.as_deref())
            {
                if hit.target_full_name.eq_ignore_ascii_case(&dn.full_name) {
                    continue;
                }
                if let Some(list) = references_by_name.get_mut(&hit.target_full_name) {
                    list.push(LiveReferenceItem {
                        source_type: "indirect".to_string(),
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
        if let Some(ws_col) = get_prop(&wb, "Worksheets")
            .ok()
            .and_then(|v| v.as_dispatch())
        {
            let ws_count = get_prop(&ws_col, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
            for i in 1..=ws_count {
                let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let ws_name = get_prop(&ws, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                let Some(used) = get_prop(&ws, "UsedRange")
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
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
                    if let Some(areas) = get_prop(&formula_cells, "Areas")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    {
                        let area_count = get_prop(&areas, "Count")
                            .ok()
                            .and_then(|v| v.as_i32())
                            .unwrap_or(0);
                        for a in 1..=area_count {
                            let Some(area) =
                                get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                                    .ok()
                                    .and_then(|v| v.as_dispatch())
                            else {
                                continue;
                            };
                            let base_row = get_prop(&area, "Row")
                                .ok()
                                .and_then(|v| v.as_i32())
                                .unwrap_or(1);
                            let base_col = get_prop(&area, "Column")
                                .ok()
                                .and_then(|v| v.as_i32())
                                .unwrap_or(1);

                            if let Some(grid) = get_area_formula_grid(&area) {
                                for (rel_r, rel_c, raw_f) in grid {
                                    if !raw_f.starts_with('=') {
                                        continue;
                                    }
                                    scanned_formula_cells += 1;
                                    let body = &raw_f[1..];
                                    let hits =
                                        find_identifiers_in_formula(body, &names, Some(&ws_name));
                                    let indirect_hits =
                                        find_indirect_refs_in_formula(body, &names, Some(&ws_name));
                                    if hits.is_empty() && indirect_hits.is_empty() {
                                        continue;
                                    }
                                    let addr = format!(
                                        "{}{}",
                                        col_to_letters(base_col + rel_c - 1),
                                        base_row + rel_r - 1
                                    );
                                    for hit in hits {
                                        if let Some(list) =
                                            references_by_name.get_mut(&hit.target_full_name)
                                        {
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
                                    for hit in indirect_hits {
                                        if let Some(list) =
                                            references_by_name.get_mut(&hit.target_full_name)
                                        {
                                            list.push(LiveReferenceItem {
                                                source_type: "indirect".to_string(),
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
                    if let Some(areas) = get_prop(&dv_cells, "Areas")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    {
                        let area_count = get_prop(&areas, "Count")
                            .ok()
                            .and_then(|v| v.as_i32())
                            .unwrap_or(0);
                        for a in 1..=area_count {
                            let Some(area) =
                                get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                                    .ok()
                                    .and_then(|v| v.as_dispatch())
                            else {
                                continue;
                            };
                            // Inspect the first cell of each contiguous validation area to avoid scanning 10,000 identical rows
                            let Some(first_cell) =
                                get_indexed(&area, "Item", vec![SafeVariant::from_i32(1)])
                                    .ok()
                                    .and_then(|v| v.as_dispatch())
                            else {
                                continue;
                            };
                            let Some(val_obj) = get_prop(&first_cell, "Validation")
                                .ok()
                                .and_then(|v| v.as_dispatch())
                            else {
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
                                let Some(raw_f) =
                                    get_prop(&val_obj, f_prop).ok().and_then(|v| v.as_string())
                                else {
                                    continue;
                                };
                                let body = raw_f.strip_prefix('=').unwrap_or(&raw_f);
                                if body.is_empty() {
                                    continue;
                                }
                                let hits =
                                    find_identifiers_in_formula(body, &names, Some(&ws_name));
                                for hit in hits {
                                    if let Some(list) =
                                        references_by_name.get_mut(&hit.target_full_name)
                                    {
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
                                for hit in
                                    find_indirect_refs_in_formula(body, &names, Some(&ws_name))
                                {
                                    if let Some(list) =
                                        references_by_name.get_mut(&hit.target_full_name)
                                    {
                                        list.push(LiveReferenceItem {
                                            source_type: "indirect".to_string(),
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

    pub fn goto_name(
        host_prog_id: &str,
        workbook_name: &str,
        full_name: &str,
    ) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let (sheets, _) = collect_sheets_and_names(&wb);
        let name_obj = find_name_object(&wb, full_name, &sheets)?;

        let range = get_prop(&name_obj, "RefersToRange")
            .map_err(|_| "This defined name does not point to a valid cell range (it may be a constant, formula, external link, or #REF! error).".to_string())?
            .as_dispatch()
            .ok_or("Target range is empty")?;

        let _ = call_method(&wb, "Activate", vec![]);
        if let Some(ws) = get_prop(&range, "Worksheet")
            .ok()
            .and_then(|v| v.as_dispatch())
        {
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
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        ensure_excel_ready(&app)?;
        let (sheets, _) = collect_sheets_and_names(&wb);
        let by_key = collect_name_dispatch_map(&wb, &sheets)?;
        let mut updated = 0usize;
        for full in full_names {
            let key = normalize_com_name_key(full, &sheets);
            if let Some(obj) = by_key.get(&key) {
                if put_prop(obj, "Visible", SafeVariant::from_bool(visible)).is_ok() {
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
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        ensure_excel_ready(&app)?;
        let (sheets, _) = collect_sheets_and_names(&wb);
        let by_key = collect_name_dispatch_map(&wb, &sheets)?;
        let mut deleted = 0usize;
        for full in full_names {
            let key = normalize_com_name_key(full, &sheets);
            if let Some(obj) = by_key.get(&key) {
                if call_method(obj, "Delete", vec![]).is_ok() {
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
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        ensure_excel_ready(&app)?;
        let (sheets, existing) = collect_sheets_and_names(&wb);
        check_name_collision(&existing, scope_sheet, name, None, &sheets)?;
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
            vec![
                SafeVariant::from_str(name),
                SafeVariant::from_str(&formula_val),
            ],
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
        ensure_excel_ready(&app)?;
        let (sheets, all_names) = collect_sheets_and_names(&wb);
        let obj = find_name_object(&wb, old_full_name, &sheets)?;
        let (old_scope_sheet, old_short_name) = split_com_name(old_full_name, &sheets);

        // Sheets that define a local name with the same short name shadow the workbook-scoped name.
        let shadowing_sheets: Vec<String> = if old_scope_sheet.is_none() {
            all_names
                .iter()
                .filter(|n| n.short_name.eq_ignore_ascii_case(&old_short_name))
                .filter_map(|n| n.scope_sheet.clone())
                .collect()
        } else {
            Vec::new()
        };

        let scope_changed = match (&old_scope_sheet, new_scope_sheet) {
            (None, None) => false,
            (Some(a), Some(b)) => !a.eq_ignore_ascii_case(b),
            _ => true,
        };
        let name_changed = old_short_name != new_short_name;

        // Guard 1: Prevent silent overwrite of an existing name in the target scope
        if name_changed || scope_changed {
            check_name_collision(
                &all_names,
                new_scope_sheet,
                new_short_name,
                Some(old_full_name),
                &sheets,
            )?;
        }

        // Guard 2: Fail-fast BEFORE mutating the defined name if workbook structure is protected
        // or if any protected worksheet holds formulas that need rewriting (prevents #NAME?).
        let protect_structure = is_workbook_structure_protected(&wb);
        let mut protected_hit_sheets: Vec<String> = Vec::new();
        if sync_formulas && (name_changed || scope_changed) {
            if let Some(ws_col) = get_prop(&wb, "Worksheets")
                .ok()
                .and_then(|v| v.as_dispatch())
            {
                let ws_count = get_prop(&ws_col, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0);
                for i in 1..=ws_count {
                    let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    if !is_sheet_protected(&ws) {
                        continue;
                    }
                    let ws_name = get_prop(&ws, "Name")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    let Some(used) = get_prop(&ws, "UsedRange")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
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
                    let Some(areas) = get_prop(&formula_cells, "Areas")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let area_count = get_prop(&areas, "Count")
                        .ok()
                        .and_then(|v| v.as_i32())
                        .unwrap_or(0);
                    let mut sheet_has_hit = false;
                    'area_scan: for a in 1..=area_count {
                        let Some(area) =
                            get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                                .ok()
                                .and_then(|v| v.as_dispatch())
                        else {
                            continue;
                        };
                        if let Some(grid) = get_area_formula_grid(&area) {
                            for (_, _, raw_f) in grid {
                                if !raw_f.starts_with('=') {
                                    continue;
                                }
                                let (_, count) = rewrite_formula_identifier_with_shadows(
                                    &raw_f[1..],
                                    &old_short_name,
                                    new_short_name,
                                    old_scope_sheet.as_deref(),
                                    new_scope_sheet,
                                    &ws_name,
                                    &shadowing_sheets,
                                );
                                if count > 0 {
                                    sheet_has_hit = true;
                                    break 'area_scan;
                                }
                            }
                        }
                    }
                    if sheet_has_hit {
                        protected_hit_sheets.push(ws_name);
                    }
                }
            }
        }
        validate_edit_preflight(&protected_hit_sheets, protect_structure, scope_changed)?;

        let target_com_name = match new_scope_sheet {
            Some(sh) => format!("{}!{}", format_sheet_prefix(sh), new_short_name),
            None => new_short_name.to_string(),
        };
        let target_key = (
            new_scope_sheet.map(|s| s.to_lowercase()),
            new_short_name.to_lowercase(),
        );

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
        let mut skipped_protected_cells = 0usize;
        let mut failed_formula_cells = 0usize;

        if sync_formulas && (name_changed || scope_changed) {
            let _perf = AppPerfGuard::enter(&app);

            // 1. Update other defined names' RefersTo formulas
            if let Some(names_col) = get_prop(&wb, "Names").ok().and_then(|v| v.as_dispatch()) {
                let n_count = get_prop(&names_col, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0);
                for i in 1..=n_count {
                    if let Some(other) =
                        get_indexed(&names_col, "Item", vec![SafeVariant::from_i32(i)])
                            .ok()
                            .and_then(|v| v.as_dispatch())
                    {
                        let other_name = get_prop(&other, "Name")
                            .ok()
                            .and_then(|v| v.as_string())
                            .unwrap_or_default();
                        if normalize_com_name_key(&other_name, &sheets) == target_key {
                            continue;
                        }
                        let (other_scope, _) = split_com_name(&other_name, &sheets);
                        if let Some(raw_f) = get_prop(&other, "RefersTo")
                            .ok()
                            .and_then(|v| v.as_string())
                        {
                            let body = raw_f.strip_prefix('=').unwrap_or(&raw_f);
                            let (rewritten, count) = rewrite_formula_identifier_with_shadows(
                                body,
                                &old_short_name,
                                new_short_name,
                                old_scope_sheet.as_deref(),
                                new_scope_sheet,
                                other_scope.as_deref().unwrap_or(""),
                                &shadowing_sheets,
                            );
                            if count > 0 {
                                if put_prop(
                                    &other,
                                    "RefersTo",
                                    SafeVariant::from_str(&format!("={rewritten}")),
                                )
                                .is_ok()
                                {
                                    updated_formulas += count;
                                } else {
                                    failed_formula_cells += 1;
                                }
                            }
                        }
                    }
                }
            }

            // 2. Update formula cells (protecting CSE array, spilled dynamic array, & protected sheets!)
            if let Some(ws_col) = get_prop(&wb, "Worksheets")
                .ok()
                .and_then(|v| v.as_dispatch())
            {
                let ws_count = get_prop(&ws_col, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0);
                for i in 1..=ws_count {
                    let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let ws_protected = is_sheet_protected(&ws);
                    let ws_name = get_prop(&ws, "Name")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    let Some(used) = get_prop(&ws, "UsedRange")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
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
                    let Some(areas) = get_prop(&formula_cells, "Areas")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let area_count = get_prop(&areas, "Count")
                        .ok()
                        .and_then(|v| v.as_i32())
                        .unwrap_or(0);
                    for a in 1..=area_count {
                        let Some(area) =
                            get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                                .ok()
                                .and_then(|v| v.as_dispatch())
                        else {
                            continue;
                        };
                        // Bulk-read entire area via SAFEARRAY, then only touch cells that actually matched!
                        if let Some(grid) = get_area_formula_grid(&area) {
                            for (rel_r, rel_c, raw_f) in grid {
                                if !raw_f.starts_with('=') {
                                    continue;
                                }
                                let (rewritten, count) = rewrite_formula_identifier_with_shadows(
                                    &raw_f[1..],
                                    &old_short_name,
                                    new_short_name,
                                    old_scope_sheet.as_deref(),
                                    new_scope_sheet,
                                    &ws_name,
                                    &shadowing_sheets,
                                );
                                if count == 0 {
                                    continue;
                                }
                                if ws_protected {
                                    skipped_protected_cells += 1;
                                    continue;
                                }
                                let Some(cell) = get_indexed(
                                    &area,
                                    "Cells",
                                    vec![
                                        SafeVariant::from_i32(rel_r),
                                        SafeVariant::from_i32(rel_c),
                                    ],
                                )
                                .ok()
                                .and_then(|v| v.as_dispatch()) else {
                                    failed_formula_cells += 1;
                                    continue;
                                };
                                let (has_array, has_spill) = cell_array_spill_flags(&cell);
                                if has_array {
                                    skipped_array_formulas += 1;
                                    continue;
                                }
                                match put_cell_formula_safe(
                                    &cell,
                                    &format!("={rewritten}"),
                                    has_spill,
                                ) {
                                    Ok(()) => updated_formulas += count,
                                    Err(_) if has_spill => skipped_array_formulas += 1,
                                    Err(_) => failed_formula_cells += 1,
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
            skipped_protected_cells,
            failed_formula_cells,
        })
    }

    pub fn get_selection(
        host_prog_id: &str,
        workbook_name: &str,
    ) -> Result<Option<LiveSelectionInfo>, String> {
        let _guard = ComGuard::init();
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let Some(sel) = get_prop(&app, "Selection")
            .ok()
            .and_then(|v| v.as_dispatch())
        else {
            return Ok(None);
        };
        let Some(ws) = get_prop(&sel, "Worksheet")
            .ok()
            .and_then(|v| v.as_dispatch())
        else {
            return Ok(None);
        };
        let Some(sheet_name) = get_prop(&ws, "Name").ok().and_then(|v| v.as_string()) else {
            return Ok(None);
        };
        // Verify selection belongs to the target workbook (fall back to ActiveSheet selection if same workbook)
        if let Some(parent_wb) = get_prop(&ws, "Parent").ok().and_then(|v| v.as_dispatch()) {
            let sel_wb_name = get_prop(&parent_wb, "Name")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            let target_wb_name = get_prop(&wb, "Name")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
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
        ensure_excel_ready(&app)?;
        let (sheets, all_names) = collect_sheets_and_names(&wb);
        let _perf = AppPerfGuard::enter(&app);

        // Resolve requested targets and topologically expand chained dependencies among them
        // so deleting [A, B] where A depends on B expands B inside A's inline expression too.
        struct InlineTargetPlan {
            norm_key: (Option<String>, String),
            full_name: String,
            short_name: String,
            scope_sheet: Option<String>,
            refers_to: String,
            shadowing_sheets: Vec<String>,
        }

        let mut plans: Vec<InlineTargetPlan> = full_names
            .iter()
            .filter_map(|full| {
                let req_key = normalize_com_name_key(full, &sheets);
                let target = all_names
                    .iter()
                    .find(|n| normalize_com_name_key(&n.full_name, &sheets) == req_key)?;
                let shadows: Vec<String> = if target.scope_sheet.is_none() {
                    all_names
                        .iter()
                        .filter(|n| n.short_name.eq_ignore_ascii_case(&target.short_name))
                        .filter_map(|n| n.scope_sheet.clone())
                        .collect()
                } else {
                    Vec::new()
                };
                Some(InlineTargetPlan {
                    norm_key: req_key,
                    full_name: target.full_name.clone(),
                    short_name: target.short_name.clone(),
                    scope_sheet: target.scope_sheet.clone(),
                    refers_to: target.refers_to.clone(),
                    shadowing_sheets: shadows,
                })
            })
            .collect();

        if plans.len() > 1 {
            struct InlineDepSnapshot {
                norm_key: (Option<String>, String),
                short_name: String,
                scope_sheet: Option<String>,
                expr: String,
                shadowing_sheets: Vec<String>,
            }
            let max_passes = plans.len().min(16);
            for _ in 0..max_passes {
                let mut any_changed = false;
                let snapshot: Vec<InlineDepSnapshot> = plans
                    .iter()
                    .map(|p| InlineDepSnapshot {
                        norm_key: p.norm_key.clone(),
                        short_name: p.short_name.clone(),
                        scope_sheet: p.scope_sheet.clone(),
                        expr: format_inline_expression(&p.refers_to),
                        shadowing_sheets: p.shadowing_sheets.clone(),
                    })
                    .collect();

                for plan in &mut plans {
                    let cur_sheet = plan.scope_sheet.as_deref().unwrap_or("");
                    for dep in &snapshot {
                        if dep.norm_key == plan.norm_key {
                            continue;
                        }
                        let (rewritten, count) = rewrite_formula_identifier_inline_with_shadows(
                            &plan.refers_to,
                            &dep.short_name,
                            dep.scope_sheet.as_deref(),
                            &dep.expr,
                            cur_sheet,
                            &dep.shadowing_sheets,
                        );
                        if count > 0 && rewritten != plan.refers_to {
                            plan.refers_to = rewritten;
                            any_changed = true;
                        }
                    }
                }
                if !any_changed {
                    break;
                }
            }
        }

        let mut deleted_count = 0usize;
        let mut updated_formulas = 0usize;
        let mut skipped_array_formulas = 0usize;
        let mut skipped_protected_cells = 0usize;
        let mut retained_names = Vec::new();

        let target_key_set: HashSet<(Option<String>, String)> =
            plans.iter().map(|p| p.norm_key.clone()).collect();
        let mut retention_trackers: HashMap<(Option<String>, String), InlineRetentionTracker> =
            HashMap::new();

        // 1. Inline all targets inside surviving defined names in a single pass + check INDIRECT refs
        if !plans.is_empty() {
            if let Some(names_col) = get_prop(&wb, "Names").ok().and_then(|v| v.as_dispatch()) {
                let n_count = get_prop(&names_col, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0);
                let mut cache = DispCache::new(&names_col);
                for i in 1..=n_count {
                    if let Some(other) = cache
                        .get_indexed("Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    {
                        let other_name = get_prop(&other, "Name")
                            .ok()
                            .and_then(|v| v.as_string())
                            .unwrap_or_default();
                        let other_key = normalize_com_name_key(&other_name, &sheets);
                        if target_key_set.contains(&other_key) {
                            continue;
                        }
                        let (other_scope, _) = split_com_name(&other_name, &sheets);
                        if let Some(raw_f) = get_prop(&other, "RefersTo")
                            .ok()
                            .and_then(|v| v.as_string())
                        {
                            let body = raw_f.strip_prefix('=').unwrap_or(&raw_f);
                            // Protect any target referenced dynamically via INDIRECT(...)
                            for ihit in find_indirect_refs_in_formula(
                                body,
                                &all_names,
                                other_scope.as_deref(),
                            ) {
                                let ikey = normalize_com_name_key(&ihit.target_full_name, &sheets);
                                if target_key_set.contains(&ikey) {
                                    retention_trackers.entry(ikey).or_default().indirect_refs += 1;
                                }
                            }

                            let mut current = body.to_string();
                            let mut total_hits = 0usize;
                            let mut matched_plan_keys = Vec::new();
                            for plan in &plans {
                                let expr = format_inline_expression(&plan.refers_to);
                                let (rewritten, count) =
                                    rewrite_formula_identifier_inline_with_shadows(
                                        &current,
                                        &plan.short_name,
                                        plan.scope_sheet.as_deref(),
                                        &expr,
                                        other_scope.as_deref().unwrap_or(""),
                                        &plan.shadowing_sheets,
                                    );
                                if count > 0 {
                                    current = rewritten;
                                    total_hits += count;
                                    matched_plan_keys.push(plan.norm_key.clone());
                                }
                            }
                            if total_hits > 0 {
                                if put_prop(
                                    &other,
                                    "RefersTo",
                                    SafeVariant::from_str(&format!("={current}")),
                                )
                                .is_ok()
                                {
                                    updated_formulas += total_hits;
                                } else {
                                    for k in matched_plan_keys {
                                        retention_trackers.entry(k).or_default().failed_writes += 1;
                                    }
                                }
                            }
                        }
                    }
                }
            }

            // 2. Inline all targets inside worksheet formula cells in ONE sheet pass via SAFEARRAY
            if let Some(ws_col) = get_prop(&wb, "Worksheets")
                .ok()
                .and_then(|v| v.as_dispatch())
            {
                let ws_count = get_prop(&ws_col, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0);
                for i in 1..=ws_count {
                    let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let ws_protected = is_sheet_protected(&ws);
                    let ws_name = get_prop(&ws, "Name")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    let Some(used) = get_prop(&ws, "UsedRange")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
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
                    let Some(areas) = get_prop(&formula_cells, "Areas")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let area_count = get_prop(&areas, "Count")
                        .ok()
                        .and_then(|v| v.as_i32())
                        .unwrap_or(0);
                    for a in 1..=area_count {
                        let Some(area) =
                            get_indexed(&areas, "Item", vec![SafeVariant::from_i32(a)])
                                .ok()
                                .and_then(|v| v.as_dispatch())
                        else {
                            continue;
                        };
                        if let Some(grid) = get_area_formula_grid(&area) {
                            for (rel_r, rel_c, raw_f) in grid {
                                if !raw_f.starts_with('=') {
                                    continue;
                                }
                                let body = &raw_f[1..];
                                // Guard against deleting names referenced via INDIRECT(...)
                                for ihit in
                                    find_indirect_refs_in_formula(body, &all_names, Some(&ws_name))
                                {
                                    let ikey =
                                        normalize_com_name_key(&ihit.target_full_name, &sheets);
                                    if target_key_set.contains(&ikey) {
                                        retention_trackers
                                            .entry(ikey)
                                            .or_default()
                                            .indirect_refs += 1;
                                    }
                                }

                                let mut current = body.to_string();
                                let mut total_hits = 0usize;
                                let mut matched_plan_keys = Vec::new();
                                for plan in &plans {
                                    let expr = format_inline_expression(&plan.refers_to);
                                    let (rewritten, count) =
                                        rewrite_formula_identifier_inline_with_shadows(
                                            &current,
                                            &plan.short_name,
                                            plan.scope_sheet.as_deref(),
                                            &expr,
                                            &ws_name,
                                            &plan.shadowing_sheets,
                                        );
                                    if count > 0 {
                                        current = rewritten;
                                        total_hits += count;
                                        matched_plan_keys.push(plan.norm_key.clone());
                                    }
                                }
                                if total_hits == 0 {
                                    continue;
                                }
                                if ws_protected {
                                    skipped_protected_cells += 1;
                                    for k in matched_plan_keys {
                                        retention_trackers
                                            .entry(k)
                                            .or_default()
                                            .skipped_protected += 1;
                                    }
                                    continue;
                                }
                                let Some(cell) = get_indexed(
                                    &area,
                                    "Cells",
                                    vec![
                                        SafeVariant::from_i32(rel_r),
                                        SafeVariant::from_i32(rel_c),
                                    ],
                                )
                                .ok()
                                .and_then(|v| v.as_dispatch()) else {
                                    for k in matched_plan_keys {
                                        retention_trackers.entry(k).or_default().failed_writes += 1;
                                    }
                                    continue;
                                };
                                let (has_array, has_spill) = cell_array_spill_flags(&cell);
                                if has_array {
                                    skipped_array_formulas += 1;
                                    for k in matched_plan_keys {
                                        retention_trackers
                                            .entry(k)
                                            .or_default()
                                            .skipped_array_or_spill += 1;
                                    }
                                    continue;
                                }
                                match put_cell_formula_safe(
                                    &cell,
                                    &format!("={current}"),
                                    has_spill,
                                ) {
                                    Ok(()) => updated_formulas += total_hits,
                                    Err(_) if has_spill => {
                                        skipped_array_formulas += 1;
                                        for k in matched_plan_keys {
                                            retention_trackers
                                                .entry(k)
                                                .or_default()
                                                .skipped_array_or_spill += 1;
                                        }
                                    }
                                    Err(_) => {
                                        for k in matched_plan_keys {
                                            retention_trackers
                                                .entry(k)
                                                .or_default()
                                                .failed_writes += 1;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }

            // 3. Strictly partition: ONLY delete names whose consumers were 100% safely inlined
            let plan_pairs: Vec<((Option<String>, String), String)> = plans
                .iter()
                .map(|p| (p.norm_key.clone(), p.full_name.clone()))
                .collect();
            let (deletable, retained) =
                partition_inline_delete_targets(&plan_pairs, &retention_trackers);
            retained_names = retained;

            if !deletable.is_empty() {
                if let Ok(by_key) = collect_name_dispatch_map(&wb, &sheets) {
                    for full_name in &deletable {
                        let key = normalize_com_name_key(full_name, &sheets);
                        if let Some(obj) = by_key.get(&key) {
                            if call_method(obj, "Delete", vec![]).is_ok() {
                                deleted_count += 1;
                            }
                        }
                    }
                }
            }
        }

        Ok(LiveInlineDeleteResult {
            deleted_count,
            updated_formulas,
            skipped_array_formulas,
            skipped_protected_cells,
            retained_names,
        })
    }

    pub fn save_workbook(host_prog_id: &str, workbook_name: &str) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (_app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;
        let _ = call_method(&wb, "Save", vec![])?;
        Ok(())
    }

    fn read_single_cell_range(
        rng: &IDispatch,
    ) -> (&'static str, Option<f64>, String, String, Option<String>) {
        let count_large = get_prop(rng, "CountLarge")
            .or_else(|_| get_prop(rng, "Count"))
            .ok()
            .and_then(|v| v.as_f64());
        let areas_count = get_prop(rng, "Areas")
            .ok()
            .and_then(|v| v.as_dispatch())
            .and_then(|a| get_prop(&a, "Count").ok())
            .and_then(|v| v.as_i32());
        if let Err(reason) = classify_range_cell_count(count_large, areas_count) {
            return (
                "multiCell",
                None,
                String::new(),
                String::new(),
                Some(reason),
            );
        }
        let val_var = get_prop(rng, "Value2").unwrap_or_else(|_| SafeVariant::empty());
        let (kind, numeric_value, raw_text) = val_var.classify_excel_scalar();
        let formatted_text = get_prop(rng, "Text")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_default();
        // Guard against Excel narrow-column overflow display "#####"
        let text_is_overflow =
            !formatted_text.is_empty() && formatted_text.chars().all(|c| c == '#');
        let display_text = if !formatted_text.is_empty() && !text_is_overflow && kind != "error" {
            formatted_text
        } else {
            raw_text.clone()
        };
        (kind, numeric_value, raw_text, display_text, None)
    }

    fn is_workbook_active(app: &IDispatch, wb: &IDispatch) -> bool {
        let Some(active) = get_prop(app, "ActiveWorkbook")
            .ok()
            .and_then(|v| v.as_dispatch())
        else {
            return false;
        };
        let active_full = get_prop(&active, "FullName")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_default();
        let active_name = get_prop(&active, "Name")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_default();
        let wb_full = get_prop(wb, "FullName")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_default();
        let wb_name = get_prop(wb, "Name")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_default();
        (!wb_full.is_empty() && active_full.eq_ignore_ascii_case(&wb_full))
            || (!wb_name.is_empty() && active_name.eq_ignore_ascii_case(&wb_name))
    }

    /// Read live calculated values (both formatted `.Text` and raw `.Value2`) for all Defined Names
    /// in an open Excel / WPS workbook, supporting single-cell ranges, constants, and formula names.
    pub fn read_name_values(
        host_prog_id: &str,
        workbook_name: &str,
    ) -> Result<LiveWorkbookNameValuesResult, String> {
        let _guard = ComGuard::init();
        let (app, wb) = resolve_app_and_workbook(host_prog_id, workbook_name)?;

        let file_name = get_prop(&wb, "Name")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_else(|| workbook_name.to_string());
        let date1904 = get_prop(&wb, "Date1904")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(false);
        let wb_is_active = is_workbook_active(&app, &wb);

        let mut sheets = Vec::new();
        let mut sheet_dispatch_map: HashMap<String, IDispatch> = HashMap::new();
        if let Some(ws_col) = get_prop(&wb, "Worksheets")
            .ok()
            .and_then(|v| v.as_dispatch())
        {
            let ws_count = get_prop(&ws_col, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
            for i in 1..=ws_count {
                if let Some(ws) = get_indexed(&ws_col, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                {
                    if let Some(s) = get_prop(&ws, "Name").ok().and_then(|v| v.as_string()) {
                        sheet_dispatch_map.insert(s.to_lowercase(), ws);
                        sheets.push(s);
                    }
                }
            }
        }

        let mut values = Vec::new();
        if let Some(names_col) = get_prop(&wb, "Names").ok().and_then(|v| v.as_dispatch()) {
            let count = get_prop(&names_col, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
            let mut cache = DispCache::new(&names_col);
            for i in 1..=count {
                let Some(n_obj) = cache
                    .get_indexed("Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let full_name = get_prop(&n_obj, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                if full_name.is_empty() {
                    continue;
                }
                let raw_refers = get_prop(&n_obj, "RefersTo")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                let refers_to = raw_refers
                    .strip_prefix('=')
                    .unwrap_or(&raw_refers)
                    .to_string();
                let (scope_sheet, short_name) = split_com_name(&full_name, &sheets);
                let scope_name = scope_sheet
                    .clone()
                    .unwrap_or_else(|| "Workbook".to_string());

                let (kind, numeric_value, raw_text, display_text, note) = if let Some(rng) =
                    get_prop(&n_obj, "RefersToRange")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                {
                    read_single_cell_range(&rng)
                } else if !raw_refers.is_empty() && !raw_refers.contains('[') {
                    // Formula-based or constant defined name: evaluate on the scoped Worksheet when
                    // available, or verify target workbook is active before using Application.Evaluate.
                    let eval_target: Option<&IDispatch> = if let Some(ref sh) = scope_sheet {
                        sheet_dispatch_map.get(&sh.to_lowercase())
                    } else if wb_is_active {
                        Some(&app)
                    } else {
                        None
                    };

                    if let Some(target_disp) = eval_target {
                        match call_method(
                            target_disp,
                            "Evaluate",
                            vec![SafeVariant::from_str(&raw_refers)],
                        ) {
                            Ok(eval_var) => {
                                if let Some(eval_rng) = eval_var.as_dispatch() {
                                    read_single_cell_range(&eval_rng)
                                } else {
                                    let (k, n, rt) = eval_var.classify_excel_scalar();
                                    let note = if k == "multiCell" {
                                        Some("Evaluated formula returns an array/range".to_string())
                                    } else {
                                        None
                                    };
                                    (k, n, rt.clone(), rt, note)
                                }
                            }
                            Err(_) => (
                                "unresolved",
                                None,
                                String::new(),
                                String::new(),
                                Some("Could not evaluate defined name formula".to_string()),
                            ),
                        }
                    } else {
                        (
                            "unresolved",
                            None,
                            String::new(),
                            String::new(),
                            Some(
                                "Activate target workbook in Excel/WPS to safely evaluate formula-based defined names"
                                    .to_string(),
                            ),
                        )
                    }
                } else {
                    (
                        "unresolved",
                        None,
                        String::new(),
                        String::new(),
                        Some("External or non-range reference".to_string()),
                    )
                };

                values.push(LiveNameValueItem {
                    id: full_name,
                    name: short_name,
                    scope_name,
                    refers_to,
                    kind: kind.to_string(),
                    numeric_value,
                    raw_text,
                    display_text,
                    date1904,
                    note,
                });
            }
        }

        Ok(LiveWorkbookNameValuesResult {
            file_name,
            date1904,
            values,
        })
    }
}

#[cfg(windows)]
pub use win_com::{
    add_name, delete_names, edit_name, get_selection, get_workbook_snapshot, goto_cell, goto_name,
    inline_delete_names, list_open_workbooks, read_name_values, save_workbook, scan_references,
    set_names_visible,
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
pub fn add_name(
    _h: &str,
    _w: &str,
    _n: &str,
    _r: &str,
    _s: Option<&str>,
    _hi: bool,
    _c: &str,
) -> Result<(), String> {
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
#[cfg(not(windows))]
pub fn read_name_values(_h: &str, _w: &str) -> Result<LiveWorkbookNameValuesResult, String> {
    Err("Live Excel/WPS COM link is only available on Windows.".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn splits_com_names_with_quotes_and_scopes() {
        let sheets = vec!["利润表".to_string(), "Summary Sheet".to_string()];
        assert_eq!(
            split_com_name("Revenue", &sheets),
            (None, "Revenue".to_string())
        );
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

    #[test]
    fn matches_shared_excel_formula_golden_parity_fixture() {
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct SheetPrefixCase {
            sheet: String,
            expected: String,
        }
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct InlineExprCase {
            refers_to: String,
            expected: String,
        }
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct RewriteCase {
            label: String,
            formula: String,
            old_name: String,
            new_name: String,
            old_scope_sheet: Option<String>,
            new_scope_sheet: Option<String>,
            current_sheet: String,
            shadowing_sheets: Vec<String>,
            expected_formula: String,
            expected_count: usize,
        }
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct IndirectCase {
            label: String,
            formula: String,
            candidates: Vec<String>,
            current_sheet: String,
            expected_names: Vec<String>,
        }
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct GoldenFixture {
            sheet_prefix_cases: Vec<SheetPrefixCase>,
            inline_expression_cases: Vec<InlineExprCase>,
            rewrite_cases: Vec<RewriteCase>,
            indirect_cases: Vec<IndirectCase>,
        }

        let raw = include_str!("../../tests/fixtures/excel-formula-parity.json");
        let fixture: GoldenFixture =
            serde_json::from_str(raw).expect("failed to parse excel-formula-parity.json");

        for c in &fixture.sheet_prefix_cases {
            assert_eq!(
                format_sheet_prefix(&c.sheet),
                c.expected,
                "sheetPrefix mismatch for {}",
                c.sheet
            );
        }

        for c in &fixture.inline_expression_cases {
            assert_eq!(
                format_inline_expression(&c.refers_to),
                c.expected,
                "inlineExpression mismatch for {}",
                c.refers_to
            );
        }

        for c in &fixture.rewrite_cases {
            let (out, count) = rewrite_formula_identifier_with_shadows(
                &c.formula,
                &c.old_name,
                &c.new_name,
                c.old_scope_sheet.as_deref(),
                c.new_scope_sheet.as_deref(),
                &c.current_sheet,
                &c.shadowing_sheets,
            );
            assert_eq!(
                out, c.expected_formula,
                "rewrite formula mismatch: {}",
                c.label
            );
            assert_eq!(
                count, c.expected_count,
                "rewrite count mismatch: {}",
                c.label
            );
        }

        for c in &fixture.indirect_cases {
            let candidates: Vec<LiveNameItem> = c
                .candidates
                .iter()
                .map(|name| LiveNameItem {
                    full_name: name.clone(),
                    short_name: name.clone(),
                    scope_sheet: None,
                    refers_to: "Sheet1!$A$1".to_string(),
                    hidden: false,
                    comment: String::new(),
                    is_built_in: false,
                })
                .collect();
            let hits =
                find_indirect_refs_in_formula(&c.formula, &candidates, Some(&c.current_sheet));
            let mut matched: Vec<String> = hits.into_iter().map(|h| h.target_full_name).collect();
            matched.sort();
            let mut expected = c.expected_names.clone();
            expected.sort();
            assert_eq!(matched, expected, "indirect mismatch: {}", c.label);
        }
    }

    #[test]
    fn normalizes_com_name_keys_across_quoted_and_unquoted_chinese_sheets() {
        let sheets = vec!["利润表".to_string(), "Summary Sheet".to_string()];
        assert_eq!(
            normalize_com_name_key("'利润表'!Revenue", &sheets),
            normalize_com_name_key("利润表!revenue", &sheets)
        );
        assert_eq!(
            normalize_com_name_key("'Summary Sheet'!TaxRate", &sheets),
            (Some("summary sheet".to_string()), "taxrate".to_string())
        );
        assert_eq!(
            normalize_com_name_key("GlobalRate", &sheets),
            (None, "globalrate".to_string())
        );
    }

    #[test]
    fn blocks_same_scope_name_collision_and_allows_cross_scope_shadowing() {
        let sheets = vec!["利润表".to_string(), "资产负债表".to_string()];
        let existing = vec![
            LiveNameItem {
                full_name: "Revenue".to_string(),
                short_name: "Revenue".to_string(),
                scope_sheet: None,
                refers_to: "'利润表'!$B$2".to_string(),
                hidden: false,
                comment: String::new(),
                is_built_in: false,
            },
            LiveNameItem {
                full_name: "'利润表'!Revenue".to_string(),
                short_name: "Revenue".to_string(),
                scope_sheet: Some("利润表".to_string()),
                refers_to: "'利润表'!$C$2".to_string(),
                hidden: false,
                comment: String::new(),
                is_built_in: false,
            },
        ];

        // Adding duplicate in workbook scope must fail (prevents silent Names.Add overwrite)
        assert!(check_name_collision(&existing, None, "revenue", None, &sheets).is_err());
        // Adding duplicate in same worksheet scope must fail
        assert!(check_name_collision(&existing, Some("利润表"), "REVENUE", None, &sheets).is_err());
        // Moving workbook Revenue -> 利润表 where 利润表!Revenue already exists must fail
        assert!(check_name_collision(
            &existing,
            Some("利润表"),
            "Revenue",
            Some("Revenue"),
            &sheets
        )
        .is_err());
        // Same short name in an unused worksheet scope is valid in Excel
        assert!(
            check_name_collision(&existing, Some("资产负债表"), "Revenue", None, &sheets).is_ok()
        );
        // Editing self in-place (case-only rename) is allowed
        assert!(check_name_collision(
            &existing,
            Some("利润表"),
            "revenue",
            Some("利润表!Revenue"),
            &sheets
        )
        .is_ok());
    }

    #[test]
    fn rejects_large_range_overflow_and_disjoint_multi_area_ranges() {
        // Strict single cell passes
        assert!(classify_range_cell_count(Some(1.0), Some(1)).is_ok());
        // Multi-cell contiguous range rejected
        assert!(classify_range_cell_count(Some(4.0), Some(1)).is_err());
        // Full-sheet CountLarge exceeding i32::MAX (17,179,869,184) rejected
        assert!(classify_range_cell_count(Some(17_179_869_184.0), Some(1)).is_err());
        // Unreadable/None CountLarge rejected conservatively (never defaults to 1)
        assert!(classify_range_cell_count(None, Some(1)).is_err());
        assert!(classify_range_cell_count(Some(f64::NAN), Some(1)).is_err());
        // Disjoint multi-area union (e.g. A1,C1) rejected even if CountLarge misreports
        assert!(classify_range_cell_count(Some(1.0), Some(2)).is_err());
    }

    #[test]
    fn blocks_edit_preflight_on_protected_sheet_or_structure() {
        assert!(validate_edit_preflight(&[], false, false).is_ok());
        assert!(validate_edit_preflight(&[], true, false).is_ok());
        // Scope migration on ProtectStructure workbook is blocked
        let struct_err = validate_edit_preflight(&[], true, true).unwrap_err();
        assert!(struct_err.contains("ProtectStructure"));
        // Editing name referenced on protected sheet is blocked before mutating name
        let sheet_err =
            validate_edit_preflight(&["审定汇总表".to_string()], false, false).unwrap_err();
        assert!(sheet_err.contains("审定汇总表"));
        assert!(sheet_err.contains("#NAME?"));
    }

    #[test]
    fn retains_names_when_inline_delete_has_protected_array_failed_or_indirect_consumers() {
        let targets = vec![
            ((None, "cleanname".to_string()), "CleanName".to_string()),
            ((None, "arrayname".to_string()), "ArrayName".to_string()),
            ((None, "protname".to_string()), "ProtName".to_string()),
            (
                (None, "indirectname".to_string()),
                "IndirectName".to_string(),
            ),
            ((None, "failname".to_string()), "FailName".to_string()),
        ];

        let mut trackers = HashMap::new();
        trackers.insert(
            (None, "arrayname".to_string()),
            InlineRetentionTracker {
                skipped_array_or_spill: 1,
                ..Default::default()
            },
        );
        trackers.insert(
            (None, "protname".to_string()),
            InlineRetentionTracker {
                skipped_protected: 2,
                ..Default::default()
            },
        );
        trackers.insert(
            (None, "indirectname".to_string()),
            InlineRetentionTracker {
                indirect_refs: 1,
                ..Default::default()
            },
        );
        trackers.insert(
            (None, "failname".to_string()),
            InlineRetentionTracker {
                failed_writes: 1,
                ..Default::default()
            },
        );

        let (deletable, retained) = partition_inline_delete_targets(&targets, &trackers);
        assert_eq!(deletable, vec!["CleanName".to_string()]);
        assert_eq!(
            retained,
            vec![
                "ArrayName".to_string(),
                "ProtName".to_string(),
                "IndirectName".to_string(),
                "FailName".to_string()
            ]
        );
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
        println!(
            "Sheets: {:?}, Names count: {}",
            snap.sheets,
            snap.names.len()
        );
        assert!(snap.sheets.iter().any(|s| s == "利润表"));
        assert!(snap.names.iter().any(|n| n.short_name == "Revenue"));
        assert!(snap
            .names
            .iter()
            .any(|n| n.short_name == "HiddenTag" && n.hidden));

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
        println!(
            "Rename result (WPS auto-syncs Name.Name natively): {:?}",
            edit_res
        );

        // Verify live formula in E2 now references NetRevenue (whether updated natively by WPS or by our fallback)
        let refs_after_rename =
            scan_references(&wb.host_prog_id, &wb.name).expect("scan after rename failed");
        let net_rev_refs = refs_after_rename
            .references_by_name
            .get("NetRevenue")
            .expect("NetRevenue refs missing after rename");
        println!("Refs for NetRevenue after rename: {:?}", net_rev_refs);
        assert!(
            net_rev_refs
                .iter()
                .any(|r| r.location == "E2" && r.formula == "SUM(NetRevenue)"),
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

        let inline_res =
            inline_delete_names(&wb.host_prog_id, &wb.name, &["TotalCost".to_string()])
                .expect("inline_delete_names failed");
        println!("Inline delete result: {:?}", inline_res);
        assert_eq!(inline_res.deleted_count, 1);
        assert!(inline_res.updated_formulas >= 1);

        let snap_after =
            get_workbook_snapshot(&wb.host_prog_id, &wb.name).expect("snapshot after edits failed");
        assert!(snap_after
            .names
            .iter()
            .any(|n| n.short_name == "LocalRevenue" && n.scope_sheet.as_deref() == Some("利润表")));
        assert!(snap_after
            .names
            .iter()
            .any(|n| n.short_name == "AddedLiveName"));
        assert!(!snap_after.names.iter().any(|n| n.short_name == "TotalCost"));
        // Verify WPS internal _xlfn.* name is safely flagged as built-in!
        for n in &snap_after.names {
            if n.short_name.to_ascii_lowercase().starts_with("_xlfn.") {
                assert!(
                    n.is_built_in,
                    "_xlfn.* internal name must be protected as built-in"
                );
            }
        }
        println!("WPS 12.1 live COM smoke test PASSED completely!");
    }
}
