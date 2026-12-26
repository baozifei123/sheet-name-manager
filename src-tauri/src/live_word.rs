use serde::{Deserialize, Serialize};
use std::collections::HashMap;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordDocInfo {
    pub host_prog_id: String,
    pub host_label: String,
    pub name: String,
    pub full_name: String,
    pub saved: bool,
    pub read_only: bool,
    pub is_active: bool,
    pub bookmark_count: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordBookmarkItem {
    pub name: String,
    pub text_preview: String,
    pub full_text: String,
    pub page_number: Option<i32>,
    pub is_empty: bool,
    pub is_hidden: bool,
    pub is_protected: bool,
    pub is_junk: bool,
    pub is_cross_structure: bool,
    pub structure_warning: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordRefItem {
    /// 'hyperlink' | 'ref' | 'pageref' | 'noteref' | 'hyperlinkField'
    pub source_type: String,
    /// 1-based index inside Hyperlinks or Fields collection for click-to-jump
    pub collection_index: i32,
    pub target_name: String,
    pub instruction: String,
    pub page_number: Option<i32>,
    pub match_start: usize,
    pub match_end: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordSnapshot {
    pub document: LiveWordDocInfo,
    pub bookmarks: Vec<LiveWordBookmarkItem>,
    pub references_by_name: HashMap<String, Vec<LiveWordRefItem>>,
    pub dangling_references: Vec<LiveWordRefItem>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordSelectionInfo {
    pub text_preview: String,
    pub is_empty: bool,
    pub page_number: Option<i32>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordEditResult {
    pub updated_refs: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordBookmarkFillInput {
    pub name: String,
    pub text: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordBatchFillItemResult {
    pub name: String,
    pub ok: bool,
    pub error: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LiveWordBatchFillResult {
    pub filled_count: usize,
    pub failed_count: usize,
    pub updated_fields: bool,
    pub results: Vec<LiveWordBatchFillItemResult>,
}

pub fn is_protected_bookmark(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower.starts_with("_toc") || lower.starts_with("_ref") || lower.starts_with("_hlt")
}

pub fn is_junk_bookmark(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower == "_goback" || lower.starts_with("_hlk") || lower.starts_with("ole_link")
}

/// Parse a Word field code (e.g. ` REF MyBook \h `, ` PAGEREF _Toc1 \h `, ` HYPERLINK \l "Sec1" `)
/// returning (source_type, target_name, utf16_match_start, utf16_match_end).
pub fn parse_word_field_bookmark(code: &str) -> Option<(String, String, usize, usize)> {
    let trimmed = code.trim();
    if trimmed.is_empty() {
        return None;
    }

    // Tokenize respecting double quotes while tracking byte offsets inside `trimmed`
    let mut tokens: Vec<(String, usize, usize)> = Vec::new();
    let bytes = trimmed.as_bytes();
    let len = bytes.len();
    let mut i = 0;

    while i < len {
        while i < len && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= len {
            break;
        }
        if bytes[i] == b'"' {
            i += 1;
            let inner_start = i;
            while i < len && bytes[i] != b'"' {
                if bytes[i] == b'\\' && i + 1 < len {
                    i += 2;
                    continue;
                }
                i += 1;
            }
            let inner_end = i;
            if i < len && bytes[i] == b'"' {
                i += 1;
            }
            tokens.push((
                trimmed[inner_start..inner_end].to_string(),
                inner_start,
                inner_end,
            ));
        } else if bytes[i] == b'\\' {
            // Switch token (e.g. \l, \h, \#) stopping before whitespace, quote, or another switch
            let start = i;
            i += 1;
            while i < len
                && !bytes[i].is_ascii_whitespace()
                && bytes[i] != b'"'
                && bytes[i] != b'\\'
            {
                i += 1;
            }
            tokens.push((trimmed[start..i].to_string(), start, i));
        } else {
            let start = i;
            while i < len
                && !bytes[i].is_ascii_whitespace()
                && bytes[i] != b'"'
                && bytes[i] != b'\\'
            {
                i += 1;
            }
            tokens.push((trimmed[start..i].to_string(), start, i));
        }
    }

    if tokens.len() < 2 {
        return None;
    }

    let cmd = tokens[0].0.to_ascii_uppercase();
    if matches!(cmd.as_str(), "REF" | "PAGEREF" | "NOTEREF") {
        let (target, b_start, b_end) = &tokens[1];
        if target.is_empty() || target.starts_with('\\') {
            return None;
        }
        let source_type = match cmd.as_str() {
            "REF" => "ref",
            "PAGEREF" => "pageref",
            _ => "noteref",
        };
        let js_start = trimmed[..*b_start].encode_utf16().count();
        let js_end = trimmed[..*b_end].encode_utf16().count();
        return Some((source_type.to_string(), target.clone(), js_start, js_end));
    }

    if cmd == "HYPERLINK" {
        for idx in 1..tokens.len().saturating_sub(1) {
            if tokens[idx].0.eq_ignore_ascii_case("\\l") {
                let (target, b_start, b_end) = &tokens[idx + 1];
                if target.is_empty() || target.starts_with('\\') {
                    return None;
                }
                let js_start = trimmed[..*b_start].encode_utf16().count();
                let js_end = trimmed[..*b_end].encode_utf16().count();
                return Some((
                    "hyperlinkField".to_string(),
                    target.clone(),
                    js_start,
                    js_end,
                ));
            }
        }
    }

    None
}

/// Rewrite the bookmark target inside a Word field code if it matches `old_name` (case-insensitive).
pub fn rewrite_word_field_bookmark(code: &str, old_name: &str, new_name: &str) -> Option<String> {
    let trimmed_start = code.len() - code.trim_start().len();
    let trimmed = code.trim();
    let (_, target, js_start, js_end) = parse_word_field_bookmark(trimmed)?;
    if !target.eq_ignore_ascii_case(old_name) {
        return None;
    }
    // Convert UTF-16 offsets back to UTF-8 byte offsets inside `trimmed`
    let mut b_start = 0usize;
    let mut b_end = trimmed.len();
    let mut u16_pos = 0usize;
    for (byte_idx, ch) in trimmed.char_indices() {
        if u16_pos == js_start {
            b_start = byte_idx;
        }
        u16_pos += ch.len_utf16();
        if u16_pos == js_end {
            b_end = byte_idx + ch.len_utf8();
            break;
        }
    }
    let abs_start = trimmed_start + b_start;
    let abs_end = trimmed_start + b_end;
    let mut out = code.to_string();
    out.replace_range(abs_start..abs_end, new_name);
    Some(out)
}

/// Structural metrics collected from a Word/WPS `Bookmark.Range` to determine whether
/// overwriting `Range.Text` is safe or would destroy tables, cells, images, fields, or nested bookmarks.
#[derive(Debug, Clone, Default)]
pub struct BookmarkRangeMetrics {
    pub tables_count: i32,
    pub cells_count: i32,
    pub paragraphs_count: i32,
    pub inline_shapes_count: i32,
    pub shape_range_count: i32,
    pub fields_count: i32,
    pub bookmarks_count: i32,
    /// True when `tables_count > 0` and the range wraps or extends outside a single cell boundary.
    pub wraps_or_crosses_table_boundary: bool,
    pub raw_text: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum BookmarkRangeSafety {
    Editable,
    /// Valid single table-cell selection whose range includes trailing `\r\x07` (2) or `\x07` (1).
    EditableTrimEndChars(i32),
    BlockedCrossStructure(String),
}

/// Assess whether a Word bookmark `Range` can safely accept `Range.Text = ...` without destroying
/// table structures, nested bookmarks, fields, or multi-paragraph formatting.
pub fn assess_bookmark_range_structure(m: &BookmarkRangeMetrics) -> BookmarkRangeSafety {
    let mut reasons: Vec<&'static str> = Vec::new();
    if m.tables_count > 1 || m.wraps_or_crosses_table_boundary {
        reasons.push("包裹或跨越表格边界");
    }
    if m.cells_count > 1 {
        reasons.push("跨越多个表格单元格");
    }
    // Check for interior cell/row end markers (\u{0007}) beyond a single trailing cell-end marker
    let body_without_trailing_cell_end = m
        .raw_text
        .strip_suffix("\r\u{0007}")
        .or_else(|| m.raw_text.strip_suffix('\u{0007}'))
        .unwrap_or(&m.raw_text);
    if body_without_trailing_cell_end.contains('\u{0007}') {
        reasons.push("包含多个表格单元格结束符");
    }
    if m.paragraphs_count > 1 {
        reasons.push("跨越多个段落");
    }
    if m.inline_shapes_count > 0 || m.shape_range_count > 0 {
        reasons.push("包含图片或图形对象");
    }
    if m.fields_count > 0 {
        reasons.push("内部包含 Word 域代码");
    }
    if m.bookmarks_count > 1 {
        reasons.push("内部嵌套了其他书签");
    }
    if !reasons.is_empty() {
        return BookmarkRangeSafety::BlockedCrossStructure(format!(
            "跨结构书签（{}）：为防止删除表格或破坏文档结构，已禁止直接覆写正文",
            reasons.join("、")
        ));
    }
    if m.raw_text.ends_with("\r\u{0007}") {
        return BookmarkRangeSafety::EditableTrimEndChars(2);
    }
    if m.raw_text.ends_with('\u{0007}') {
        return BookmarkRangeSafety::EditableTrimEndChars(1);
    }
    BookmarkRangeSafety::Editable
}

/// Preflight guard against Word/WPS protected documents (`WdProtectionType::wdNoProtection == -1`).
pub fn check_word_write_preflight(protection_type: Option<i32>) -> Result<(), String> {
    if let Some(pt) = protection_type {
        if pt != -1 {
            return Err(format!(
                "当前 Word/WPS 文档处于受保护状态（ProtectionType={pt}），无法修改书签或写入正文。请先解除文档保护后重试。"
            ));
        }
    }
    Ok(())
}

#[cfg(windows)]
mod win_word_com {
    use super::*;
    use crate::com_util::{
        attach_active_app, call_method, enumerate_rot_dispatches, get_indexed, get_prop, put_prop,
        put_prop_restore, ComGuard, DispCache, SafeVariant,
    };
    use std::collections::HashSet;
    use windows::Win32::System::Com::IDispatch;

    const WD_ACTIVE_END_PAGE_NUMBER: i32 = 3;
    const WD_ALERTS_NONE: i32 = 0;
    const STORY_INDEX_STRIDE: i32 = 1_000_000;
    const MAX_STORY_RANGES: usize = 256;

    const CANDIDATE_PROG_IDS: &[(&str, &str)] = &[
        ("Word.Application", "Word / WPS Writer"),
        ("KWPS.Application", "WPS Writer"),
        ("WPS.Application", "WPS Writer"),
    ];

    /// Temporarily sets Bookmarks.ShowHidden = true so hidden bookmarks (_Toc*, _Hlk*, _GoBack)
    /// are visible through COM, restoring the original setting on drop.
    struct ShowHiddenGuard {
        bookmarks: IDispatch,
        prev_show_hidden: Option<bool>,
    }

    impl ShowHiddenGuard {
        fn enter(bookmarks: &IDispatch) -> Self {
            let prev_show_hidden = get_prop(bookmarks, "ShowHidden")
                .ok()
                .and_then(|v| v.as_bool());
            let _ = put_prop(bookmarks, "ShowHidden", SafeVariant::from_bool(true));
            Self {
                bookmarks: bookmarks.clone(),
                prev_show_hidden,
            }
        }
    }

    impl Drop for ShowHiddenGuard {
        fn drop(&mut self) {
            if let Some(prev) = self.prev_show_hidden {
                let _ = put_prop(&self.bookmarks, "ShowHidden", SafeVariant::from_bool(prev));
            }
        }
    }

    /// Collect all Word/WPS StoryRanges in deterministic order (MainText first -> ordinal 0,
    /// followed by headers, footers, footnotes, endnotes, and text frames via NextStoryRange).
    fn collect_all_story_ranges(doc: &IDispatch) -> Vec<IDispatch> {
        let mut stories: Vec<IDispatch> = Vec::new();
        let Ok(sr_var) = get_prop(doc, "StoryRanges") else {
            return stories;
        };
        let Some(sr_col) = sr_var.as_dispatch() else {
            return stories;
        };

        // Always try wdMainTextStory (1) first so story ordinal 0 matches Document main body
        let mut seen_story_types: HashSet<i32> = HashSet::new();
        let mut push_story_chain = |first: IDispatch| {
            let mut current = Some(first);
            while let Some(rng) = current {
                if stories.len() >= MAX_STORY_RANGES {
                    break;
                }
                let next = get_prop(&rng, "NextStoryRange")
                    .ok()
                    .and_then(|v| v.as_dispatch());
                stories.push(rng);
                current = next;
            }
        };

        // Word WdStoryType constants: 1=MainText, 2=Footnotes, 3=Endnotes, 4=Comments,
        // 5=TextFrame, 6=EvenPagesHeader, 7=PrimaryHeader, 8=EvenPagesFooter,
        // 9=PrimaryFooter, 10=FirstPageHeader, 11=FirstPageFooter
        for story_type in [1i32, 7, 6, 10, 9, 8, 11, 2, 3, 4, 5] {
            if let Ok(rng_var) =
                get_indexed(&sr_col, "Item", vec![SafeVariant::from_i32(story_type)])
            {
                if let Some(rng) = rng_var.as_dispatch() {
                    if seen_story_types.insert(story_type) {
                        push_story_chain(rng);
                    }
                }
            }
        }

        stories
    }

    fn collect_all_open_documents() -> Vec<(String, IDispatch, IDispatch)> {
        let mut out = Vec::new();
        let mut seen = HashSet::<String>::new();

        for (prog_id, _) in CANDIDATE_PROG_IDS {
            let Some(app) = attach_active_app(prog_id) else {
                continue;
            };
            let Ok(docs_var) = get_prop(&app, "Documents") else {
                continue;
            };
            let Some(docs) = docs_var.as_dispatch() else {
                continue;
            };
            let count = get_prop(&docs, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
            let mut cache = DispCache::new(&docs);
            for i in 1..=count {
                let Ok(doc_var) = cache.get_indexed("Item", vec![SafeVariant::from_i32(i)]) else {
                    continue;
                };
                let Some(doc) = doc_var.as_dispatch() else {
                    continue;
                };
                let name = get_prop(&doc, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                let full = get_prop(&doc, "FullName")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_else(|| name.clone());
                let dedup = format!("{}|{}", full.to_lowercase(), name.to_lowercase());
                if !name.is_empty() && seen.insert(dedup) {
                    out.push(((*prog_id).to_string(), app.clone(), doc));
                }
            }
        }

        // Also scan ROT for multi-instance Word/WPS documents (with CoTaskMemFree cleanup)
        for (display_name, doc) in enumerate_rot_dispatches(|lower| {
            let is_system_template = lower.ends_with("\\normal.dotm")
                || lower.ends_with("\\normal.dot")
                || lower.ends_with("\\normalemail.dotm")
                || lower.contains("\\~$");
            !is_system_template
                && (lower.ends_with(".docx")
                    || lower.ends_with(".docm")
                    || lower.ends_with(".doc")
                    || lower.ends_with(".dotx")
                    || lower.ends_with(".dotm")
                    || lower.ends_with(".wps"))
        }) {
            if let Some(app) = get_prop(&doc, "Application")
                .ok()
                .and_then(|v| v.as_dispatch())
            {
                let name = get_prop(&doc, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                let full = get_prop(&doc, "FullName")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_else(|| display_name.clone());
                let dedup = format!("{}|{}", full.to_lowercase(), name.to_lowercase());
                if !name.is_empty() && seen.insert(dedup) {
                    out.push((format!("ROT:{full}"), app, doc));
                }
            }
        }

        out
    }

    fn find_document(app: &IDispatch, doc_name: &str) -> Result<IDispatch, String> {
        let docs = get_prop(app, "Documents")?
            .as_dispatch()
            .ok_or("Documents collection unavailable")?;
        let count = get_prop(&docs, "Count")?.as_i32().unwrap_or(0);
        for i in 1..=count {
            if let Ok(doc_var) = get_indexed(&docs, "Item", vec![SafeVariant::from_i32(i)]) {
                if let Some(doc) = doc_var.as_dispatch() {
                    let name = get_prop(&doc, "Name")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    let full = get_prop(&doc, "FullName")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    if name.eq_ignore_ascii_case(doc_name) || full.eq_ignore_ascii_case(doc_name) {
                        return Ok(doc);
                    }
                }
            }
        }
        Err(format!("Document not found: {doc_name}"))
    }

    fn resolve_app_and_doc(
        host_prog_id: &str,
        doc_name: &str,
    ) -> Result<(IDispatch, IDispatch), String> {
        if !host_prog_id.starts_with("ROT:") {
            if let Some(app) = attach_active_app(host_prog_id) {
                if let Ok(doc) = find_document(&app, doc_name) {
                    return Ok((app, doc));
                }
            }
        }
        for (_key, app, doc) in collect_all_open_documents() {
            let name = get_prop(&doc, "Name")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            let full = get_prop(&doc, "FullName")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            if name.eq_ignore_ascii_case(doc_name) || full.eq_ignore_ascii_case(doc_name) {
                return Ok((app, doc));
            }
        }
        Err(format!(
            "Document is no longer open in Word/WPS: {doc_name}"
        ))
    }

    fn read_doc_info(
        app: &IDispatch,
        doc: &IDispatch,
        host_prog_id: &str,
    ) -> Option<LiveWordDocInfo> {
        let host_label = get_prop(app, "Name")
            .ok()
            .and_then(|v| v.as_string())
            .filter(|s| !s.trim().is_empty())
            .unwrap_or_else(|| "Word / WPS Writer".to_string());

        let active_key = get_prop(app, "ActiveDocument")
            .ok()
            .and_then(|v| v.as_dispatch())
            .and_then(|ad| {
                let n = get_prop(&ad, "Name").ok()?.as_string()?;
                let f = get_prop(&ad, "FullName")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_else(|| n.clone());
                Some(format!("{}|{}", f.to_lowercase(), n.to_lowercase()))
            });

        let name = get_prop(doc, "Name").ok()?.as_string()?;
        let full_name = get_prop(doc, "FullName")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_else(|| name.clone());
        let saved = get_prop(doc, "Saved")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(true);
        let read_only = get_prop(doc, "ReadOnly")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(false);

        let bookmark_count = get_prop(doc, "Bookmarks")
            .ok()
            .and_then(|v| v.as_dispatch())
            .map(|bms| {
                let _sh = ShowHiddenGuard::enter(&bms);
                get_prop(&bms, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0)
                    .max(0) as usize
            })
            .unwrap_or(0);

        let key = format!("{}|{}", full_name.to_lowercase(), name.to_lowercase());
        let is_active = active_key.as_ref().map(|a| a == &key).unwrap_or(false);

        Some(LiveWordDocInfo {
            host_prog_id: host_prog_id.to_string(),
            host_label,
            name,
            full_name,
            saved,
            read_only,
            is_active,
            bookmark_count,
        })
    }

    fn clean_word_text(raw: &str) -> String {
        raw.replace('\r', "\n")
            .replace('\u{0007}', "")
            .trim_end_matches('\n')
            .to_string()
    }

    fn prop_collection_count(parent: &IDispatch, prop_name: &str) -> i32 {
        get_prop(parent, prop_name)
            .ok()
            .and_then(|v| v.as_dispatch())
            .and_then(|col| get_prop(&col, "Count").ok())
            .and_then(|v| v.as_i32())
            .unwrap_or(0)
    }

    fn ensure_doc_unprotected(doc: &IDispatch) -> Result<(), String> {
        let pt = get_prop(doc, "ProtectionType")
            .ok()
            .and_then(|v| v.as_i32());
        check_word_write_preflight(pt)
    }

    /// Inspect a live Word/WPS `Bookmark.Range` for cross-table / cross-paragraph / nested-bookmark
    /// hazards before allowing text replacement.
    fn inspect_bookmark_range_safety(rng: &IDispatch, raw_text: &str) -> BookmarkRangeSafety {
        let tables_count = prop_collection_count(rng, "Tables");
        let cells_count = if tables_count > 0 {
            prop_collection_count(rng, "Cells")
        } else {
            0
        };
        let paragraphs_count = prop_collection_count(rng, "Paragraphs");
        let inline_shapes_count = prop_collection_count(rng, "InlineShapes");
        let shape_range_count = prop_collection_count(rng, "ShapeRange");
        let fields_count = prop_collection_count(rng, "Fields");
        let bookmarks_count = prop_collection_count(rng, "Bookmarks");

        // When inside a table, verify the bookmark does NOT engulf or cross outside a single cell.
        let wraps_or_crosses_table_boundary = if tables_count == 1 && cells_count == 1 {
            let rng_start = get_prop(rng, "Start").ok().and_then(|v| v.as_i32());
            let rng_end = get_prop(rng, "End").ok().and_then(|v| v.as_i32());
            let cell_bounds = get_prop(rng, "Cells")
                .ok()
                .and_then(|v| v.as_dispatch())
                .and_then(|cells| get_indexed(&cells, "Item", vec![SafeVariant::from_i32(1)]).ok())
                .and_then(|v| v.as_dispatch())
                .and_then(|cell| get_prop(&cell, "Range").ok())
                .and_then(|v| v.as_dispatch())
                .and_then(|cr| {
                    let cs = get_prop(&cr, "Start").ok()?.as_i32()?;
                    let ce = get_prop(&cr, "End").ok()?.as_i32()?;
                    Some((cs, ce))
                });
            match (rng_start, rng_end, cell_bounds) {
                (Some(rs), Some(re), Some((cs, ce))) => rs < cs || re > ce,
                _ => false,
            }
        } else {
            tables_count > 0 && cells_count == 0
        };

        let metrics = BookmarkRangeMetrics {
            tables_count,
            cells_count,
            paragraphs_count,
            inline_shapes_count,
            shape_range_count,
            fields_count,
            bookmarks_count,
            wraps_or_crosses_table_boundary,
            raw_text: raw_text.to_string(),
        };
        assess_bookmark_range_structure(&metrics)
    }

    /// Safely overwrite a bookmark's `Range.Text` after enforcing cross-structure protection
    /// and trimming trailing cell-end markers (`\r\x07`) on valid single-cell selections.
    fn safe_write_bookmark_range_text(rng: &IDispatch, new_text: &str) -> Result<(), String> {
        let raw_text = get_prop(rng, "Text")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_default();
        match inspect_bookmark_range_safety(rng, &raw_text) {
            BookmarkRangeSafety::BlockedCrossStructure(msg) => return Err(msg),
            BookmarkRangeSafety::EditableTrimEndChars(trim) => {
                if let (Some(start), Some(end)) = (
                    get_prop(rng, "Start").ok().and_then(|v| v.as_i32()),
                    get_prop(rng, "End").ok().and_then(|v| v.as_i32()),
                ) {
                    let safe_end = (end - trim).max(start);
                    let _ = put_prop(rng, "End", SafeVariant::from_i32(safe_end));
                }
            }
            BookmarkRangeSafety::Editable => {}
        }
        put_prop(rng, "Text", SafeVariant::from_str(new_text))
    }

    fn make_preview(text: &str) -> String {
        let single: String = text.split_whitespace().collect::<Vec<_>>().join(" ");
        let chars: Vec<char> = single.chars().collect();
        if chars.len() > 140 {
            format!("{}…", chars[..140].iter().collect::<String>())
        } else {
            single
        }
    }

    pub fn list_open_documents() -> Result<Vec<LiveWordDocInfo>, String> {
        let _guard = ComGuard::init();
        let mut results: Vec<LiveWordDocInfo> = collect_all_open_documents()
            .into_iter()
            .filter_map(|(host_id, app, doc)| read_doc_info(&app, &doc, &host_id))
            .collect();
        results.sort_by(|a, b| b.is_active.cmp(&a.is_active).then(a.name.cmp(&b.name)));
        Ok(results)
    }

    pub fn get_document_snapshot(
        host_prog_id: &str,
        doc_name: &str,
    ) -> Result<LiveWordSnapshot, String> {
        let _guard = ComGuard::init();
        let (app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        let document = read_doc_info(&app, &doc, host_prog_id)
            .ok_or("Failed to read Word document metadata")?;

        let mut bookmarks = Vec::new();
        let mut by_lower_name: HashMap<String, String> = HashMap::new();
        let mut references_by_name: HashMap<String, Vec<LiveWordRefItem>> = HashMap::new();

        if let Some(bms) = get_prop(&doc, "Bookmarks")
            .ok()
            .and_then(|v| v.as_dispatch())
        {
            let _sh = ShowHiddenGuard::enter(&bms);
            let count = get_prop(&bms, "Count")
                .ok()
                .and_then(|v| v.as_i32())
                .unwrap_or(0);
            for i in 1..=count {
                let Some(bm) = get_indexed(&bms, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let name = get_prop(&bm, "Name")
                    .ok()
                    .and_then(|v| v.as_string())
                    .unwrap_or_default();
                if name.is_empty() {
                    continue;
                }
                let is_empty = get_prop(&bm, "Empty")
                    .ok()
                    .and_then(|v| v.as_bool())
                    .unwrap_or(false);
                let (full_text, page_number, is_cross_structure, structure_warning) =
                    if let Some(rng) = get_prop(&bm, "Range").ok().and_then(|v| v.as_dispatch()) {
                        let raw = get_prop(&rng, "Text")
                            .ok()
                            .and_then(|v| v.as_string())
                            .unwrap_or_default();
                        let page = get_indexed(
                            &rng,
                            "Information",
                            vec![SafeVariant::from_i32(WD_ACTIVE_END_PAGE_NUMBER)],
                        )
                        .ok()
                        .and_then(|v| v.as_i32())
                        .filter(|p| *p > 0);
                        let (cross, warn) = if is_empty {
                            (false, None)
                        } else {
                            match inspect_bookmark_range_safety(&rng, &raw) {
                                BookmarkRangeSafety::BlockedCrossStructure(msg) => {
                                    (true, Some(msg))
                                }
                                _ => (false, None),
                            }
                        };
                        (clean_word_text(&raw), page, cross, warn)
                    } else {
                        (String::new(), None, false, None)
                    };

                let text_preview = make_preview(&full_text);
                by_lower_name.insert(name.to_lowercase(), name.clone());
                references_by_name.insert(name.clone(), Vec::new());

                bookmarks.push(LiveWordBookmarkItem {
                    is_hidden: name.starts_with('_'),
                    is_protected: is_protected_bookmark(&name),
                    is_junk: is_junk_bookmark(&name),
                    is_cross_structure,
                    structure_warning,
                    name,
                    text_preview,
                    full_text,
                    page_number,
                    is_empty,
                });
            }
        }

        let mut dangling_references = Vec::new();

        // Collect all StoryRanges (main body, headers, footers, footnotes, endnotes, text frames).
        // Fall back to `doc` itself if StoryRanges is unavailable on an older host.
        let stories = collect_all_story_ranges(&doc);
        let containers: Vec<(i32, IDispatch)> = if stories.is_empty() {
            vec![(0, doc.clone())]
        } else {
            stories
                .into_iter()
                .enumerate()
                .map(|(idx, s)| (idx as i32, s))
                .collect()
        };

        for (story_ordinal, container) in &containers {
            let mut seen_hyperlink_anchors: HashSet<(i32, String)> = HashSet::new();

            // 1. Scan Hyperlinks in this story for internal bookmark anchors (SubAddress)
            if let Some(hls) = get_prop(container, "Hyperlinks")
                .ok()
                .and_then(|v| v.as_dispatch())
            {
                let count = get_prop(&hls, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0);
                let mut cache = DispCache::new(&hls);
                for i in 1..=count {
                    let Some(hl) = cache
                        .get_indexed("Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let sub = get_prop(&hl, "SubAddress")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    let addr = get_prop(&hl, "Address")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    if sub.is_empty() || !addr.is_empty() {
                        continue;
                    }
                    let hl_range = get_prop(&hl, "Range").ok().and_then(|v| v.as_dispatch());
                    let range_start = hl_range
                        .as_ref()
                        .and_then(|rng| get_prop(rng, "Start").ok())
                        .and_then(|v| v.as_i32())
                        .unwrap_or(-1);
                    if range_start >= 0 {
                        seen_hyperlink_anchors.insert((range_start, sub.to_lowercase()));
                    }
                    let page_number = hl_range
                        .as_ref()
                        .and_then(|rng| {
                            get_indexed(
                                rng,
                                "Information",
                                vec![SafeVariant::from_i32(WD_ACTIVE_END_PAGE_NUMBER)],
                            )
                            .ok()
                        })
                        .and_then(|v| v.as_i32())
                        .filter(|p| *p > 0);

                    let instr = format!("HYPERLINK anchor=\"{sub}\"");
                    let item = LiveWordRefItem {
                        source_type: "hyperlink".to_string(),
                        collection_index: story_ordinal * STORY_INDEX_STRIDE + i,
                        target_name: sub.clone(),
                        instruction: instr,
                        page_number,
                        match_start: 18,
                        match_end: 18 + sub.encode_utf16().count(),
                    };
                    if let Some(canonical) = by_lower_name.get(&sub.to_lowercase()) {
                        if let Some(list) = references_by_name.get_mut(canonical) {
                            list.push(item);
                        }
                    } else {
                        dangling_references.push(item);
                    }
                }
            }

            // 2. Scan Fields in this story for REF / PAGEREF / NOTEREF / HYPERLINK \l
            if let Some(fields) = get_prop(container, "Fields")
                .ok()
                .and_then(|v| v.as_dispatch())
            {
                let count = get_prop(&fields, "Count")
                    .ok()
                    .and_then(|v| v.as_i32())
                    .unwrap_or(0);
                let mut cache = DispCache::new(&fields);
                for i in 1..=count {
                    let Some(fld) = cache
                        .get_indexed("Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let Some(code_rng) = get_prop(&fld, "Code").ok().and_then(|v| v.as_dispatch())
                    else {
                        continue;
                    };
                    let raw_code = get_prop(&code_rng, "Text")
                        .ok()
                        .and_then(|v| v.as_string())
                        .unwrap_or_default();
                    let Some((source_type, target_name, match_start, match_end)) =
                        parse_word_field_bookmark(&raw_code)
                    else {
                        continue;
                    };

                    // Deduplicate internal HYPERLINK \l fields that were already captured via Story.Hyperlinks
                    if source_type == "hyperlinkField" && !seen_hyperlink_anchors.is_empty() {
                        let result_start = get_prop(&fld, "Result")
                            .ok()
                            .and_then(|v| v.as_dispatch())
                            .and_then(|r| get_prop(&r, "Start").ok())
                            .and_then(|v| v.as_i32());
                        let code_start = get_prop(&code_rng, "Start").ok().and_then(|v| v.as_i32());
                        let lower_target = target_name.to_lowercase();
                        let already_counted =
                            [result_start, code_start].into_iter().flatten().any(|pos| {
                                seen_hyperlink_anchors.contains(&(pos, lower_target.clone()))
                                    || seen_hyperlink_anchors
                                        .contains(&(pos.saturating_sub(1), lower_target.clone()))
                            });
                        if already_counted {
                            continue;
                        }
                    }

                    let page_number = get_indexed(
                        &code_rng,
                        "Information",
                        vec![SafeVariant::from_i32(WD_ACTIVE_END_PAGE_NUMBER)],
                    )
                    .ok()
                    .and_then(|v| v.as_i32())
                    .filter(|p| *p > 0);

                    let item = LiveWordRefItem {
                        source_type,
                        collection_index: story_ordinal * STORY_INDEX_STRIDE + i,
                        target_name: target_name.clone(),
                        instruction: raw_code.trim().to_string(),
                        page_number,
                        match_start,
                        match_end,
                    };
                    if let Some(canonical) = by_lower_name.get(&target_name.to_lowercase()) {
                        if let Some(list) = references_by_name.get_mut(canonical) {
                            list.push(item);
                        }
                    } else {
                        dangling_references.push(item);
                    }
                }
            }
        }

        Ok(LiveWordSnapshot {
            document,
            bookmarks,
            references_by_name,
            dangling_references,
        })
    }

    pub fn goto_bookmark(host_prog_id: &str, doc_name: &str, name: &str) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        let bms = get_prop(&doc, "Bookmarks")?
            .as_dispatch()
            .ok_or("Bookmarks unavailable")?;
        let _sh = ShowHiddenGuard::enter(&bms);
        let bm = get_indexed(&bms, "Item", vec![SafeVariant::from_str(name)])?
            .as_dispatch()
            .ok_or_else(|| format!("Bookmark not found: {name}"))?;

        let _ = call_method(&doc, "Activate", vec![]);
        let _ = call_method(&bm, "Select", vec![]);
        if let (Some(win), Some(rng)) = (
            get_prop(&app, "ActiveWindow")
                .ok()
                .and_then(|v| v.as_dispatch()),
            get_prop(&bm, "Range").ok().and_then(|v| v.as_dispatch()),
        ) {
            let _ = call_method(
                &win,
                "ScrollIntoView",
                vec![
                    SafeVariant::from_dispatch(&rng),
                    SafeVariant::from_bool(true),
                ],
            );
        }
        Ok(())
    }

    pub fn goto_reference(
        host_prog_id: &str,
        doc_name: &str,
        source_type: &str,
        collection_index: i32,
    ) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        let _ = call_method(&doc, "Activate", vec![]);

        let story_ordinal = (collection_index / STORY_INDEX_STRIDE).max(0) as usize;
        let item_index = collection_index % STORY_INDEX_STRIDE;

        let container = if story_ordinal == 0 {
            doc.clone()
        } else {
            let stories = collect_all_story_ranges(&doc);
            stories
                .get(story_ordinal)
                .cloned()
                .ok_or("Story range no longer available for reference")?
        };

        let rng = if source_type == "hyperlink" {
            let hls = get_prop(&container, "Hyperlinks")?
                .as_dispatch()
                .ok_or("Hyperlinks unavailable")?;
            let hl = get_indexed(&hls, "Item", vec![SafeVariant::from_i32(item_index)])?
                .as_dispatch()
                .ok_or("Hyperlink item not found")?;
            get_prop(&hl, "Range")?
                .as_dispatch()
                .ok_or("Hyperlink Range unavailable")?
        } else {
            let fields = get_prop(&container, "Fields")?
                .as_dispatch()
                .ok_or("Fields unavailable")?;
            let fld = get_indexed(&fields, "Item", vec![SafeVariant::from_i32(item_index)])?
                .as_dispatch()
                .ok_or("Field item not found")?;
            get_prop(&fld, "Result")
                .or_else(|_| get_prop(&fld, "Code"))?
                .as_dispatch()
                .ok_or("Field Range unavailable")?
        };

        let _ = call_method(&rng, "Select", vec![]);
        if let Some(win) = get_prop(&app, "ActiveWindow")
            .ok()
            .and_then(|v| v.as_dispatch())
        {
            let _ = call_method(
                &win,
                "ScrollIntoView",
                vec![
                    SafeVariant::from_dispatch(&rng),
                    SafeVariant::from_bool(true),
                ],
            );
        }
        Ok(())
    }

    pub fn get_selection(
        host_prog_id: &str,
        doc_name: &str,
    ) -> Result<Option<LiveWordSelectionInfo>, String> {
        let _guard = ComGuard::init();
        let (app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        let Some(sel) = get_prop(&app, "Selection")
            .ok()
            .and_then(|v| v.as_dispatch())
        else {
            return Ok(None);
        };
        // Verify that the active Word selection belongs to the target document (not another open doc)
        let sel_doc = get_prop(&sel, "Document")
            .ok()
            .and_then(|v| v.as_dispatch())
            .or_else(|| {
                get_prop(&app, "ActiveDocument")
                    .ok()
                    .and_then(|v| v.as_dispatch())
            });
        if let Some(active_doc) = sel_doc {
            let sel_name = get_prop(&active_doc, "Name")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            let sel_full = get_prop(&active_doc, "FullName")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            let target_name = get_prop(&doc, "Name")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            let target_full = get_prop(&doc, "FullName")
                .ok()
                .and_then(|v| v.as_string())
                .unwrap_or_default();
            let matches = (!target_full.is_empty() && sel_full.eq_ignore_ascii_case(&target_full))
                || (!target_name.is_empty() && sel_name.eq_ignore_ascii_case(&target_name));
            if !matches {
                return Ok(None);
            }
        }
        let raw_text = get_prop(&sel, "Text")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_default();
        let cleaned = clean_word_text(&raw_text);
        let page_number = get_indexed(
            &sel,
            "Information",
            vec![SafeVariant::from_i32(WD_ACTIVE_END_PAGE_NUMBER)],
        )
        .ok()
        .and_then(|v| v.as_i32())
        .filter(|p| *p > 0);

        Ok(Some(LiveWordSelectionInfo {
            is_empty: cleaned.is_empty(),
            text_preview: make_preview(&cleaned),
            page_number,
        }))
    }

    pub fn add_bookmark_at_selection(
        host_prog_id: &str,
        doc_name: &str,
        name: &str,
    ) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        ensure_doc_unprotected(&doc)?;
        let _ = call_method(&doc, "Activate", vec![]);
        let sel = get_prop(&app, "Selection")?
            .as_dispatch()
            .ok_or("Selection unavailable")?;
        let rng = get_prop(&sel, "Range")?
            .as_dispatch()
            .ok_or("Selection.Range unavailable")?;
        let bms = get_prop(&doc, "Bookmarks")?
            .as_dispatch()
            .ok_or("Bookmarks unavailable")?;
        let _sh = ShowHiddenGuard::enter(&bms);
        let _ = call_method(
            &bms,
            "Add",
            vec![
                SafeVariant::from_str(name),
                SafeVariant::from_dispatch(&rng),
            ],
        )?;
        Ok(())
    }

    pub fn edit_bookmark(
        host_prog_id: &str,
        doc_name: &str,
        old_name: &str,
        new_name: &str,
        new_text: Option<&str>,
        sync_refs: bool,
    ) -> Result<LiveWordEditResult, String> {
        let _guard = ComGuard::init();
        let (app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        ensure_doc_unprotected(&doc)?;
        let _screen_guard = WordScreenGuard::enter(&app);
        let bms = get_prop(&doc, "Bookmarks")?
            .as_dispatch()
            .ok_or("Bookmarks unavailable")?;
        let _sh = ShowHiddenGuard::enter(&bms);

        let bm = get_indexed(&bms, "Item", vec![SafeVariant::from_str(old_name)])?
            .as_dispatch()
            .ok_or_else(|| format!("Bookmark not found: {old_name}"))?;
        let rng = get_prop(&bm, "Range")?
            .as_dispatch()
            .ok_or("Bookmark.Range unavailable")?;

        let name_changed = old_name != new_name;
        let same_name_ignore_case = old_name.eq_ignore_ascii_case(new_name);
        if let Some(txt) = new_text {
            // Validate cross-structure safety & trim trailing cell-end marker before writing Range.Text;
            // Setting Range.Text deletes the old bookmark, so re-add on the same Range immediately!
            safe_write_bookmark_range_text(&rng, txt)?;
            let _ = call_method(
                &bms,
                "Add",
                vec![
                    SafeVariant::from_str(new_name),
                    SafeVariant::from_dispatch(&rng),
                ],
            )?;
            // Only remove `old_name` if it is a distinct bookmark (Word bookmark names are case-insensitive,
            // so calling Item(old_name).Delete() after a case-only rename would delete the newly created bookmark!).
            if name_changed && !same_name_ignore_case {
                if let Ok(old_still) =
                    get_indexed(&bms, "Item", vec![SafeVariant::from_str(old_name)])
                {
                    if let Some(old_disp) = old_still.as_dispatch() {
                        let _ = call_method(&old_disp, "Delete", vec![]);
                    }
                }
            }
        } else if name_changed {
            if same_name_ignore_case {
                // Case-only rename: delete old bookmark FIRST, then re-add on the saved Range with new casing.
                let _ = call_method(&bm, "Delete", vec![])?;
                let _ = call_method(
                    &bms,
                    "Add",
                    vec![
                        SafeVariant::from_str(new_name),
                        SafeVariant::from_dispatch(&rng),
                    ],
                )?;
            } else {
                let _ = call_method(
                    &bms,
                    "Add",
                    vec![
                        SafeVariant::from_str(new_name),
                        SafeVariant::from_dispatch(&rng),
                    ],
                )?;
                let _ = call_method(&bm, "Delete", vec![]);
            }
        }

        let stories = collect_all_story_ranges(&doc);
        let containers: Vec<IDispatch> = if stories.is_empty() {
            vec![doc.clone()]
        } else {
            stories
        };

        let mut updated_refs = 0usize;
        if name_changed && sync_refs {
            for container in &containers {
                if let Some(hls) = get_prop(container, "Hyperlinks")
                    .ok()
                    .and_then(|v| v.as_dispatch())
                {
                    let count = get_prop(&hls, "Count")
                        .ok()
                        .and_then(|v| v.as_i32())
                        .unwrap_or(0);
                    let mut cache = DispCache::new(&hls);
                    for i in 1..=count {
                        if let Some(hl) = cache
                            .get_indexed("Item", vec![SafeVariant::from_i32(i)])
                            .ok()
                            .and_then(|v| v.as_dispatch())
                        {
                            let sub = get_prop(&hl, "SubAddress")
                                .ok()
                                .and_then(|v| v.as_string())
                                .unwrap_or_default();
                            if sub.eq_ignore_ascii_case(old_name)
                                && sub != new_name
                                && put_prop(&hl, "SubAddress", SafeVariant::from_str(new_name))
                                    .is_ok()
                            {
                                updated_refs += 1;
                            }
                        }
                    }
                }

                if let Some(fields) = get_prop(container, "Fields")
                    .ok()
                    .and_then(|v| v.as_dispatch())
                {
                    let count = get_prop(&fields, "Count")
                        .ok()
                        .and_then(|v| v.as_i32())
                        .unwrap_or(0);
                    let mut cache = DispCache::new(&fields);
                    for i in 1..=count {
                        if let Some(fld) = cache
                            .get_indexed("Item", vec![SafeVariant::from_i32(i)])
                            .ok()
                            .and_then(|v| v.as_dispatch())
                        {
                            if let Some(code_rng) =
                                get_prop(&fld, "Code").ok().and_then(|v| v.as_dispatch())
                            {
                                let raw = get_prop(&code_rng, "Text")
                                    .ok()
                                    .and_then(|v| v.as_string())
                                    .unwrap_or_default();
                                if let Some(updated) =
                                    rewrite_word_field_bookmark(&raw, old_name, new_name)
                                {
                                    if updated != raw
                                        && put_prop(
                                            &code_rng,
                                            "Text",
                                            SafeVariant::from_str(&updated),
                                        )
                                        .is_ok()
                                    {
                                        updated_refs += 1;
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        if updated_refs > 0 || new_text.is_some() {
            for container in &containers {
                if let Some(fields) = get_prop(container, "Fields")
                    .ok()
                    .and_then(|v| v.as_dispatch())
                {
                    let _ = call_method(&fields, "Update", vec![]);
                }
            }
        }

        Ok(LiveWordEditResult { updated_refs })
    }

    pub fn delete_bookmarks(
        host_prog_id: &str,
        doc_name: &str,
        names: &[String],
    ) -> Result<usize, String> {
        let _guard = ComGuard::init();
        let (_app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        ensure_doc_unprotected(&doc)?;
        let bms = get_prop(&doc, "Bookmarks")?
            .as_dispatch()
            .ok_or("Bookmarks unavailable")?;
        let _sh = ShowHiddenGuard::enter(&bms);

        let mut deleted = 0usize;
        for name in names {
            if let Ok(bm_var) = get_indexed(&bms, "Item", vec![SafeVariant::from_str(name)]) {
                if let Some(bm) = bm_var.as_dispatch() {
                    if call_method(&bm, "Delete", vec![]).is_ok() {
                        deleted += 1;
                    }
                }
            }
        }
        Ok(deleted)
    }

    pub fn save_document(host_prog_id: &str, doc_name: &str) -> Result<(), String> {
        let _guard = ComGuard::init();
        let (_app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        let _ = call_method(&doc, "Save", vec![])?;
        Ok(())
    }

    struct WordScreenGuard {
        app: IDispatch,
        prev_screen: bool,
        prev_alerts: Option<i32>,
    }

    impl WordScreenGuard {
        fn enter(app: &IDispatch) -> Self {
            let prev_screen = get_prop(app, "ScreenUpdating")
                .ok()
                .and_then(|v| v.as_bool())
                .unwrap_or(true);
            let prev_alerts = get_prop(app, "DisplayAlerts").ok().and_then(|v| v.as_i32());
            let _ = put_prop(app, "ScreenUpdating", SafeVariant::from_bool(false));
            let _ = put_prop(app, "DisplayAlerts", SafeVariant::from_i32(WD_ALERTS_NONE));
            Self {
                app: app.clone(),
                prev_screen,
                prev_alerts,
            }
        }
    }

    impl Drop for WordScreenGuard {
        fn drop(&mut self) {
            if let Some(alerts) = self.prev_alerts {
                let _ = put_prop_restore(&self.app, "DisplayAlerts", SafeVariant::from_i32(alerts));
            }
            let _ = put_prop_restore(
                &self.app,
                "ScreenUpdating",
                SafeVariant::from_bool(self.prev_screen),
            );
        }
    }

    /// Wraps a batch Word operation in a single custom UndoRecord so the user can revert
    /// all bookmark fills with one Ctrl+Z (gracefully degrades on WPS builds without UndoRecord).
    struct WordUndoRecordGuard {
        undo_record: Option<IDispatch>,
    }

    impl WordUndoRecordGuard {
        fn enter(app: &IDispatch, label: &str) -> Self {
            let undo_record = get_prop(app, "UndoRecord")
                .ok()
                .and_then(|v| v.as_dispatch())
                .and_then(|ur| {
                    call_method(&ur, "StartCustomRecord", vec![SafeVariant::from_str(label)])
                        .ok()
                        .map(|_| ur)
                });
            Self { undo_record }
        }
    }

    impl Drop for WordUndoRecordGuard {
        fn drop(&mut self) {
            if let Some(ref ur) = self.undo_record {
                let _ = call_method(ur, "EndCustomRecord", vec![]);
            }
        }
    }

    /// Batch-fill multiple bookmarks in an open Word / WPS document while preserving each bookmark
    /// wrapper (`Range.Text = ...` + immediate `Bookmarks.Add`), blocking cross-structure ranges,
    /// wrapping in a single UndoRecord, and refreshing all story-range fields once.
    pub fn batch_fill_bookmarks(
        host_prog_id: &str,
        doc_name: &str,
        fills: &[LiveWordBookmarkFillInput],
    ) -> Result<LiveWordBatchFillResult, String> {
        let _guard = ComGuard::init();
        let (app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        ensure_doc_unprotected(&doc)?;
        let _screen_guard = WordScreenGuard::enter(&app);
        let _undo_guard = WordUndoRecordGuard::enter(&app, "Office·WPS 名称书签助手 - 批量填值");

        let bms = get_prop(&doc, "Bookmarks")?
            .as_dispatch()
            .ok_or("Bookmarks unavailable")?;
        let _sh = ShowHiddenGuard::enter(&bms);

        let mut filled_count = 0usize;
        let mut failed_count = 0usize;
        let mut results = Vec::with_capacity(fills.len());

        for item in fills {
            let bm_res = get_indexed(&bms, "Item", vec![SafeVariant::from_str(&item.name)])
                .and_then(|v| {
                    v.as_dispatch()
                        .ok_or_else(|| format!("Bookmark not found: {}", item.name))
                });
            let bm = match bm_res {
                Ok(b) => b,
                Err(err) => {
                    failed_count += 1;
                    results.push(LiveWordBatchFillItemResult {
                        name: item.name.clone(),
                        ok: false,
                        error: Some(err),
                    });
                    continue;
                }
            };
            let rng_res = get_prop(&bm, "Range").and_then(|v| {
                v.as_dispatch()
                    .ok_or_else(|| "Bookmark.Range unavailable".to_string())
            });
            let rng = match rng_res {
                Ok(r) => r,
                Err(err) => {
                    failed_count += 1;
                    results.push(LiveWordBatchFillItemResult {
                        name: item.name.clone(),
                        ok: false,
                        error: Some(err),
                    });
                    continue;
                }
            };
            if let Err(err) = safe_write_bookmark_range_text(&rng, &item.text) {
                failed_count += 1;
                results.push(LiveWordBatchFillItemResult {
                    name: item.name.clone(),
                    ok: false,
                    error: Some(err),
                });
                continue;
            }
            if let Err(err) = call_method(
                &bms,
                "Add",
                vec![
                    SafeVariant::from_str(&item.name),
                    SafeVariant::from_dispatch(&rng),
                ],
            ) {
                failed_count += 1;
                results.push(LiveWordBatchFillItemResult {
                    name: item.name.clone(),
                    ok: false,
                    error: Some(err),
                });
                continue;
            }
            filled_count += 1;
            results.push(LiveWordBatchFillItemResult {
                name: item.name.clone(),
                ok: true,
                error: None,
            });
        }

        let mut updated_fields = false;
        if filled_count > 0 {
            let stories = collect_all_story_ranges(&doc);
            let containers: Vec<IDispatch> = if stories.is_empty() {
                vec![doc.clone()]
            } else {
                stories
            };
            for container in &containers {
                if let Some(fields) = get_prop(container, "Fields")
                    .ok()
                    .and_then(|v| v.as_dispatch())
                {
                    if call_method(&fields, "Update", vec![]).is_ok() {
                        updated_fields = true;
                    }
                }
            }
        }

        Ok(LiveWordBatchFillResult {
            filled_count,
            failed_count,
            updated_fields,
            results,
        })
    }
}

#[cfg(windows)]
pub use win_word_com::{
    add_bookmark_at_selection, batch_fill_bookmarks, delete_bookmarks, edit_bookmark,
    get_document_snapshot, get_selection, goto_bookmark, goto_reference, list_open_documents,
    save_document,
};

#[cfg(not(windows))]
pub fn list_open_documents() -> Result<Vec<LiveWordDocInfo>, String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn get_document_snapshot(_h: &str, _d: &str) -> Result<LiveWordSnapshot, String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn goto_bookmark(_h: &str, _d: &str, _n: &str) -> Result<(), String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn goto_reference(_h: &str, _d: &str, _s: &str, _i: i32) -> Result<(), String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn get_selection(_h: &str, _d: &str) -> Result<Option<LiveWordSelectionInfo>, String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn add_bookmark_at_selection(_h: &str, _d: &str, _n: &str) -> Result<(), String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn edit_bookmark(
    _h: &str,
    _d: &str,
    _on: &str,
    _nn: &str,
    _nt: Option<&str>,
    _sr: bool,
) -> Result<LiveWordEditResult, String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn delete_bookmarks(_h: &str, _d: &str, _n: &[String]) -> Result<usize, String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn save_document(_h: &str, _d: &str) -> Result<(), String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}
#[cfg(not(windows))]
pub fn batch_fill_bookmarks(
    _h: &str,
    _d: &str,
    _f: &[LiveWordBookmarkFillInput],
) -> Result<LiveWordBatchFillResult, String> {
    Err("Live Word/WPS COM link is only available on Windows.".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_and_rewrites_word_field_codes() {
        let parsed = parse_word_field_bookmark(r#" REF 客户名称 \h "#).unwrap();
        assert_eq!(parsed.0, "ref");
        assert_eq!(parsed.1, "客户名称");
        assert_eq!((parsed.2, parsed.3), (4, 8));

        let hl = parse_word_field_bookmark(r#" HYPERLINK \l "Section_1" \o "Go" "#).unwrap();
        assert_eq!(hl.0, "hyperlinkField");
        assert_eq!(hl.1, "Section_1");

        let rewritten =
            rewrite_word_field_bookmark(r#" REF 客户名称 \h "#, "客户名称", "公司全称").unwrap();
        assert_eq!(rewritten, r#" REF 公司全称 \h "#);

        assert!(is_protected_bookmark("_Toc12345"));
        assert!(is_protected_bookmark("_Ref999"));
        assert!(is_junk_bookmark("_Hlk5544"));
        assert!(is_junk_bookmark("_GoBack"));
        assert!(is_junk_bookmark("OLE_LINK1"));
        assert!(!is_junk_bookmark("_Toc12345"));
    }

    #[test]
    fn matches_shared_word_field_golden_parity_fixture() {
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct ExpectedParse {
            source_type: String,
            target_name: String,
        }
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct ParseCase {
            instruction: String,
            expected: Option<ExpectedParse>,
        }
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct RewriteCase {
            instruction: String,
            old_name: String,
            new_name: String,
            expected: String,
        }
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct WordGoldenFixture {
            parse_cases: Vec<ParseCase>,
            rewrite_cases: Vec<RewriteCase>,
        }

        let raw = include_str!("../../tests/fixtures/word-field-parity.json");
        let fixture: WordGoldenFixture =
            serde_json::from_str(raw).expect("failed to parse word-field-parity.json");

        for c in &fixture.parse_cases {
            let actual = parse_word_field_bookmark(&c.instruction);
            match (&c.expected, actual) {
                (None, None) => {}
                (Some(exp), Some((st, target, _, _))) => {
                    assert_eq!(
                        st, exp.source_type,
                        "sourceType mismatch for {}",
                        c.instruction
                    );
                    assert_eq!(
                        target, exp.target_name,
                        "targetName mismatch for {}",
                        c.instruction
                    );
                }
                (exp, act) => panic!(
                    "parse mismatch for {}: expected {:?}, got {:?}",
                    c.instruction,
                    exp.as_ref().map(|e| (&e.source_type, &e.target_name)),
                    act
                ),
            }
        }

        for c in &fixture.rewrite_cases {
            let actual = rewrite_word_field_bookmark(&c.instruction, &c.old_name, &c.new_name)
                .unwrap_or_else(|| panic!("expected rewrite for {}", c.instruction));
            assert_eq!(actual, c.expected, "rewrite mismatch for {}", c.instruction);
        }
    }

    #[test]
    fn allows_single_paragraph_and_single_table_cell_with_marker_trimming() {
        let plain = BookmarkRangeMetrics {
            paragraphs_count: 1,
            bookmarks_count: 1,
            raw_text: "1,234.56万元".to_string(),
            ..Default::default()
        };
        assert_eq!(
            assess_bookmark_range_structure(&plain),
            BookmarkRangeSafety::Editable
        );

        // Single table cell containing only inner text (no cell-end marker)
        let single_cell_inner = BookmarkRangeMetrics {
            tables_count: 1,
            cells_count: 1,
            paragraphs_count: 1,
            bookmarks_count: 1,
            wraps_or_crosses_table_boundary: false,
            raw_text: "1,234.56".to_string(),
            ..Default::default()
        };
        assert_eq!(
            assess_bookmark_range_structure(&single_cell_inner),
            BookmarkRangeSafety::Editable
        );

        // Single table cell selection including trailing \r\x07 end-of-cell marker -> safely trimmed
        let single_cell_full = BookmarkRangeMetrics {
            tables_count: 1,
            cells_count: 1,
            paragraphs_count: 1,
            bookmarks_count: 1,
            wraps_or_crosses_table_boundary: false,
            raw_text: "1,234.56\r\u{0007}".to_string(),
            ..Default::default()
        };
        assert_eq!(
            assess_bookmark_range_structure(&single_cell_full),
            BookmarkRangeSafety::EditableTrimEndChars(2)
        );
    }

    #[test]
    fn blocks_cross_table_multi_cell_multi_paragraph_and_nested_bookmarks() {
        // Spans 2 cells in a table -> must block (would delete table cells!)
        let multi_cell = BookmarkRangeMetrics {
            tables_count: 1,
            cells_count: 2,
            paragraphs_count: 1,
            bookmarks_count: 1,
            raw_text: "A\r\u{0007}B\r\u{0007}".to_string(),
            ..Default::default()
        };
        assert!(matches!(
            assess_bookmark_range_structure(&multi_cell),
            BookmarkRangeSafety::BlockedCrossStructure(_)
        ));

        // Wraps an entire 1x1 table or crosses outside table boundary -> must block
        let wraps_table = BookmarkRangeMetrics {
            tables_count: 1,
            cells_count: 1,
            paragraphs_count: 1,
            bookmarks_count: 1,
            wraps_or_crosses_table_boundary: true,
            raw_text: "Title\rCell\r\u{0007}".to_string(),
            ..Default::default()
        };
        assert!(matches!(
            assess_bookmark_range_structure(&wraps_table),
            BookmarkRangeSafety::BlockedCrossStructure(_)
        ));

        // Multi-paragraph bookmark -> must block
        let multi_para = BookmarkRangeMetrics {
            paragraphs_count: 2,
            bookmarks_count: 1,
            raw_text: "Line 1\rLine 2".to_string(),
            ..Default::default()
        };
        assert!(matches!(
            assess_bookmark_range_structure(&multi_para),
            BookmarkRangeSafety::BlockedCrossStructure(_)
        ));

        // Contains embedded Word field -> must block
        let with_field = BookmarkRangeMetrics {
            paragraphs_count: 1,
            fields_count: 1,
            bookmarks_count: 1,
            raw_text: "REF Total".to_string(),
            ..Default::default()
        };
        assert!(matches!(
            assess_bookmark_range_structure(&with_field),
            BookmarkRangeSafety::BlockedCrossStructure(_)
        ));

        // Contains nested inner bookmark -> must block
        let nested_bm = BookmarkRangeMetrics {
            paragraphs_count: 1,
            bookmarks_count: 2,
            raw_text: "Outer Inner".to_string(),
            ..Default::default()
        };
        assert!(matches!(
            assess_bookmark_range_structure(&nested_bm),
            BookmarkRangeSafety::BlockedCrossStructure(_)
        ));

        // Contains inline image/shape -> must block
        let with_img = BookmarkRangeMetrics {
            paragraphs_count: 1,
            inline_shapes_count: 1,
            bookmarks_count: 1,
            raw_text: "/".to_string(),
            ..Default::default()
        };
        assert!(matches!(
            assess_bookmark_range_structure(&with_img),
            BookmarkRangeSafety::BlockedCrossStructure(_)
        ));
    }

    #[test]
    fn blocks_word_writes_when_document_is_protected() {
        assert!(check_word_write_preflight(None).is_ok());
        assert!(check_word_write_preflight(Some(-1)).is_ok()); // wdNoProtection
        assert!(check_word_write_preflight(Some(0)).is_err()); // wdAllowOnlyRevisions
        assert!(check_word_write_preflight(Some(3)).is_err()); // wdAllowOnlyReading
    }

    #[cfg(windows)]
    #[test]
    #[ignore]
    fn wps_writer_live_e2e_smoke_test() {
        let test_path =
            std::env::var("SNM_SMOKE_DOCX").expect("Set SNM_SMOKE_DOCX to a temporary .docx path");
        let docs = list_open_documents().expect("list_open_documents failed");
        println!("Open Word/WPS docs: {:?}", docs);
        let doc = docs
            .iter()
            .find(|d| {
                d.full_name.eq_ignore_ascii_case(&test_path)
                    || test_path.to_lowercase().ends_with(&d.name.to_lowercase())
            })
            .expect("Smoke test .docx not found in running WPS Writer");

        let snap = get_document_snapshot(&doc.host_prog_id, &doc.name)
            .expect("get_document_snapshot failed");
        println!(
            "Bookmarks: {:?}, refs: {:?}",
            snap.bookmarks, snap.references_by_name
        );
        assert!(snap.bookmarks.iter().any(|b| b.name == "ClientName"));
        assert!(snap
            .bookmarks
            .iter()
            .any(|b| b.name == "_Hlk9988" && b.is_junk));

        let sel = get_selection(&doc.host_prog_id, &doc.name).expect("get_selection failed");
        println!("Selection: {:?}", sel);

        let edit = edit_bookmark(
            &doc.host_prog_id,
            &doc.name,
            "ClientName",
            "CompanyName",
            Some("新填报股份有限公司"),
            true,
        )
        .expect("edit_bookmark failed");
        println!("Edit bookmark result: {:?}", edit);

        let deleted = delete_bookmarks(&doc.host_prog_id, &doc.name, &["_Hlk9988".to_string()])
            .expect("delete_bookmarks failed");
        assert_eq!(deleted, 1);

        let snap_after = get_document_snapshot(&doc.host_prog_id, &doc.name)
            .expect("snapshot after edit failed");
        let updated = snap_after
            .bookmarks
            .iter()
            .find(|b| b.name == "CompanyName")
            .expect("CompanyName missing after rename+fill");
        assert!(updated.full_text.contains("新填报股份有限公司"));
        assert!(!snap_after.bookmarks.iter().any(|b| b.name == "_Hlk9988"));
        println!("WPS Writer 12.1 live COM smoke test PASSED completely!");
    }
}
