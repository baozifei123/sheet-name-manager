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
        } else {
            let start = i;
            while i < len && !bytes[i].is_ascii_whitespace() {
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

#[cfg(windows)]
mod win_word_com {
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
    use windows::Win32::System::Ole::{GetActiveObject, DISPID_PROPERTYPUT};
    use windows::Win32::System::Variant::{
        VariantClear, VARIANT, VT_BOOL, VT_BSTR, VT_DISPATCH, VT_EMPTY, VT_I4, VT_R8,
    };

    const LOCALE_USER_DEFAULT: u32 = 0x0400;
    const WD_ACTIVE_END_PAGE_NUMBER: i32 = 3;

    const CANDIDATE_PROG_IDS: &[(&str, &str)] = &[
        ("Word.Application", "Word / WPS Writer"),
        ("KWPS.Application", "WPS Writer"),
        ("WPS.Application", "WPS Writer"),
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
        fn from_dispatch(d: &IDispatch) -> Self {
            Self(VARIANT::from(d.clone()))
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
                .map_err(|e| format!("Word COM GetIDsOfNames({name}) failed: {e}"))?;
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

        invoke_res.map_err(|e| format!("Word COM Invoke({name}) failed: {e}"))?;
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

    fn collect_all_open_documents() -> Vec<(String, IDispatch, IDispatch)> {
        let mut out = Vec::new();
        let mut seen = std::collections::HashSet::<String>::new();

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
            let count = get_prop(&docs, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=count {
                let Ok(doc_var) = get_indexed(&docs, "Item", vec![SafeVariant::from_i32(i)]) else {
                    continue;
                };
                let Some(doc) = doc_var.as_dispatch() else {
                    continue;
                };
                let name = get_prop(&doc, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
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

        // Also scan ROT for multi-instance Word/WPS documents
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
                            let is_system_template = lower.ends_with("\\normal.dotm")
                                || lower.ends_with("\\normal.dot")
                                || lower.ends_with("\\normalemail.dotm")
                                || lower.contains("\\~$");
                            let looks_like_doc = !is_system_template
                                && (lower.ends_with(".docx")
                                    || lower.ends_with(".docm")
                                    || lower.ends_with(".doc")
                                    || lower.ends_with(".dotx")
                                    || lower.ends_with(".dotm")
                                    || lower.ends_with(".wps"));
                            if looks_like_doc {
                                if let Ok(unk) = rot.GetObject(&moniker) {
                                    if let Ok(doc) = windows::core::Interface::cast::<IDispatch>(&unk) {
                                        if let Some(app) =
                                            get_prop(&doc, "Application").ok().and_then(|v| v.as_dispatch())
                                        {
                                            let name = get_prop(&doc, "Name")
                                                .ok()
                                                .and_then(|v| v.as_string())
                                                .unwrap_or_default();
                                            let full = get_prop(&doc, "FullName")
                                                .ok()
                                                .and_then(|v| v.as_string())
                                                .unwrap_or_else(|| display_name.clone());
                                            let dedup = format!(
                                                "{}|{}",
                                                full.to_lowercase(),
                                                name.to_lowercase()
                                            );
                                            if !name.is_empty() && seen.insert(dedup) {
                                                out.push((format!("ROT:{full}"), app, doc));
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

    fn find_document(app: &IDispatch, doc_name: &str) -> Result<IDispatch, String> {
        let docs = get_prop(app, "Documents")?
            .as_dispatch()
            .ok_or("Documents collection unavailable")?;
        let count = get_prop(&docs, "Count")?.as_i32().unwrap_or(0);
        for i in 1..=count {
            if let Ok(doc_var) = get_indexed(&docs, "Item", vec![SafeVariant::from_i32(i)]) {
                if let Some(doc) = doc_var.as_dispatch() {
                    let name = get_prop(&doc, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                    let full = get_prop(&doc, "FullName").ok().and_then(|v| v.as_string()).unwrap_or_default();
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
            let name = get_prop(&doc, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
            let full = get_prop(&doc, "FullName").ok().and_then(|v| v.as_string()).unwrap_or_default();
            if name.eq_ignore_ascii_case(doc_name) || full.eq_ignore_ascii_case(doc_name) {
                return Ok((app, doc));
            }
        }
        Err(format!("Document is no longer open in Word/WPS: {doc_name}"))
    }

    fn read_doc_info(app: &IDispatch, doc: &IDispatch, host_prog_id: &str) -> Option<LiveWordDocInfo> {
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
                let f = get_prop(&ad, "FullName").ok().and_then(|v| v.as_string()).unwrap_or_else(|| n.clone());
                Some(format!("{}|{}", f.to_lowercase(), n.to_lowercase()))
            });

        let name = get_prop(doc, "Name").ok()?.as_string()?;
        let full_name = get_prop(doc, "FullName")
            .ok()
            .and_then(|v| v.as_string())
            .unwrap_or_else(|| name.clone());
        let saved = get_prop(doc, "Saved").ok().and_then(|v| v.as_bool()).unwrap_or(true);
        let read_only = get_prop(doc, "ReadOnly").ok().and_then(|v| v.as_bool()).unwrap_or(false);

        let bookmark_count = get_prop(doc, "Bookmarks")
            .ok()
            .and_then(|v| v.as_dispatch())
            .map(|bms| {
                let _sh = ShowHiddenGuard::enter(&bms);
                get_prop(&bms, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0).max(0) as usize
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

        if let Some(bms) = get_prop(&doc, "Bookmarks").ok().and_then(|v| v.as_dispatch()) {
            let _sh = ShowHiddenGuard::enter(&bms);
            let count = get_prop(&bms, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=count {
                let Some(bm) = get_indexed(&bms, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let name = get_prop(&bm, "Name").ok().and_then(|v| v.as_string()).unwrap_or_default();
                if name.is_empty() {
                    continue;
                }
                let is_empty = get_prop(&bm, "Empty").ok().and_then(|v| v.as_bool()).unwrap_or(false);
                let (full_text, page_number) = if let Some(rng) =
                    get_prop(&bm, "Range").ok().and_then(|v| v.as_dispatch())
                {
                    let raw = get_prop(&rng, "Text").ok().and_then(|v| v.as_string()).unwrap_or_default();
                    let page = get_indexed(
                        &rng,
                        "Information",
                        vec![SafeVariant::from_i32(WD_ACTIVE_END_PAGE_NUMBER)],
                    )
                    .ok()
                    .and_then(|v| v.as_i32())
                    .filter(|p| *p > 0);
                    (clean_word_text(&raw), page)
                } else {
                    (String::new(), None)
                };

                let text_preview = make_preview(&full_text);
                by_lower_name.insert(name.to_lowercase(), name.clone());
                references_by_name.insert(name.clone(), Vec::new());

                bookmarks.push(LiveWordBookmarkItem {
                    is_hidden: name.starts_with('_'),
                    is_protected: is_protected_bookmark(&name),
                    is_junk: is_junk_bookmark(&name),
                    name,
                    text_preview,
                    full_text,
                    page_number,
                    is_empty,
                });
            }
        }

        let mut dangling_references = Vec::new();

        // 1. Scan Document.Hyperlinks for internal bookmark anchors (SubAddress)
        if let Some(hls) = get_prop(&doc, "Hyperlinks").ok().and_then(|v| v.as_dispatch()) {
            let count = get_prop(&hls, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=count {
                let Some(hl) = get_indexed(&hls, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let sub = get_prop(&hl, "SubAddress").ok().and_then(|v| v.as_string()).unwrap_or_default();
                let addr = get_prop(&hl, "Address").ok().and_then(|v| v.as_string()).unwrap_or_default();
                if sub.is_empty() || !addr.is_empty() {
                    continue;
                }
                let page_number = get_prop(&hl, "Range")
                    .ok()
                    .and_then(|v| v.as_dispatch())
                    .and_then(|rng| {
                        get_indexed(
                            &rng,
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
                    collection_index: i,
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

        // 2. Scan Document.Fields for REF / PAGEREF / NOTEREF / HYPERLINK \l
        if let Some(fields) = get_prop(&doc, "Fields").ok().and_then(|v| v.as_dispatch()) {
            let count = get_prop(&fields, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
            for i in 1..=count {
                let Some(fld) = get_indexed(&fields, "Item", vec![SafeVariant::from_i32(i)])
                    .ok()
                    .and_then(|v| v.as_dispatch())
                else {
                    continue;
                };
                let Some(code_rng) = get_prop(&fld, "Code").ok().and_then(|v| v.as_dispatch()) else {
                    continue;
                };
                let raw_code = get_prop(&code_rng, "Text").ok().and_then(|v| v.as_string()).unwrap_or_default();
                let Some((source_type, target_name, match_start, match_end)) =
                    parse_word_field_bookmark(&raw_code)
                else {
                    continue;
                };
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
                    collection_index: i,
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
            get_prop(&app, "ActiveWindow").ok().and_then(|v| v.as_dispatch()),
            get_prop(&bm, "Range").ok().and_then(|v| v.as_dispatch()),
        ) {
            let _ = call_method(
                &win,
                "ScrollIntoView",
                vec![SafeVariant::from_dispatch(&rng), SafeVariant::from_bool(true)],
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

        let rng = if source_type == "hyperlink" {
            let hls = get_prop(&doc, "Hyperlinks")?.as_dispatch().ok_or("Hyperlinks unavailable")?;
            let hl = get_indexed(&hls, "Item", vec![SafeVariant::from_i32(collection_index)])?
                .as_dispatch()
                .ok_or("Hyperlink item not found")?;
            get_prop(&hl, "Range")?.as_dispatch().ok_or("Hyperlink Range unavailable")?
        } else {
            let fields = get_prop(&doc, "Fields")?.as_dispatch().ok_or("Fields unavailable")?;
            let fld = get_indexed(&fields, "Item", vec![SafeVariant::from_i32(collection_index)])?
                .as_dispatch()
                .ok_or("Field item not found")?;
            get_prop(&fld, "Result")
                .or_else(|_| get_prop(&fld, "Code"))?
                .as_dispatch()
                .ok_or("Field Range unavailable")?
        };

        let _ = call_method(&rng, "Select", vec![]);
        if let Some(win) = get_prop(&app, "ActiveWindow").ok().and_then(|v| v.as_dispatch()) {
            let _ = call_method(
                &win,
                "ScrollIntoView",
                vec![SafeVariant::from_dispatch(&rng), SafeVariant::from_bool(true)],
            );
        }
        Ok(())
    }

    pub fn get_selection(
        host_prog_id: &str,
        doc_name: &str,
    ) -> Result<Option<LiveWordSelectionInfo>, String> {
        let _guard = ComGuard::init();
        let (app, _doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
        let Some(sel) = get_prop(&app, "Selection").ok().and_then(|v| v.as_dispatch()) else {
            return Ok(None);
        };
        let raw_text = get_prop(&sel, "Text").ok().and_then(|v| v.as_string()).unwrap_or_default();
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
            vec![SafeVariant::from_str(name), SafeVariant::from_dispatch(&rng)],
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
        let (_app, doc) = resolve_app_and_doc(host_prog_id, doc_name)?;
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
        if let Some(txt) = new_text {
            // Setting Range.Text in Word/WPS deletes the old bookmark; re-add on the same Range immediately!
            put_prop(&rng, "Text", SafeVariant::from_str(txt))?;
            let _ = call_method(
                &bms,
                "Add",
                vec![SafeVariant::from_str(new_name), SafeVariant::from_dispatch(&rng)],
            )?;
            if name_changed {
                if let Ok(old_still) = get_indexed(&bms, "Item", vec![SafeVariant::from_str(old_name)]) {
                    if let Some(old_disp) = old_still.as_dispatch() {
                        let _ = call_method(&old_disp, "Delete", vec![]);
                    }
                }
            }
        } else if name_changed {
            let _ = call_method(
                &bms,
                "Add",
                vec![SafeVariant::from_str(new_name), SafeVariant::from_dispatch(&rng)],
            )?;
            let _ = call_method(&bm, "Delete", vec![]);
        }

        let mut updated_refs = 0usize;
        if name_changed && sync_refs {
            if let Some(hls) = get_prop(&doc, "Hyperlinks").ok().and_then(|v| v.as_dispatch()) {
                let count = get_prop(&hls, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                for i in 1..=count {
                    if let Some(hl) = get_indexed(&hls, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    {
                        let sub = get_prop(&hl, "SubAddress").ok().and_then(|v| v.as_string()).unwrap_or_default();
                        if sub.eq_ignore_ascii_case(old_name)
                            && put_prop(&hl, "SubAddress", SafeVariant::from_str(new_name)).is_ok()
                        {
                            updated_refs += 1;
                        }
                    }
                }
            }

            if let Some(fields) = get_prop(&doc, "Fields").ok().and_then(|v| v.as_dispatch()) {
                let count = get_prop(&fields, "Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                for i in 1..=count {
                    if let Some(fld) = get_indexed(&fields, "Item", vec![SafeVariant::from_i32(i)])
                        .ok()
                        .and_then(|v| v.as_dispatch())
                    {
                        if let Some(code_rng) = get_prop(&fld, "Code").ok().and_then(|v| v.as_dispatch()) {
                            let raw = get_prop(&code_rng, "Text").ok().and_then(|v| v.as_string()).unwrap_or_default();
                            if let Some(updated) = rewrite_word_field_bookmark(&raw, old_name, new_name) {
                                if put_prop(&code_rng, "Text", SafeVariant::from_str(&updated)).is_ok() {
                                    updated_refs += 1;
                                }
                            }
                        }
                    }
                }
            }
        }

        if updated_refs > 0 || new_text.is_some() {
            if let Some(fields) = get_prop(&doc, "Fields").ok().and_then(|v| v.as_dispatch()) {
                let _ = call_method(&fields, "Update", vec![]);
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
}

#[cfg(windows)]
pub use win_word_com::{
    add_bookmark_at_selection, delete_bookmarks, edit_bookmark, get_document_snapshot,
    get_selection, goto_bookmark, goto_reference, list_open_documents, save_document,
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

        let rewritten = rewrite_word_field_bookmark(r#" REF 客户名称 \h "#, "客户名称", "公司全称").unwrap();
        assert_eq!(rewritten, r#" REF 公司全称 \h "#);

        assert!(is_protected_bookmark("_Toc12345"));
        assert!(is_protected_bookmark("_Ref999"));
        assert!(is_junk_bookmark("_Hlk5544"));
        assert!(is_junk_bookmark("_GoBack"));
        assert!(is_junk_bookmark("OLE_LINK1"));
        assert!(!is_junk_bookmark("_Toc12345"));
    }

    #[cfg(windows)]
    #[test]
    #[ignore]
    fn wps_writer_live_e2e_smoke_test() {
        let test_path = std::env::var("SNM_SMOKE_DOCX")
            .expect("Set SNM_SMOKE_DOCX to a temporary .docx path");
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
        println!("Bookmarks: {:?}, refs: {:?}", snap.bookmarks, snap.references_by_name);
        assert!(snap.bookmarks.iter().any(|b| b.name == "ClientName"));
        assert!(snap.bookmarks.iter().any(|b| b.name == "_Hlk9988" && b.is_junk));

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
