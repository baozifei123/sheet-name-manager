#[cfg(windows)]
mod com_util;
mod com_worker;
mod live_com;
mod live_word;

use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};
use walkdir::WalkDir;

use live_com::{
    LiveEditResult, LiveInlineDeleteResult, LiveReferenceScanResult, LiveSelectionInfo,
    LiveWorkbookInfo, LiveWorkbookNameValuesResult, LiveWorkbookSnapshot,
};
use live_word::{
    LiveWordBatchFillResult, LiveWordBookmarkFillInput, LiveWordDocInfo, LiveWordEditResult,
    LiveWordSelectionInfo, LiveWordSnapshot,
};

const SUPPORTED_EXTS: &[&str] = &[
    "xlsx", "xlsm", "xltx", "xltm", "xls", "xlsb", "docx", "docm", "dotx", "dotm", "doc",
];

pub(crate) fn is_supported_office_file(path: &Path) -> bool {
    if !path.is_file() {
        return false;
    }
    let Some(file_name) = path.file_name().and_then(|n| n.to_str()) else {
        return false;
    };
    if file_name.starts_with("~$") {
        return false;
    }
    let Some(ext) = path.extension().and_then(|e| e.to_str()) else {
        return false;
    };
    let lower = ext.to_ascii_lowercase();
    SUPPORTED_EXTS.iter().any(|e| *e == lower)
}

/// Build candidate Office / WPS lock-file names in the same folder.
/// Excel/WPS use `~$<filename>`, whereas Word replaces the first 2 characters with `~$`
/// for basenames >= 7 chars (or first 1 char for 6-char basenames).
pub(crate) fn office_lock_file_candidates(file_name: &str) -> Vec<String> {
    let mut out = vec![format!("~${file_name}")];
    if let Some((stem, _ext)) = file_name.rsplit_once('.') {
        let stem_chars: Vec<char> = stem.chars().collect();
        let all_chars: Vec<char> = file_name.chars().collect();
        if stem_chars.len() >= 7 && all_chars.len() > 2 {
            let tail: String = all_chars[2..].iter().collect();
            out.push(format!("~${tail}"));
        } else if stem_chars.len() == 6 && all_chars.len() > 1 {
            let tail: String = all_chars[1..].iter().collect();
            out.push(format!("~${tail}"));
        }
    }
    out
}

/// Detect whether `path` is currently locked/open in Excel, Word, or WPS without
/// falsely flagging read-only files (`ERROR_ACCESS_DENIED`).
pub(crate) fn probe_file_lock_impl(path: &Path) -> bool {
    // Heuristic 1: check Office/WPS lock file (~$...) in same folder
    if let (Some(parent), Some(fname)) = (path.parent(), path.file_name().and_then(|s| s.to_str()))
    {
        for candidate in office_lock_file_candidates(fname) {
            if parent.join(candidate).exists() {
                return true;
            }
        }
    }

    // Heuristic 2: Windows exclusive-share probe — only treat ERROR_SHARING_VIOLATION (32)
    // or ERROR_LOCK_VIOLATION (33) as "open in app", NOT ERROR_ACCESS_DENIED (5) for read-only files.
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        let lock_probe = std::fs::OpenOptions::new()
            .read(true)
            .share_mode(0)
            .open(path);
        if let Err(err) = lock_probe {
            if matches!(err.raw_os_error(), Some(32 | 33)) {
                return true;
            }
        }
    }

    false
}

/// Read a file using full Windows sharing flags (READ | WRITE | DELETE) and return raw binary bytes
/// via `tauri::ipc::Response` (avoiding ~3.5x JSON array serialization overhead) off the UI thread.
#[tauri::command]
async fn read_file_shared_bytes(file_path: String) -> Result<tauri::ipc::Response, String> {
    let bytes = tauri::async_runtime::spawn_blocking(move || -> Result<Vec<u8>, String> {
        let path = Path::new(&file_path);

        let mut opts = std::fs::OpenOptions::new();
        opts.read(true);

        #[cfg(windows)]
        {
            use std::os::windows::fs::OpenOptionsExt;
            // FILE_SHARE_READ (1) | FILE_SHARE_WRITE (2) | FILE_SHARE_DELETE (4)
            opts.share_mode(0x7);
        }

        let mut file = opts
            .open(path)
            .map_err(|e| format!("Failed to read file {file_path}: {e}"))?;
        let mut buf = Vec::new();
        file.read_to_end(&mut buf)
            .map_err(|e| format!("Failed to read bytes from {file_path}: {e}"))?;
        Ok(buf)
    })
    .await
    .map_err(|e| format!("Failed to join read task: {e}"))??;

    Ok(tauri::ipc::Response::new(bytes))
}

#[tauri::command]
async fn probe_file_lock(file_path: String) -> Result<bool, String> {
    tauri::async_runtime::spawn_blocking(move || probe_file_lock_impl(Path::new(&file_path)))
        .await
        .map_err(|e| format!("Failed to join lock probe task: {e}"))
}

pub(crate) fn percent_decode_utf8(input: &str) -> Result<String, String> {
    let bytes = input.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            let hex = std::str::from_utf8(&bytes[i + 1..i + 3])
                .map_err(|_| "Invalid percent-encoded header".to_string())?;
            let val = u8::from_str_radix(hex, 16)
                .map_err(|_| format!("Invalid hex escape %{hex} in header"))?;
            out.push(val);
            i += 3;
        } else {
            out.push(bytes[i]);
            i += 1;
        }
    }
    String::from_utf8(out).map_err(|e| format!("Header UTF-8 decode failed: {e}"))
}

/// Atomically write `bytes` to `target_path` by writing & flushing a sibling `.tmp` file first,
/// optionally backing up an existing target to `<filename>.bak`, and atomically renaming into place.
pub(crate) fn write_file_atomic_impl(
    target_path: &Path,
    bytes: &[u8],
    create_backup: bool,
) -> Result<(), String> {
    let parent = target_path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    std::fs::create_dir_all(parent)
        .map_err(|e| format!("Failed to create parent directory: {e}"))?;

    let fname = target_path
        .file_name()
        .and_then(|n| n.to_str())
        .unwrap_or("output");
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let pid = std::process::id();
    let tmp_path = parent.join(format!(".{fname}.{pid}.{nanos}.snm.tmp"));

    let write_res = (|| -> Result<(), String> {
        let mut f = std::fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&tmp_path)
            .map_err(|e| format!("Failed to create temp file: {e}"))?;
        f.write_all(bytes)
            .map_err(|e| format!("Failed to write temp file: {e}"))?;
        f.sync_all()
            .map_err(|e| format!("Failed to flush temp file: {e}"))?;
        Ok(())
    })();

    if let Err(err) = write_res {
        let _ = std::fs::remove_file(&tmp_path);
        return Err(err);
    }

    if create_backup && target_path.exists() {
        let mut bak_os = target_path.as_os_str().to_os_string();
        bak_os.push(".bak");
        let bak_path = PathBuf::from(bak_os);
        if let Err(e) = std::fs::copy(target_path, &bak_path) {
            let _ = std::fs::remove_file(&tmp_path);
            return Err(format!("Failed to create backup file: {e}"));
        }
    }

    if let Err(e) = std::fs::rename(&tmp_path, target_path) {
        let _ = std::fs::remove_file(&tmp_path);
        return Err(format!("Failed to replace target file atomically: {e}"));
    }

    Ok(())
}

#[tauri::command]
fn write_file_atomic(request: tauri::ipc::Request<'_>) -> Result<(), String> {
    let encoded_path = request
        .headers()
        .get("x-file-path")
        .and_then(|v| v.to_str().ok())
        .ok_or_else(|| "Missing x-file-path header".to_string())?;
    let file_path = percent_decode_utf8(encoded_path)?;
    let create_backup = request
        .headers()
        .get("x-create-backup")
        .and_then(|v| v.to_str().ok())
        .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
        .unwrap_or(false);

    let bytes: &[u8] = match request.body() {
        tauri::ipc::InvokeBody::Raw(raw) => raw.as_slice(),
        tauri::ipc::InvokeBody::Json(_) => {
            return Err("write_file_atomic expects a raw binary IPC body".to_string())
        }
    };

    write_file_atomic_impl(Path::new(&file_path), bytes, create_backup)
}

pub(crate) fn resolve_unique_path_impl(dir: &Path, file_name: &str) -> PathBuf {
    let first = dir.join(file_name);
    if !first.exists() {
        return first;
    }
    let (stem, ext_with_dot) = match file_name.rsplit_once('.') {
        Some((s, e)) if !s.is_empty() => (s, format!(".{e}")),
        _ => (file_name, String::new()),
    };
    for n in 2..=9999 {
        let candidate = dir.join(format!("{stem} ({n}){ext_with_dot}"));
        if !candidate.exists() {
            return candidate;
        }
    }
    dir.join(format!(
        "{stem}_{}{ext_with_dot}",
        SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0)
    ))
}

#[tauri::command]
fn resolve_unique_path(dir_path: String, file_name: String) -> Result<String, String> {
    let resolved = resolve_unique_path_impl(Path::new(&dir_path), &file_name);
    resolved
        .to_str()
        .map(|s| s.to_string())
        .ok_or_else(|| "Resolved path is not valid UTF-8".to_string())
}

#[tauri::command]
async fn scan_folder_spreadsheets(folder_path: String) -> Result<Vec<String>, String> {
    tauri::async_runtime::spawn_blocking(move || {
        let root = Path::new(&folder_path);
        if !root.is_dir() {
            return Err(format!("Not a directory: {folder_path}"));
        }

        let mut results = Vec::new();
        for entry in WalkDir::new(root).follow_links(false).into_iter().flatten() {
            let p = entry.path();
            if is_supported_office_file(p) {
                if let Some(s) = p.to_str() {
                    results.push(s.to_string());
                }
            }
        }
        results.sort();
        Ok(results)
    })
    .await
    .map_err(|e| format!("Folder scan task failed: {e}"))?
}

#[tauri::command]
async fn expand_dropped_paths(paths: Vec<String>) -> Result<Vec<String>, String> {
    tauri::async_runtime::spawn_blocking(move || {
        let mut results = Vec::new();
        for raw in paths {
            let p = Path::new(&raw);
            if p.is_dir() {
                for entry in WalkDir::new(p).follow_links(false).into_iter().flatten() {
                    let child = entry.path();
                    if is_supported_office_file(child) {
                        if let Some(s) = child.to_str() {
                            results.push(s.to_string());
                        }
                    }
                }
            } else if is_supported_office_file(p) {
                results.push(raw);
            }
        }
        results.sort();
        results.dedup();
        Ok(results)
    })
    .await
    .map_err(|e| format!("Expand dropped paths task failed: {e}"))?
}

#[tauri::command]
async fn live_list_workbooks() -> Result<Vec<LiveWorkbookInfo>, String> {
    com_worker::run_on_sta(live_com::list_open_workbooks).await
}

#[tauri::command]
async fn live_get_snapshot(
    host_prog_id: String,
    workbook_name: String,
) -> Result<LiveWorkbookSnapshot, String> {
    com_worker::run_on_sta(move || live_com::get_workbook_snapshot(&host_prog_id, &workbook_name))
        .await
}

#[tauri::command]
async fn live_scan_references(
    host_prog_id: String,
    workbook_name: String,
) -> Result<LiveReferenceScanResult, String> {
    com_worker::run_on_sta(move || live_com::scan_references(&host_prog_id, &workbook_name)).await
}

#[tauri::command]
async fn live_goto_name(
    host_prog_id: String,
    workbook_name: String,
    full_name: String,
) -> Result<(), String> {
    com_worker::run_on_sta(move || live_com::goto_name(&host_prog_id, &workbook_name, &full_name))
        .await
}

#[tauri::command]
async fn live_goto_cell(
    host_prog_id: String,
    workbook_name: String,
    sheet_name: String,
    address: String,
) -> Result<(), String> {
    com_worker::run_on_sta(move || {
        live_com::goto_cell(&host_prog_id, &workbook_name, &sheet_name, &address)
    })
    .await
}

#[tauri::command]
async fn live_set_names_visible(
    host_prog_id: String,
    workbook_name: String,
    full_names: Vec<String>,
    visible: bool,
) -> Result<usize, String> {
    com_worker::run_on_sta(move || {
        live_com::set_names_visible(&host_prog_id, &workbook_name, &full_names, visible)
    })
    .await
}

#[tauri::command]
async fn live_delete_names(
    host_prog_id: String,
    workbook_name: String,
    full_names: Vec<String>,
) -> Result<usize, String> {
    com_worker::run_on_sta(move || {
        live_com::delete_names(&host_prog_id, &workbook_name, &full_names)
    })
    .await
}

#[tauri::command]
async fn live_add_name(
    host_prog_id: String,
    workbook_name: String,
    name: String,
    refers_to: String,
    scope_sheet: Option<String>,
    hidden: bool,
    comment: String,
) -> Result<(), String> {
    com_worker::run_on_sta(move || {
        live_com::add_name(
            &host_prog_id,
            &workbook_name,
            &name,
            &refers_to,
            scope_sheet.as_deref(),
            hidden,
            &comment,
        )
    })
    .await
}

// Mirrors the JS invoke payload one-to-one; a struct would add ceremony without benefit.
#[allow(clippy::too_many_arguments)]
#[tauri::command]
async fn live_edit_name(
    host_prog_id: String,
    workbook_name: String,
    old_full_name: String,
    new_short_name: String,
    new_refers_to: String,
    new_scope_sheet: Option<String>,
    hidden: bool,
    comment: String,
    sync_formulas: bool,
) -> Result<LiveEditResult, String> {
    com_worker::run_on_sta(move || {
        live_com::edit_name(
            &host_prog_id,
            &workbook_name,
            &old_full_name,
            &new_short_name,
            &new_refers_to,
            new_scope_sheet.as_deref(),
            hidden,
            &comment,
            sync_formulas,
        )
    })
    .await
}

#[tauri::command]
async fn live_get_selection(
    host_prog_id: String,
    workbook_name: String,
) -> Result<Option<LiveSelectionInfo>, String> {
    com_worker::run_on_sta(move || live_com::get_selection(&host_prog_id, &workbook_name)).await
}

#[tauri::command]
async fn live_inline_delete_names(
    host_prog_id: String,
    workbook_name: String,
    full_names: Vec<String>,
) -> Result<LiveInlineDeleteResult, String> {
    com_worker::run_on_sta(move || {
        live_com::inline_delete_names(&host_prog_id, &workbook_name, &full_names)
    })
    .await
}

#[tauri::command]
async fn live_save_workbook(host_prog_id: String, workbook_name: String) -> Result<(), String> {
    com_worker::run_on_sta(move || live_com::save_workbook(&host_prog_id, &workbook_name)).await
}

#[tauri::command]
async fn live_read_name_values(
    host_prog_id: String,
    workbook_name: String,
) -> Result<LiveWorkbookNameValuesResult, String> {
    com_worker::run_on_sta(move || live_com::read_name_values(&host_prog_id, &workbook_name)).await
}

#[tauri::command]
async fn word_list_documents() -> Result<Vec<LiveWordDocInfo>, String> {
    com_worker::run_on_sta(live_word::list_open_documents).await
}

#[tauri::command]
async fn word_get_snapshot(
    host_prog_id: String,
    doc_name: String,
) -> Result<LiveWordSnapshot, String> {
    com_worker::run_on_sta(move || live_word::get_document_snapshot(&host_prog_id, &doc_name)).await
}

#[tauri::command]
async fn word_goto_bookmark(
    host_prog_id: String,
    doc_name: String,
    name: String,
) -> Result<(), String> {
    com_worker::run_on_sta(move || live_word::goto_bookmark(&host_prog_id, &doc_name, &name)).await
}

#[tauri::command]
async fn word_goto_reference(
    host_prog_id: String,
    doc_name: String,
    source_type: String,
    collection_index: i32,
) -> Result<(), String> {
    com_worker::run_on_sta(move || {
        live_word::goto_reference(&host_prog_id, &doc_name, &source_type, collection_index)
    })
    .await
}

#[tauri::command]
async fn word_get_selection(
    host_prog_id: String,
    doc_name: String,
) -> Result<Option<LiveWordSelectionInfo>, String> {
    com_worker::run_on_sta(move || live_word::get_selection(&host_prog_id, &doc_name)).await
}

#[tauri::command]
async fn word_add_bookmark_at_selection(
    host_prog_id: String,
    doc_name: String,
    name: String,
) -> Result<(), String> {
    com_worker::run_on_sta(move || {
        live_word::add_bookmark_at_selection(&host_prog_id, &doc_name, &name)
    })
    .await
}

#[tauri::command]
async fn word_edit_bookmark(
    host_prog_id: String,
    doc_name: String,
    old_name: String,
    new_name: String,
    new_text: Option<String>,
    sync_refs: bool,
) -> Result<LiveWordEditResult, String> {
    com_worker::run_on_sta(move || {
        live_word::edit_bookmark(
            &host_prog_id,
            &doc_name,
            &old_name,
            &new_name,
            new_text.as_deref(),
            sync_refs,
        )
    })
    .await
}

#[tauri::command]
async fn word_delete_bookmarks(
    host_prog_id: String,
    doc_name: String,
    names: Vec<String>,
) -> Result<usize, String> {
    com_worker::run_on_sta(move || live_word::delete_bookmarks(&host_prog_id, &doc_name, &names))
        .await
}

#[tauri::command]
async fn word_save_document(host_prog_id: String, doc_name: String) -> Result<(), String> {
    com_worker::run_on_sta(move || live_word::save_document(&host_prog_id, &doc_name)).await
}

#[tauri::command]
async fn word_batch_fill_bookmarks(
    host_prog_id: String,
    doc_name: String,
    fills: Vec<LiveWordBookmarkFillInput>,
) -> Result<LiveWordBatchFillResult, String> {
    com_worker::run_on_sta(move || {
        live_word::batch_fill_bookmarks(&host_prog_id, &doc_name, &fills)
    })
    .await
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .plugin(tauri_plugin_opener::init())
        .invoke_handler(tauri::generate_handler![
            read_file_shared_bytes,
            probe_file_lock,
            write_file_atomic,
            resolve_unique_path,
            scan_folder_spreadsheets,
            expand_dropped_paths,
            live_list_workbooks,
            live_get_snapshot,
            live_scan_references,
            live_goto_name,
            live_goto_cell,
            live_set_names_visible,
            live_delete_names,
            live_add_name,
            live_edit_name,
            live_get_selection,
            live_inline_delete_names,
            live_save_workbook,
            live_read_name_values,
            word_list_documents,
            word_get_snapshot,
            word_goto_bookmark,
            word_goto_reference,
            word_get_selection,
            word_add_bookmark_at_selection,
            word_edit_bookmark,
            word_delete_bookmarks,
            word_save_document,
            word_batch_fill_bookmarks
        ])
        .run(tauri::generate_context!())
        .expect("error while running Sheet Name Manager");
}

#[cfg(test)]
mod tests {
    use super::*;

    fn make_temp_dir(label: &str) -> PathBuf {
        let nanos = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_nanos())
            .unwrap_or(0);
        let dir =
            std::env::temp_dir().join(format!("snm_test_{label}_{}_{nanos}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("create temp dir");
        dir
    }

    #[test]
    fn percent_decodes_utf8_paths_with_chinese_and_spaces() {
        let decoded =
            percent_decode_utf8("C%3A%5C%E5%AE%A1%E8%AE%A1%202026%5C%E5%BA%95%E7%A8%BF.xlsx")
                .expect("decode failed");
        assert_eq!(decoded, r"C:\审计 2026\底稿.xlsx");
    }

    #[test]
    fn generates_excel_and_word_lock_file_candidates() {
        let short = office_lock_file_candidates("a.docx");
        assert_eq!(short, vec!["~$a.docx"]);

        let six = office_lock_file_candidates("123456.docx");
        assert!(six.contains(&"~$123456.docx".to_string()));
        assert!(six.contains(&"~$23456.docx".to_string()));

        let long_cn = office_lock_file_candidates("2026年度审计报告.docx");
        assert!(long_cn.contains(&"~$2026年度审计报告.docx".to_string()));
        assert!(long_cn.contains(&"~$26年度审计报告.docx".to_string()));
    }

    #[test]
    fn atomic_write_creates_backup_and_resolves_unique_paths() {
        let dir = make_temp_dir("atomic");
        let target = dir.join("report.xlsx");
        write_file_atomic_impl(&target, b"v1-bytes", true).expect("initial write");
        assert_eq!(std::fs::read(&target).unwrap(), b"v1-bytes");
        assert!(!dir.join("report.xlsx.bak").exists());

        // Overwrite with backup enabled
        write_file_atomic_impl(&target, b"v2-bytes", true).expect("overwrite with backup");
        assert_eq!(std::fs::read(&target).unwrap(), b"v2-bytes");
        assert_eq!(
            std::fs::read(dir.join("report.xlsx.bak")).unwrap(),
            b"v1-bytes"
        );

        // Collision avoidance in batch output dir
        let unique = resolve_unique_path_impl(&dir, "report.xlsx");
        assert_eq!(
            unique.file_name().unwrap().to_str().unwrap(),
            "report (2).xlsx"
        );

        // Supported office file filter ignores ~$ temp files
        let lock_file = dir.join("~$report.xlsx");
        std::fs::write(&lock_file, b"lock").unwrap();
        assert!(is_supported_office_file(&target));
        assert!(!is_supported_office_file(&lock_file));

        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn read_only_file_is_not_falsely_flagged_as_open_in_app() {
        let dir = make_temp_dir("readonly");
        let target = dir.join("readonly_audit.xlsx");
        std::fs::write(&target, b"content").unwrap();
        let mut perms = std::fs::metadata(&target).unwrap().permissions();
        perms.set_readonly(true);
        std::fs::set_permissions(&target, perms).unwrap();

        assert!(
            !probe_file_lock_impl(&target),
            "read-only file must not be falsely flagged as open in Excel/WPS"
        );

        let mut rw = std::fs::metadata(&target).unwrap().permissions();
        #[allow(clippy::permissions_set_readonly_false)]
        rw.set_readonly(false);
        let _ = std::fs::set_permissions(&target, rw);
        let _ = std::fs::remove_dir_all(&dir);
    }
}
