mod live_com;
mod live_word;

use serde::Serialize;
use std::io::Read;
use std::path::Path;
use walkdir::WalkDir;

use live_com::{
    LiveEditResult, LiveInlineDeleteResult, LiveReferenceScanResult, LiveSelectionInfo,
    LiveWorkbookInfo, LiveWorkbookSnapshot,
};
use live_word::{
    LiveWordDocInfo, LiveWordEditResult, LiveWordSelectionInfo, LiveWordSnapshot,
};

const SUPPORTED_EXTS: &[&str] = &[
    "xlsx", "xlsm", "xltx", "xltm", "xls", "xlsb", "docx", "docm", "dotx", "dotm", "doc",
];

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct SharedReadResult {
    bytes: Vec<u8>,
    is_open_in_app: bool,
}

fn is_supported_spreadsheet(path: &Path) -> bool {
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

/// Read a file using full Windows sharing flags (READ | WRITE | DELETE) so even workbooks
/// currently open in Microsoft Excel or WPS Spreadsheets can be read cleanly without os error 32.
#[tauri::command]
fn read_file_shared(file_path: String) -> Result<SharedReadResult, String> {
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
    let mut bytes = Vec::new();
    file.read_to_end(&mut bytes)
        .map_err(|e| format!("Failed to read bytes from {file_path}: {e}"))?;

    // Heuristic 1: check Office/WPS lock file (~$filename) in same folder
    let mut is_open_in_app = false;
    if let (Some(parent), Some(fname)) = (path.parent(), path.file_name().and_then(|s| s.to_str())) {
        let lock_file = parent.join(format!("~${fname}"));
        if lock_file.exists() {
            is_open_in_app = true;
        }
    }

    // Heuristic 2: check if write-exclusive open fails (locked by Excel/WPS)
    #[cfg(windows)]
    if !is_open_in_app {
        use std::os::windows::fs::OpenOptionsExt;
        let lock_probe = std::fs::OpenOptions::new()
            .read(true)
            .write(true)
            .share_mode(0)
            .open(path);
        if lock_probe.is_err() {
            is_open_in_app = true;
        }
    }

    Ok(SharedReadResult {
        bytes,
        is_open_in_app,
    })
}

#[tauri::command]
fn scan_folder_spreadsheets(folder_path: String) -> Result<Vec<String>, String> {
    let root = Path::new(&folder_path);
    if !root.is_dir() {
        return Err(format!("Not a directory: {folder_path}"));
    }

    let mut results = Vec::new();
    for entry in WalkDir::new(root).follow_links(false).into_iter().flatten() {
        let p = entry.path();
        if is_supported_spreadsheet(p) {
            if let Some(s) = p.to_str() {
                results.push(s.to_string());
            }
        }
    }
    results.sort();
    Ok(results)
}

#[tauri::command]
fn expand_dropped_paths(paths: Vec<String>) -> Result<Vec<String>, String> {
    let mut results = Vec::new();
    for raw in paths {
        let p = Path::new(&raw);
        if p.is_dir() {
            for entry in WalkDir::new(p).follow_links(false).into_iter().flatten() {
                let child = entry.path();
                if is_supported_spreadsheet(child) {
                    if let Some(s) = child.to_str() {
                        results.push(s.to_string());
                    }
                }
            }
        } else if is_supported_spreadsheet(p) {
            results.push(raw);
        }
    }
    results.sort();
    results.dedup();
    Ok(results)
}

#[tauri::command]
fn live_list_workbooks() -> Result<Vec<LiveWorkbookInfo>, String> {
    live_com::list_open_workbooks()
}

#[tauri::command]
fn live_get_snapshot(
    host_prog_id: String,
    workbook_name: String,
) -> Result<LiveWorkbookSnapshot, String> {
    live_com::get_workbook_snapshot(&host_prog_id, &workbook_name)
}

#[tauri::command]
fn live_scan_references(
    host_prog_id: String,
    workbook_name: String,
) -> Result<LiveReferenceScanResult, String> {
    live_com::scan_references(&host_prog_id, &workbook_name)
}

#[tauri::command]
fn live_goto_name(
    host_prog_id: String,
    workbook_name: String,
    full_name: String,
) -> Result<(), String> {
    live_com::goto_name(&host_prog_id, &workbook_name, &full_name)
}

#[tauri::command]
fn live_goto_cell(
    host_prog_id: String,
    workbook_name: String,
    sheet_name: String,
    address: String,
) -> Result<(), String> {
    live_com::goto_cell(&host_prog_id, &workbook_name, &sheet_name, &address)
}

#[tauri::command]
fn live_set_names_visible(
    host_prog_id: String,
    workbook_name: String,
    full_names: Vec<String>,
    visible: bool,
) -> Result<usize, String> {
    live_com::set_names_visible(&host_prog_id, &workbook_name, &full_names, visible)
}

#[tauri::command]
fn live_delete_names(
    host_prog_id: String,
    workbook_name: String,
    full_names: Vec<String>,
) -> Result<usize, String> {
    live_com::delete_names(&host_prog_id, &workbook_name, &full_names)
}

#[tauri::command]
fn live_add_name(
    host_prog_id: String,
    workbook_name: String,
    name: String,
    refers_to: String,
    scope_sheet: Option<String>,
    hidden: bool,
    comment: String,
) -> Result<(), String> {
    live_com::add_name(
        &host_prog_id,
        &workbook_name,
        &name,
        &refers_to,
        scope_sheet.as_deref(),
        hidden,
        &comment,
    )
}

// Mirrors the JS invoke payload one-to-one; a struct would add ceremony without benefit.
#[allow(clippy::too_many_arguments)]
#[tauri::command]
fn live_edit_name(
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
}

#[tauri::command]
fn live_get_selection(
    host_prog_id: String,
    workbook_name: String,
) -> Result<Option<LiveSelectionInfo>, String> {
    live_com::get_selection(&host_prog_id, &workbook_name)
}

#[tauri::command]
fn live_inline_delete_names(
    host_prog_id: String,
    workbook_name: String,
    full_names: Vec<String>,
) -> Result<LiveInlineDeleteResult, String> {
    live_com::inline_delete_names(&host_prog_id, &workbook_name, &full_names)
}

#[tauri::command]
fn live_save_workbook(host_prog_id: String, workbook_name: String) -> Result<(), String> {
    live_com::save_workbook(&host_prog_id, &workbook_name)
}

#[tauri::command]
fn word_list_documents() -> Result<Vec<LiveWordDocInfo>, String> {
    live_word::list_open_documents()
}

#[tauri::command]
fn word_get_snapshot(host_prog_id: String, doc_name: String) -> Result<LiveWordSnapshot, String> {
    live_word::get_document_snapshot(&host_prog_id, &doc_name)
}

#[tauri::command]
fn word_goto_bookmark(
    host_prog_id: String,
    doc_name: String,
    name: String,
) -> Result<(), String> {
    live_word::goto_bookmark(&host_prog_id, &doc_name, &name)
}

#[tauri::command]
fn word_goto_reference(
    host_prog_id: String,
    doc_name: String,
    source_type: String,
    collection_index: i32,
) -> Result<(), String> {
    live_word::goto_reference(&host_prog_id, &doc_name, &source_type, collection_index)
}

#[tauri::command]
fn word_get_selection(
    host_prog_id: String,
    doc_name: String,
) -> Result<Option<LiveWordSelectionInfo>, String> {
    live_word::get_selection(&host_prog_id, &doc_name)
}

#[tauri::command]
fn word_add_bookmark_at_selection(
    host_prog_id: String,
    doc_name: String,
    name: String,
) -> Result<(), String> {
    live_word::add_bookmark_at_selection(&host_prog_id, &doc_name, &name)
}

#[tauri::command]
fn word_edit_bookmark(
    host_prog_id: String,
    doc_name: String,
    old_name: String,
    new_name: String,
    new_text: Option<String>,
    sync_refs: bool,
) -> Result<LiveWordEditResult, String> {
    live_word::edit_bookmark(
        &host_prog_id,
        &doc_name,
        &old_name,
        &new_name,
        new_text.as_deref(),
        sync_refs,
    )
}

#[tauri::command]
fn word_delete_bookmarks(
    host_prog_id: String,
    doc_name: String,
    names: Vec<String>,
) -> Result<usize, String> {
    live_word::delete_bookmarks(&host_prog_id, &doc_name, &names)
}

#[tauri::command]
fn word_save_document(host_prog_id: String, doc_name: String) -> Result<(), String> {
    live_word::save_document(&host_prog_id, &doc_name)
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .plugin(tauri_plugin_opener::init())
        .invoke_handler(tauri::generate_handler![
            read_file_shared,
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
            word_list_documents,
            word_get_snapshot,
            word_goto_bookmark,
            word_goto_reference,
            word_get_selection,
            word_add_bookmark_at_selection,
            word_edit_bookmark,
            word_delete_bookmarks,
            word_save_document
        ])
        .run(tauri::generate_context!())
        .expect("error while running Sheet Name Manager");
}
