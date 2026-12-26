import { invoke } from '@tauri-apps/api/core';
import { getCurrentWindow } from '@tauri-apps/api/window';
import { open, save } from '@tauri-apps/plugin-dialog';
import { openPath, openUrl } from '@tauri-apps/plugin-opener';
import { zipSync } from 'fflate';
import type { WorkbookNameValuesResult } from '../core';

export interface LoadedFile {
  fileName: string;
  filePath?: string;
  bytes: Uint8Array;
  isOpenInApp?: boolean;
}

export interface LiveWorkbookInfo {
  hostProgId: string;
  hostLabel: string;
  name: string;
  fullName: string;
  saved: boolean;
  readOnly: boolean;
  isActive: boolean;
  sheetCount: number;
  nameCount: number;
}

export interface LiveNameItem {
  fullName: string;
  shortName: string;
  scopeSheet: string | null;
  refersTo: string;
  hidden: boolean;
  comment: string;
  isBuiltIn: boolean;
}

export interface LiveWorkbookSnapshot {
  workbook: LiveWorkbookInfo;
  sheets: string[];
  names: LiveNameItem[];
}

export interface LiveReferenceItem {
  sourceType: 'cell' | 'definedName' | 'dataValidation' | 'indirect';
  sheetName: string | null;
  location: string;
  formula: string;
  matchStart: number;
  matchEnd: number;
}

export interface LiveReferenceScanResult {
  referencesByName: Record<string, LiveReferenceItem[]>;
  scannedFormulaCells: number;
}

export interface LiveEditResult {
  updatedFormulas: number;
  skippedArrayFormulas: number;
  skippedProtectedCells?: number;
  failedFormulaCells?: number;
}

export interface LiveSelectionInfo {
  sheetName: string;
  address: string;
  refersTo: string;
}

export interface LiveInlineDeleteResult {
  deletedCount: number;
  updatedFormulas: number;
  skippedArrayFormulas: number;
  skippedProtectedCells?: number;
  retainedNames?: string[];
}

const SPREADSHEET_EXTS = ['xlsx', 'xlsm', 'xltx', 'xltm'];
const DOCUMENT_EXTS = ['docx', 'docm', 'dotx', 'dotm'];

export const ALL_SUPPORTED_EXTS = [...SPREADSHEET_EXTS, ...DOCUMENT_EXTS];

export type FileKind = 'spreadsheet' | 'document';

export function getFileKind(name: string): FileKind | null {
  const lower = name.toLowerCase();
  if (SPREADSHEET_EXTS.some((ext) => lower.endsWith(`.${ext}`))) return 'spreadsheet';
  if (DOCUMENT_EXTS.some((ext) => lower.endsWith(`.${ext}`))) return 'document';
  return null;
}

export function isTauriRuntime(): boolean {
  return typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;
}

export function isSupportedSpreadsheetName(name: string): boolean {
  const lower = name.toLowerCase();
  if (lower.startsWith('~$')) return false;
  return ALL_SUPPORTED_EXTS.some((ext) => lower.endsWith(`.${ext}`));
}

export function extractFileName(fullPath: string): string {
  const normalized = fullPath.replace(/\\/g, '/');
  const idx = normalized.lastIndexOf('/');
  return idx >= 0 ? normalized.slice(idx + 1) : normalized;
}

export function extractParentDir(fullPath: string): string {
  const idx = Math.max(fullPath.lastIndexOf('\\'), fullPath.lastIndexOf('/'));
  return idx >= 0 ? fullPath.slice(0, idx) : '';
}

export function joinPath(dir: string, fileName: string): string {
  if (!dir) return fileName;
  const sep = dir.includes('\\') ? '\\' : '/';
  return dir.endsWith('\\') || dir.endsWith('/') ? `${dir}${fileName}` : `${dir}${sep}${fileName}`;
}

/**
 * Read a local file with full Windows sharing flags (bypasses Excel/WPS write lock)
 * over raw binary IPC (`tauri::ipc::Response`) to avoid JSON array inflation.
 */
export async function readLocalFileShared(filePath: string): Promise<LoadedFile> {
  const [buffer, isOpenInApp] = await Promise.all([
    invoke<ArrayBuffer>('read_file_shared_bytes', { filePath }),
    invoke<boolean>('probe_file_lock', { filePath }).catch(() => false),
  ]);
  return {
    fileName: extractFileName(filePath),
    filePath,
    bytes: new Uint8Array(buffer),
    isOpenInApp,
  };
}

/**
 * Atomically write binary bytes to disk via sibling temp-file + rename,
 * optionally creating a `<filename>.bak` backup before overwriting an existing file.
 */
export async function writeFileAtomic(
  targetPath: string,
  bytes: Uint8Array,
  createBackup = false,
): Promise<void> {
  await invoke<void>('write_file_atomic', bytes, {
    headers: {
      'x-file-path': encodeURIComponent(targetPath),
      'x-create-backup': createBackup ? '1' : '0',
    },
  });
}

/**
 * Pick one or multiple spreadsheet files using native Tauri dialog or HTML file picker fallback.
 */
export async function pickSpreadsheetFiles(multiple: boolean): Promise<LoadedFile[]> {
  if (isTauriRuntime()) {
    const selected = await open({
      multiple,
      directory: false,
      filters: [
        {
          name: 'Office 文档与表格 / Office Documents & Spreadsheets',
          extensions: [...ALL_SUPPORTED_EXTS, 'xls', 'xlsb', 'doc'],
        },
      ],
    });
    if (!selected) return [];
    const paths = Array.isArray(selected) ? selected : [selected];
    const results: LoadedFile[] = [];
    for (const p of paths) {
      results.push(await readLocalFileShared(p));
    }
    return results;
  }

  return new Promise<LoadedFile[]>((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.multiple = multiple;
    input.accept = '.xlsx,.xlsm,.xltx,.xltm,.xls,.xlsb,.docx,.docm,.dotx,.dotm,.doc';
    let settled = false;
    const finish = (val: LoadedFile[]) => {
      if (settled) return;
      settled = true;
      resolve(val);
    };
    input.addEventListener('cancel', () => finish([]));
    input.onchange = async () => {
      const files = Array.from(input.files ?? []);
      const loaded: LoadedFile[] = [];
      for (const f of files) {
        const buf = await f.arrayBuffer();
        loaded.push({
          fileName: f.name,
          bytes: new Uint8Array(buf),
        });
      }
      finish(loaded);
    };
    input.click();
  });
}

/**
 * Pick a directory and recursively collect all supported OOXML spreadsheet files.
 */
export async function pickSpreadsheetFolder(): Promise<LoadedFile[]> {
  if (isTauriRuntime()) {
    const dir = await open({
      directory: true,
      multiple: false,
    });
    if (!dir || typeof dir !== 'string') return [];
    const paths = await invoke<string[]>('scan_folder_spreadsheets', { folderPath: dir });
    const loaded: LoadedFile[] = [];
    for (const p of paths) {
      loaded.push(await readLocalFileShared(p));
    }
    return loaded;
  }

  return new Promise<LoadedFile[]>((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.multiple = true;
    input.setAttribute('webkitdirectory', '');
    let settled = false;
    const finish = (val: LoadedFile[]) => {
      if (settled) return;
      settled = true;
      resolve(val);
    };
    input.addEventListener('cancel', () => finish([]));
    input.onchange = async () => {
      const files = Array.from(input.files ?? []).filter((f) => isSupportedSpreadsheetName(f.name));
      const loaded: LoadedFile[] = [];
      for (const f of files) {
        const buf = await f.arrayBuffer();
        loaded.push({
          fileName: f.name,
          filePath: (f as File & { webkitRelativePath?: string }).webkitRelativePath || undefined,
          bytes: new Uint8Array(buf),
        });
      }
      finish(loaded);
    };
    input.click();
  });
}

/**
 * Load files from native filesystem paths (e.g. Tauri window drag-and-drop).
 */
export async function loadNativePaths(paths: string[]): Promise<LoadedFile[]> {
  if (!isTauriRuntime()) return [];
  const expandedPaths = await invoke<string[]>('expand_dropped_paths', { paths });
  const loaded: LoadedFile[] = [];
  for (const p of expandedPaths) {
    loaded.push(await readLocalFileShared(p));
  }
  return loaded;
}

/**
 * Save binary Office bytes (spreadsheet or document) to a new file.
 * Returns saved file path/name or null if user cancelled.
 */
export async function saveOfficeBytes(
  bytes: Uint8Array,
  suggestedFileName: string,
  originalPath?: string,
  options?: { document?: boolean; createBackupOnOverwrite?: boolean },
): Promise<string | null> {
  if (isTauriRuntime()) {
    const defaultPath = originalPath
      ? joinPath(extractParentDir(originalPath), suggestedFileName)
      : suggestedFileName;
    const ext = suggestedFileName.split('.').pop() ?? 'xlsx';
    const targetPath = await save({
      defaultPath,
      filters: [
        {
          name: options?.document ? 'Word / WPS Document' : 'Excel / WPS Spreadsheet',
          extensions: [ext],
        },
      ],
    });
    if (!targetPath) return null;
    const isInPlaceOverwrite =
      Boolean(originalPath) &&
      targetPath.replace(/\\/g, '/').toLowerCase() ===
        originalPath!.replace(/\\/g, '/').toLowerCase();
    const shouldBackup = isInPlaceOverwrite && (options?.createBackupOnOverwrite ?? true);
    await writeFileAtomic(targetPath, bytes, shouldBackup);
    return targetPath;
  }

  triggerBrowserDownload(
    new Blob([new Uint8Array(bytes)], {
      type: options?.document
        ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }),
    suggestedFileName,
  );
  return suggestedFileName;
}

/**
 * Save binary workbook bytes to a new file (Save As dialog in Tauri; download in Web).
 */
export async function saveWorkbookBytes(
  bytes: Uint8Array,
  suggestedFileName: string,
  originalPath?: string,
): Promise<string | null> {
  return saveOfficeBytes(bytes, suggestedFileName, originalPath, { document: false });
}

/**
 * Save text file (CSV / JSON / Markdown).
 */
export async function saveTextFile(
  content: string,
  suggestedFileName: string,
  filterName: string,
  extension: string,
): Promise<string | null> {
  const bytes = new TextEncoder().encode(content);
  if (isTauriRuntime()) {
    const targetPath = await save({
      defaultPath: suggestedFileName,
      filters: [{ name: filterName, extensions: [extension] }],
    });
    if (!targetPath) return null;
    await writeFileAtomic(targetPath, bytes, false);
    return targetPath;
  }

  triggerBrowserDownload(new Blob([bytes], { type: 'text/plain;charset=utf-8' }), suggestedFileName);
  return suggestedFileName;
}

/**
 * Save multiple cleaned workbooks + report either into a chosen native folder (Tauri)
 * or as a single ZIP bundle (Web).
 */
export async function saveBatchOutputs(
  entries: Array<{ fileName: string; bytes: Uint8Array }>,
): Promise<string | null> {
  if (entries.length === 0) return null;

  if (isTauriRuntime()) {
    const targetDir = await open({
      directory: true,
      multiple: false,
    });
    if (!targetDir || typeof targetDir !== 'string') return null;

    for (const entry of entries) {
      const uniquePath = await invoke<string>('resolve_unique_path', {
        dirPath: targetDir,
        fileName: entry.fileName,
      });
      await writeFileAtomic(uniquePath, entry.bytes, false);
    }
    return targetDir;
  }

  const zipEntries: Record<string, Uint8Array> = {};
  const usedNames = new Map<string, number>();
  for (const entry of entries) {
    let name = entry.fileName;
    const count = usedNames.get(name.toLowerCase()) ?? 0;
    if (count > 0) {
      const dot = name.lastIndexOf('.');
      name =
        dot > 0
          ? `${name.slice(0, dot)}_${count + 1}${name.slice(dot)}`
          : `${name}_${count + 1}`;
    }
    usedNames.set(entry.fileName.toLowerCase(), count + 1);
    zipEntries[name] = entry.bytes;
  }
  const archive = zipSync(zipEntries, { level: 6 });
  const zipName = `sheet-name-manager-cleaned-${new Date().toISOString().slice(0, 10)}.zip`;
  triggerBrowserDownload(new Blob([new Uint8Array(archive)], { type: 'application/zip' }), zipName);
  return zipName;
}

/**
 * Open a local file path using the OS default spreadsheet application (Excel / WPS).
 */
export async function openInSystemApp(filePath: string): Promise<void> {
  if (!isTauriRuntime()) return;
  await openPath(filePath);
}

/**
 * Open an external https:// URL in the system default browser.
 */
export async function openExternalUrl(url: string): Promise<void> {
  if (!url.startsWith('https://')) return;
  if (isTauriRuntime()) {
    await openUrl(url);
  } else if (typeof window !== 'undefined') {
    window.open(url, '_blank', 'noopener,noreferrer');
  }
}

/**
 * Toggle always-on-top floating window mode (Desktop only).
 */
export async function setWindowAlwaysOnTop(alwaysOnTop: boolean): Promise<void> {
  if (!isTauriRuntime()) return;
  await getCurrentWindow().setAlwaysOnTop(alwaysOnTop);
}

// ── Live Excel / WPS COM Bridge APIs ──────────────────────────────────────────

export async function liveListWorkbooks(): Promise<LiveWorkbookInfo[]> {
  if (!isTauriRuntime()) return [];
  return invoke<LiveWorkbookInfo[]>('live_list_workbooks');
}

export async function liveGetSnapshot(
  hostProgId: string,
  workbookName: string,
): Promise<LiveWorkbookSnapshot> {
  return invoke<LiveWorkbookSnapshot>('live_get_snapshot', {
    hostProgId,
    workbookName,
  });
}

export async function liveScanReferences(
  hostProgId: string,
  workbookName: string,
): Promise<LiveReferenceScanResult> {
  return invoke<LiveReferenceScanResult>('live_scan_references', {
    hostProgId,
    workbookName,
  });
}

export async function liveGotoName(
  hostProgId: string,
  workbookName: string,
  fullName: string,
): Promise<void> {
  return invoke<void>('live_goto_name', {
    hostProgId,
    workbookName,
    fullName,
  });
}

export async function liveGotoCell(
  hostProgId: string,
  workbookName: string,
  sheetName: string,
  address: string,
): Promise<void> {
  return invoke<void>('live_goto_cell', {
    hostProgId,
    workbookName,
    sheetName,
    address,
  });
}

export async function liveSetNamesVisible(
  hostProgId: string,
  workbookName: string,
  fullNames: string[],
  visible: boolean,
): Promise<number> {
  return invoke<number>('live_set_names_visible', {
    hostProgId,
    workbookName,
    fullNames,
    visible,
  });
}

export async function liveDeleteNames(
  hostProgId: string,
  workbookName: string,
  fullNames: string[],
): Promise<number> {
  return invoke<number>('live_delete_names', {
    hostProgId,
    workbookName,
    fullNames,
  });
}

export async function liveAddName(params: {
  hostProgId: string;
  workbookName: string;
  name: string;
  refersTo: string;
  scopeSheet: string | null;
  hidden: boolean;
  comment: string;
}): Promise<void> {
  return invoke<void>('live_add_name', params);
}

export async function liveEditName(params: {
  hostProgId: string;
  workbookName: string;
  oldFullName: string;
  newShortName: string;
  newRefersTo: string;
  newScopeSheet: string | null;
  hidden: boolean;
  comment: string;
  syncFormulas: boolean;
}): Promise<LiveEditResult> {
  return invoke<LiveEditResult>('live_edit_name', params);
}

export async function liveGetSelection(
  hostProgId: string,
  workbookName: string,
): Promise<LiveSelectionInfo | null> {
  return invoke<LiveSelectionInfo | null>('live_get_selection', {
    hostProgId,
    workbookName,
  });
}

export async function liveInlineDeleteNames(
  hostProgId: string,
  workbookName: string,
  fullNames: string[],
): Promise<LiveInlineDeleteResult> {
  return invoke<LiveInlineDeleteResult>('live_inline_delete_names', {
    hostProgId,
    workbookName,
    fullNames,
  });
}

export async function liveSaveWorkbook(hostProgId: string, workbookName: string): Promise<void> {
  return invoke<void>('live_save_workbook', { hostProgId, workbookName });
}

// ── Live Word / WPS Writer COM Bridge APIs ──────────────────────────────────

export interface LiveWordDocInfo {
  hostProgId: string;
  hostLabel: string;
  name: string;
  fullName: string;
  saved: boolean;
  readOnly: boolean;
  isActive: boolean;
  bookmarkCount: number;
}

export interface LiveWordBookmarkItem {
  name: string;
  textPreview: string;
  fullText: string;
  pageNumber: number | null;
  isEmpty: boolean;
  isHidden: boolean;
  isProtected: boolean;
  isJunk: boolean;
  isCrossStructure: boolean;
  structureWarning?: string | null;
}

export interface LiveWordRefItem {
  sourceType: 'hyperlink' | 'ref' | 'pageref' | 'noteref' | 'hyperlinkField';
  collectionIndex: number;
  targetName: string;
  instruction: string;
  pageNumber: number | null;
  matchStart: number;
  matchEnd: number;
}

export interface LiveWordSnapshot {
  document: LiveWordDocInfo;
  bookmarks: LiveWordBookmarkItem[];
  referencesByName: Record<string, LiveWordRefItem[]>;
  danglingReferences: LiveWordRefItem[];
}

export interface LiveWordSelectionInfo {
  textPreview: string;
  isEmpty: boolean;
  pageNumber: number | null;
}

export interface LiveWordEditResult {
  updatedRefs: number;
}

export async function wordListDocuments(): Promise<LiveWordDocInfo[]> {
  if (!isTauriRuntime()) return [];
  return invoke<LiveWordDocInfo[]>('word_list_documents');
}

export async function wordGetSnapshot(
  hostProgId: string,
  docName: string,
): Promise<LiveWordSnapshot> {
  return invoke<LiveWordSnapshot>('word_get_snapshot', { hostProgId, docName });
}

export async function wordGotoBookmark(
  hostProgId: string,
  docName: string,
  name: string,
): Promise<void> {
  return invoke<void>('word_goto_bookmark', { hostProgId, docName, name });
}

export async function wordGotoReference(
  hostProgId: string,
  docName: string,
  sourceType: string,
  collectionIndex: number,
): Promise<void> {
  return invoke<void>('word_goto_reference', {
    hostProgId,
    docName,
    sourceType,
    collectionIndex,
  });
}

export async function wordGetSelection(
  hostProgId: string,
  docName: string,
): Promise<LiveWordSelectionInfo | null> {
  return invoke<LiveWordSelectionInfo | null>('word_get_selection', { hostProgId, docName });
}

export async function wordAddBookmarkAtSelection(
  hostProgId: string,
  docName: string,
  name: string,
): Promise<void> {
  return invoke<void>('word_add_bookmark_at_selection', { hostProgId, docName, name });
}

export async function wordEditBookmark(params: {
  hostProgId: string;
  docName: string;
  oldName: string;
  newName: string;
  newText: string | null;
  syncRefs: boolean;
}): Promise<LiveWordEditResult> {
  return invoke<LiveWordEditResult>('word_edit_bookmark', params);
}

export async function wordDeleteBookmarks(
  hostProgId: string,
  docName: string,
  names: string[],
): Promise<number> {
  return invoke<number>('word_delete_bookmarks', { hostProgId, docName, names });
}

export interface LiveWordBatchFillItemResult {
  name: string;
  ok: boolean;
  error: string | null;
}

export interface LiveWordBatchFillResult {
  filledCount: number;
  failedCount: number;
  updatedFields: boolean;
  results: LiveWordBatchFillItemResult[];
}

export async function liveReadNameValues(
  hostProgId: string,
  workbookName: string,
): Promise<WorkbookNameValuesResult> {
  return invoke<WorkbookNameValuesResult>('live_read_name_values', {
    hostProgId,
    workbookName,
  });
}

export async function wordBatchFillBookmarks(
  hostProgId: string,
  docName: string,
  fills: Array<{ name: string; text: string }>,
): Promise<LiveWordBatchFillResult> {
  return invoke<LiveWordBatchFillResult>('word_batch_fill_bookmarks', {
    hostProgId,
    docName,
    fills,
  });
}

export async function wordSaveDocument(hostProgId: string, docName: string): Promise<void> {
  return invoke<void>('word_save_document', { hostProgId, docName });
}

function triggerBrowserDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
