import React, { useCallback, useEffect, useRef, useState } from 'react';
import { getCurrentWebview } from '@tauri-apps/api/webview';
import { PhysicalPosition, PhysicalSize, getCurrentWindow } from '@tauri-apps/api/window';
import {
  ArrowRightLeft,
  Bookmark,
  Clock,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Globe,
  HelpCircle,
  Layers,
  Moon,
  Pin,
  PinOff,
  Radio,
  ShieldCheck,
  Sparkles,
  Sun,
  UploadCloud,
  X,
} from 'lucide-react';
import {
  DocxError,
  OoxmlError,
  type DocxAnalysis,
  type WorkbookAnalysis,
} from './core';
import { analyzeDocxAsync, analyzeWorkbookAsync } from './workers/ooxmlClient';
import { BatchWorkspace, type BatchWorkbookItem } from './components/BatchWorkspace';
import { ConfirmDialog } from './components/ConfirmDialog';
import { CrossFillWorkspace } from './components/CrossFillWorkspace';
import { HelpModal } from './components/HelpModal';
import { LiveWordWorkspace } from './components/LiveWordWorkspace';
import { LiveWorkspace } from './components/LiveWorkspace';
import { SingleDocWorkspace } from './components/SingleDocWorkspace';
import { SingleFileWorkspace } from './components/SingleFileWorkspace';
import { CopyButton } from './components/shared/CopyButton';
import { detectDefaultLocale, dictionaries, fmt, type Locale, type Translations } from './i18n';
import { recordDiagnostic } from './platform/diagnostics';
import { checkForUpdates, type UpdateCheckResult } from './platform/updateChecker';
import {
  clearRecentFiles,
  loadPreferences,
  recordRecentFile,
  savePreferences,
  type RecentFileEntry,
  type ThemeMode,
} from './platform/preferences';
import {
  getFileKind,
  isSupportedSpreadsheetName,
  isTauriRuntime,
  liveListWorkbooks,
  loadNativePaths,
  pickSpreadsheetFiles,
  pickSpreadsheetFolder,
  readLocalFileShared,
  setWindowAlwaysOnTop,
  wordListDocuments,
  type LoadedFile,
} from './platform/bridge';
import { generateDemoDocxBytes, generateDemoWorkbookBytes } from './platform/demoWorkbook';

type AppMode = 'live' | 'single' | 'batch' | 'crossfill';
type LiveHostKind = 'spreadsheet' | 'document';

type SingleTarget =
  | {
      kind: 'spreadsheet';
      loadSeq: number;
      analysis: WorkbookAnalysis;
      rawBytes: Uint8Array;
      isOpenInApp?: boolean;
    }
  | {
      kind: 'document';
      loadSeq: number;
      analysis: DocxAnalysis;
      rawBytes: Uint8Array;
      isOpenInApp?: boolean;
    };

interface ToastState {
  message: string;
  tone: 'success' | 'info' | 'error';
}

function formatOfficeError(err: unknown, t: Translations): string {
  if (err instanceof OoxmlError) {
    switch (err.code) {
      case 'LEGACY_XLS_OR_ENCRYPTED':
        return t.errLegacyXls;
      case 'BINARY_XLSB':
        return t.errBinaryXlsb;
      case 'INVALID_ZIP':
        return t.errInvalidZip;
      case 'MISSING_WORKBOOK':
        return t.errMissingWorkbook;
    }
  }
  if (err instanceof DocxError) {
    switch (err.code) {
      case 'LEGACY_DOC_OR_ENCRYPTED':
        return t.errLegacyDoc;
      case 'INVALID_ZIP':
        return t.errInvalidZip;
      case 'MISSING_DOCUMENT':
        return t.errMissingDocument;
    }
  }
  return err instanceof Error ? err.message : String(err);
}

function detectLoadedKind(fileName: string): 'spreadsheet' | 'document' {
  const kind = getFileKind(fileName);
  if (kind) return kind;
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.doc')) return 'document';
  return 'spreadsheet';
}

export function App() {
  const initialPrefs = useRef(loadPreferences());
  const [locale, setLocale] = useState<Locale>(
    () => initialPrefs.current.locale ?? detectDefaultLocale(),
  );
  const t = dictionaries[locale];

  const [theme, setTheme] = useState<ThemeMode>(() => {
    const attr = typeof document !== 'undefined' ? document.documentElement.dataset.theme : null;
    if (attr === 'dark' || attr === 'light') return attr;
    return initialPrefs.current.theme ?? 'light';
  });

  const [mode, setMode] = useState<AppMode>('single');
  const [liveHost, setLiveHost] = useState<LiveHostKind>('spreadsheet');
  const [pinned, setPinned] = useState<boolean>(() => initialPrefs.current.pinned);
  const [offlineOnly, setOfflineOnly] = useState<boolean>(() => initialPrefs.current.offlineOnly);
  const [updateInfo, setUpdateInfo] = useState<UpdateCheckResult | null>(null);
  const [checkingUpdate, setCheckingUpdate] = useState(false);
  const [recentFiles, setRecentFiles] = useState<RecentFileEntry[]>(
    () => initialPrefs.current.recentFiles,
  );
  const [showHelp, setShowHelp] = useState(false);
  const [showUnsavedCloseModal, setShowUnsavedCloseModal] = useState(false);
  const forceClosingRef = useRef(false);
  const [singleTarget, setSingleTarget] = useState<SingleTarget | null>(null);
  const [singleDirty, setSingleDirty] = useState(false);
  const singleDirtyRef = useRef(false);
  const loadSeqRef = useRef(1);
  const [batchItems, setBatchItems] = useState<BatchWorkbookItem[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);

  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    try {
      window.localStorage.setItem('snm_theme', theme);
    } catch {
      // Ignore storage access errors
    }
    savePreferences({ theme });
  }, [theme]);

  useEffect(() => {
    singleDirtyRef.current = singleDirty;
  }, [singleDirty]);

  const showToast = useCallback(
    (message: string, tone: 'success' | 'info' | 'error' = 'info') => {
      if (tone === 'error') {
        recordDiagnostic('ToastError', message);
      }
      setToast({ message, tone });
    },
    [],
  );

  // Quiet, non-blocking startup update check (strictly skipped when offlineOnly is true)
  useEffect(() => {
    if (offlineOnly) {
      setUpdateInfo({
        status: 'offline-disabled',
        currentVersion: typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : '0.0.0',
      });
      return;
    }
    let cancelled = false;
    const timer = setTimeout(() => {
      void checkForUpdates({ offlineOnly: false }).then((res) => {
        if (!cancelled) setUpdateInfo(res);
      });
    }, 1200);
    return () => {
      cancelled = true;
      clearTimeout(timer);
    };
  }, [offlineOnly]);

  const handleToggleOfflineOnly = useCallback((next: boolean) => {
    setOfflineOnly(next);
    savePreferences({ offlineOnly: next });
  }, []);

  const handleManualCheckUpdate = useCallback(async () => {
    if (offlineOnly) return;
    setCheckingUpdate(true);
    try {
      const res = await checkForUpdates({ offlineOnly: false });
      setUpdateInfo(res);
    } finally {
      setCheckingUpdate(false);
    }
  }, [offlineOnly]);

  useEffect(() => {
    if (!toast) return;
    const delay = toast.tone === 'error' ? 10000 : 5000;
    const timer = setTimeout(() => setToast(null), delay);
    return () => clearTimeout(timer);
  }, [toast]);

  // Persist locale whenever changed
  useEffect(() => {
    savePreferences({ locale });
  }, [locale]);

  // Restore saved window bounds & pin state on desktop startup, and persist window changes
  useEffect(() => {
    if (!isTauriRuntime()) return;
    const win = getCurrentWindow();
    const prefs = initialPrefs.current;
    if (prefs.pinned) {
      void setWindowAlwaysOnTop(true).catch(() => {});
    }
    if (prefs.windowBounds) {
      const { width, height, x, y } = prefs.windowBounds;
      if (width >= 960 && height >= 640) {
        void win.setSize(new PhysicalSize(width, height)).catch(() => {});
      }
      if (typeof x === 'number' && typeof y === 'number' && x >= -100 && y >= -100) {
        void win.setPosition(new PhysicalPosition(x, y)).catch(() => {});
      }
    }

    let saveTimer: ReturnType<typeof setTimeout> | null = null;
    const scheduleSaveBounds = () => {
      if (saveTimer) clearTimeout(saveTimer);
      saveTimer = setTimeout(async () => {
        try {
          const [size, pos] = await Promise.all([win.innerSize(), win.outerPosition()]);
          if (size.width >= 960 && size.height >= 640) {
            savePreferences({
              windowBounds: {
                width: size.width,
                height: size.height,
                x: pos.x,
                y: pos.y,
              },
            });
          }
        } catch {
          // Ignore window bounds read errors
        }
      }, 400);
    };

    const unlisteners: Array<() => void> = [];
    void win
      .onResized(() => scheduleSaveBounds())
      .then((fn) => unlisteners.push(fn))
      .catch(() => {});
    void win
      .onMoved(() => scheduleSaveBounds())
      .then((fn) => unlisteners.push(fn))
      .catch(() => {});

    return () => {
      if (saveTimer) clearTimeout(saveTimer);
      for (const u of unlisteners) u();
    };
  }, []);

  // Guard window close if offline single-file workspace has unsaved changes
  useEffect(() => {
    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      if (forceClosingRef.current || !singleDirtyRef.current) return;
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', handleBeforeUnload);

    let unlistenClose: (() => void) | undefined;
    if (isTauriRuntime()) {
      const win = getCurrentWindow();
      void win
        .onCloseRequested((event) => {
          if (forceClosingRef.current || !singleDirtyRef.current) return;
          event.preventDefault();
          setShowUnsavedCloseModal(true);
        })
        .then((fn) => {
          unlistenClose = fn;
        })
        .catch(() => {});
    }

    return () => {
      window.removeEventListener('beforeunload', handleBeforeUnload);
      unlistenClose?.();
    };
  }, []);

  const handleConfirmDiscardAndClose = useCallback(async () => {
    setShowUnsavedCloseModal(false);
    forceClosingRef.current = true;
    setSingleDirty(false);
    singleDirtyRef.current = false;
    if (isTauriRuntime()) {
      try {
        await getCurrentWindow().close();
      } catch {
        forceClosingRef.current = false;
      }
    }
  }, []);

  // Auto-detect open Excel/WPS Spreadsheets OR Word/WPS Writer docs on desktop startup
  useEffect(() => {
    if (!isTauriRuntime()) return;
    Promise.all([
      liveListWorkbooks().catch(() => []),
      wordListDocuments().catch(() => []),
    ]).then(([sheets, docs]) => {
      if (sheets.length > 0) {
        setLiveHost('spreadsheet');
        setMode('live');
      } else if (docs.length > 0) {
        setLiveHost('document');
        setMode('live');
      }
    });
  }, []);

  const handleTogglePin = async () => {
    const next = !pinned;
    try {
      await setWindowAlwaysOnTop(next);
      setPinned(next);
      savePreferences({ pinned: next });
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const ingestLoadedFiles = useCallback(
    async (loaded: LoadedFile[], preferredMode?: AppMode) => {
      if (loaded.length === 0) return;

      const targetMode =
        preferredMode ?? (loaded.length > 1 ? 'batch' : mode === 'batch' ? 'batch' : 'single');
      if (targetMode === 'single' && loaded.length === 1) {
        const f = loaded[0];
        const kind = detectLoadedKind(f.fileName);
        try {
          const seq = ++loadSeqRef.current;
          if (kind === 'document') {
            const analysis = await analyzeDocxAsync(f.bytes, f.fileName, f.filePath);
            setSingleTarget({
              kind: 'document',
              loadSeq: seq,
              analysis,
              rawBytes: f.bytes,
              isOpenInApp: f.isOpenInApp,
            });
          } else {
            const analysis = await analyzeWorkbookAsync(f.bytes, f.fileName, f.filePath);
            setSingleTarget({
              kind: 'spreadsheet',
              loadSeq: seq,
              analysis,
              rawBytes: f.bytes,
              isOpenInApp: f.isOpenInApp,
            });
          }
          setSingleDirty(false);
          if (f.filePath) {
            setRecentFiles(
              recordRecentFile({
                filePath: f.filePath,
                fileName: f.fileName,
                kind,
              }),
            );
          }
          setMode('single');
        } catch (err) {
          showToast(`${f.fileName}: ${formatOfficeError(err, t)}`, 'error');
        }
        return;
      }

      const parsedItems: BatchWorkbookItem[] = [];
      for (const f of loaded) {
        const kind = detectLoadedKind(f.fileName);
        const id = `${f.filePath ?? f.fileName}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
        try {
          if (kind === 'document') {
            const docAnalysis = await analyzeDocxAsync(f.bytes, f.fileName, f.filePath);
            parsedItems.push({
              id,
              kind: 'document',
              fileName: f.fileName,
              filePath: f.filePath,
              bytes: f.bytes,
              docAnalysis,
              status: 'pending',
            });
          } else {
            const analysis = await analyzeWorkbookAsync(f.bytes, f.fileName, f.filePath);
            parsedItems.push({
              id,
              kind: 'spreadsheet',
              fileName: f.fileName,
              filePath: f.filePath,
              bytes: f.bytes,
              analysis,
              status: 'pending',
            });
          }
        } catch (err) {
          parsedItems.push({
            id,
            kind,
            fileName: f.fileName,
            filePath: f.filePath,
            bytes: f.bytes,
            error: formatOfficeError(err, t),
            status: 'error',
          });
        }
      }

      setBatchItems((prev) => {
        const seen = new Set(prev.map((it) => (it.filePath ?? it.fileName).toLowerCase()));
        const uniqueNew = parsedItems.filter((it) => {
          const key = (it.filePath ?? it.fileName).toLowerCase();
          if (seen.has(key)) return false;
          seen.add(key);
          return true;
        });
        return [...prev, ...uniqueNew];
      });
      setMode('batch');
    },
    [mode, showToast, t],
  );

  // Subscribe to native Tauri window file drag-and-drop events
  useEffect(() => {
    if (!isTauriRuntime()) return;
    let unlisten: (() => void) | undefined;
    getCurrentWebview()
      .onDragDropEvent(async (event) => {
        if (event.payload.type === 'enter' || event.payload.type === 'over') {
          setIsDragging(true);
        } else if (event.payload.type === 'leave') {
          setIsDragging(false);
        } else if (event.payload.type === 'drop') {
          setIsDragging(false);
          try {
            const loaded = await loadNativePaths(event.payload.paths);
            ingestLoadedFiles(loaded);
          } catch (err) {
            showToast(err instanceof Error ? err.message : String(err), 'error');
          }
        }
      })
      .then((fn) => {
        unlisten = fn;
      })
      .catch(() => {
        // Ignore outside Tauri
      });

    return () => {
      unlisten?.();
    };
  }, [ingestLoadedFiles, showToast]);

  const handleHtmlDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (isTauriRuntime()) return;
    const files = Array.from(e.dataTransfer.files).filter(
      (f) => isSupportedSpreadsheetName(f.name) || /\.(xls|xlsb|doc)$/i.test(f.name),
    );
    const loaded: LoadedFile[] = [];
    for (const f of files) {
      const buf = await f.arrayBuffer();
      loaded.push({ fileName: f.name, bytes: new Uint8Array(buf) });
    }
    ingestLoadedFiles(loaded);
  };

  const handleOpenSingle = async () => {
    try {
      const loaded = await pickSpreadsheetFiles(false);
      ingestLoadedFiles(loaded, 'single');
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleOpenMultiple = async () => {
    try {
      const loaded = await pickSpreadsheetFiles(true);
      ingestLoadedFiles(loaded, 'batch');
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleOpenFolder = async () => {
    try {
      const loaded = await pickSpreadsheetFolder();
      if (loaded.length === 0) return;
      ingestLoadedFiles(loaded, 'batch');
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleOpenOfflineFromLive = async (filePath: string) => {
    try {
      const loaded = await readLocalFileShared(filePath);
      ingestLoadedFiles([loaded], 'single');
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleLoadDemoSheet = async () => {
    try {
      const bytes = generateDemoWorkbookBytes();
      const analysis = await analyzeWorkbookAsync(bytes, '示例财务底稿_2026.xlsm');
      setSingleTarget({
        kind: 'spreadsheet',
        loadSeq: ++loadSeqRef.current,
        analysis,
        rawBytes: bytes,
        isOpenInApp: false,
      });
      setSingleDirty(false);
      setMode('single');
    } catch (err) {
      showToast(formatOfficeError(err, t), 'error');
    }
  };

  const handleLoadDemoDoc = async () => {
    try {
      const bytes = generateDemoDocxBytes();
      const analysis = await analyzeDocxAsync(bytes, '示例审计报告模板_2026.docm');
      setSingleTarget({
        kind: 'document',
        loadSeq: ++loadSeqRef.current,
        analysis,
        rawBytes: bytes,
        isOpenInApp: false,
      });
      setSingleDirty(false);
      setMode('single');
    } catch (err) {
      showToast(formatOfficeError(err, t), 'error');
    }
  };

  return (
    <div
      className="h-full flex flex-col bg-canvas text-ink"
      onDragOver={(e) => {
        e.preventDefault();
        if (!isTauriRuntime()) setIsDragging(true);
      }}
      onDragLeave={(e) => {
        if (!isTauriRuntime() && e.currentTarget === e.target) setIsDragging(false);
      }}
      onDrop={handleHtmlDrop}
    >
      {/* Unified Slim Precision Top Bar (46px) */}
      <header className="shrink-0 h-[46px] bg-surface text-ink px-3.5 flex items-center justify-between gap-2.5 border-b border-hairline select-none">
        <div className="flex items-center gap-2 min-w-0 shrink">
          <div className="h-7 w-7 rounded-md bg-accent-soft border border-accent-border flex items-center justify-center shrink-0">
            <Bookmark className="h-3.5 w-3.5 text-accent-text" />
          </div>
          <div className="flex items-center gap-1.5 min-w-0">
            <h1 className="text-[13px] font-semibold tracking-tight text-ink truncate">
              {t.appName}
            </h1>
            <span
              title={`${isTauriRuntime() ? t.desktopBadge : t.webBadge} · v${__APP_VERSION__}`}
              className="hidden xl:inline-flex items-center rounded border border-hairline bg-subtle px-1.5 py-0 text-[10px] font-mono font-medium text-ink-muted shrink-0"
            >
              v{__APP_VERSION__}
            </span>
          </div>
        </div>

        {/* Mode Switcher + Inline Live Host Switch */}
        <div className="flex items-center gap-2 shrink-0">
          <nav
            aria-label="Workspace modes"
            className="inline-flex items-center rounded-lg bg-subtle p-0.5 border border-hairline"
          >
            <button
              type="button"
              onClick={() => setMode('live')}
              className={`inline-flex items-center gap-1.5 rounded-md px-2 lg:px-2.5 py-1 text-xs font-medium transition cursor-pointer whitespace-nowrap shrink-0 border ${
                mode === 'live'
                  ? 'bg-surface text-ink border-hairline shadow-2xs font-semibold'
                  : 'text-ink-muted hover:text-ink border-transparent'
              }`}
            >
              <Radio className={`h-3.5 w-3.5 shrink-0 ${mode === 'live' ? 'text-accent-text' : ''}`} />
              {t.modeLive}
            </button>
            <button
              type="button"
              onClick={() => setMode('single')}
              className={`inline-flex items-center gap-1.5 rounded-md px-2 lg:px-2.5 py-1 text-xs font-medium transition cursor-pointer whitespace-nowrap shrink-0 border ${
                mode === 'single'
                  ? 'bg-surface text-ink border-hairline shadow-2xs font-semibold'
                  : 'text-ink-muted hover:text-ink border-transparent'
              }`}
            >
              <FileSpreadsheet className={`h-3.5 w-3.5 shrink-0 ${mode === 'single' ? 'text-accent-text' : ''}`} />
              {t.modeSingle}
            </button>
            <button
              type="button"
              onClick={() => setMode('batch')}
              className={`inline-flex items-center gap-1.5 rounded-md px-2 lg:px-2.5 py-1 text-xs font-medium transition cursor-pointer whitespace-nowrap shrink-0 border ${
                mode === 'batch'
                  ? 'bg-surface text-ink border-hairline shadow-2xs font-semibold'
                  : 'text-ink-muted hover:text-ink border-transparent'
              }`}
            >
              <Layers className={`h-3.5 w-3.5 shrink-0 ${mode === 'batch' ? 'text-accent-text' : ''}`} />
              {t.modeBatch}
              {batchItems.length > 0 && (
                <span
                  className={`rounded-full px-1.5 text-[10px] tabular-nums ${
                    mode === 'batch'
                      ? 'bg-accent-soft text-accent-text border border-accent-border'
                      : 'bg-surface border border-hairline text-ink-muted'
                  }`}
                >
                  {batchItems.length}
                </span>
              )}
            </button>
            <button
              type="button"
              onClick={() => setMode('crossfill')}
              className={`inline-flex items-center gap-1.5 rounded-md px-2 lg:px-2.5 py-1 text-xs font-medium transition cursor-pointer whitespace-nowrap shrink-0 border ${
                mode === 'crossfill'
                  ? 'bg-surface text-ink border-hairline shadow-2xs font-semibold'
                  : 'text-ink-muted hover:text-ink border-transparent'
              }`}
            >
              <ArrowRightLeft className={`h-3.5 w-3.5 shrink-0 ${mode === 'crossfill' ? 'text-accent-text' : ''}`} />
              {t.modeCrossFill}
            </button>
          </nav>

          {/* Integrated Live Host Switcher (eliminates extra sub-bar row) */}
          {mode === 'live' && (
            <>
              <div className="h-4 w-px bg-hairline shrink-0" />
              <div
                role="group"
                aria-label="Live host type"
                className="inline-flex items-center rounded-lg bg-subtle p-0.5 border border-hairline shrink-0"
              >
                <button
                  type="button"
                  onClick={() => setLiveHost('spreadsheet')}
                  title={t.liveHostSpreadsheets}
                  className={`inline-flex items-center gap-1 rounded-md px-2 py-1 text-[11px] font-medium transition cursor-pointer whitespace-nowrap shrink-0 ${
                    liveHost === 'spreadsheet'
                      ? 'bg-surface text-ink border border-hairline shadow-2xs font-semibold'
                      : 'text-ink-muted hover:text-ink border border-transparent'
                  }`}
                >
                  <FileSpreadsheet
                    className="h-3.5 w-3.5 shrink-0"
                    style={{ color: 'var(--sheet-icon)' }}
                  />
                  {t.liveHostShortSheets}
                </button>
                <button
                  type="button"
                  onClick={() => setLiveHost('document')}
                  title={t.liveHostDocuments}
                  className={`inline-flex items-center gap-1 rounded-md px-2 py-1 text-[11px] font-medium transition cursor-pointer whitespace-nowrap shrink-0 ${
                    liveHost === 'document'
                      ? 'bg-surface text-ink border border-hairline shadow-2xs font-semibold'
                      : 'text-ink-muted hover:text-ink border border-transparent'
                  }`}
                >
                  <FileText className="h-3.5 w-3.5 shrink-0" style={{ color: 'var(--doc-icon)' }} />
                  {t.liveHostShortDocs}
                </button>
              </div>
            </>
          )}
        </div>

        {/* Right Utility Controls */}
        <div className="flex items-center gap-1.5 shrink-0">
          {isTauriRuntime() && (
            <button
              type="button"
              onClick={() => void handleTogglePin()}
              title={pinned ? t.unpinWindow : t.pinWindow}
              className={`aw-btn ${pinned ? 'aw-btn-soft' : ''}`}
            >
              {pinned ? <PinOff className="h-3.5 w-3.5" /> : <Pin className="h-3.5 w-3.5" />}
              <span className="hidden lg:inline">{pinned ? t.unpinWindow : t.pinWindow}</span>
            </button>
          )}

          <button
            type="button"
            onClick={() => setTheme((prev) => (prev === 'light' ? 'dark' : 'light'))}
            title={theme === 'light' ? t.themeDark : t.themeLight}
            aria-label={theme === 'light' ? t.themeDark : t.themeLight}
            className="aw-btn w-[28px] px-0"
          >
            {theme === 'light' ? (
              <Moon className="h-3.5 w-3.5" />
            ) : (
              <Sun className="h-3.5 w-3.5" />
            )}
          </button>

          <button
            type="button"
            onClick={() => setShowHelp(true)}
            title={
              updateInfo?.status === 'update-available'
                ? fmt(t.updateAvailableBadge, { ver: updateInfo.latestVersion })
                : t.helpBtn
            }
            className="aw-btn relative"
          >
            <HelpCircle className="h-3.5 w-3.5 text-ink-muted" />
            <span className="hidden sm:inline">{t.helpBtn}</span>
            {updateInfo?.status === 'update-available' && (
              <span className="aw-badge aw-badge-ok ml-0.5 text-[10px]">
                v{updateInfo.latestVersion}
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={() => setLocale((l) => (l === 'zh' ? 'en' : 'zh'))}
            className="aw-btn"
          >
            <Globe className="h-3.5 w-3.5 text-ink-muted" />
            <span>{locale === 'zh' ? 'EN' : '中文'}</span>
          </button>
        </div>
      </header>

      {/* Main Content Area — keep workspaces mounted via CSS hidden so switching tabs never loses drafts or Live ref caches */}
      <main className="flex-1 min-h-0 relative overflow-hidden flex flex-col">
        {/* 1. Live Link Workspace (Spreadsheets + Documents kept mounted, host switched in header) */}
        <div className={mode === 'live' ? 'flex-1 min-h-0 flex flex-col' : 'hidden'}>
          <div
            className={
              liveHost === 'spreadsheet' ? 'flex-1 min-h-0 flex flex-col' : 'hidden'
            }
          >
            <LiveWorkspace
              t={t}
              isActiveView={mode === 'live' && liveHost === 'spreadsheet'}
              onOpenOfflinePath={(p) => void handleOpenOfflineFromLive(p)}
              onToast={showToast}
            />
          </div>
          <div
            className={
              liveHost === 'document' ? 'flex-1 min-h-0 flex flex-col' : 'hidden'
            }
          >
            <LiveWordWorkspace
              t={t}
              isActiveView={mode === 'live' && liveHost === 'document'}
              onOpenOfflinePath={(p) => void handleOpenOfflineFromLive(p)}
              onToast={showToast}
            />
          </div>
        </div>

        {/* 2. Single File Workspace */}
        <div className={mode === 'single' ? 'flex-1 min-h-0 flex flex-col' : 'hidden'}>
          {singleTarget ? (
            singleTarget.kind === 'spreadsheet' ? (
              <SingleFileWorkspace
                key={`sheet_${singleTarget.loadSeq}`}
                t={t}
                isActiveView={mode === 'single'}
                analysis={singleTarget.analysis}
                rawBytes={singleTarget.rawBytes}
                isOpenInApp={singleTarget.isOpenInApp}
                onDirtyChange={setSingleDirty}
                onSwitchToLive={() => {
                  setLiveHost('spreadsheet');
                  setMode('live');
                }}
                onOpenFile={handleOpenSingle}
                onToast={showToast}
              />
            ) : (
              <SingleDocWorkspace
                key={`doc_${singleTarget.loadSeq}`}
                t={t}
                isActiveView={mode === 'single'}
                analysis={singleTarget.analysis}
                rawBytes={singleTarget.rawBytes}
                isOpenInApp={singleTarget.isOpenInApp}
                onDirtyChange={setSingleDirty}
                onSwitchToLive={() => {
                  setLiveHost('document');
                  setMode('live');
                }}
                onOpenFile={handleOpenSingle}
                onToast={showToast}
              />
            )
          ) : (
            <div className="h-full flex flex-col items-center justify-center p-6 overflow-y-auto">
              <div className="w-full max-w-[600px] rounded-xl border border-hairline bg-surface overflow-hidden">
                <div className="p-6 text-center">
                  <div className="rounded-lg border border-dashed border-strong bg-inset/60 px-6 py-7 hover:border-accent-border transition-colors">
                    <div className="mx-auto h-10 w-10 rounded-lg bg-accent-soft border border-accent-border flex items-center justify-center mb-3">
                      <UploadCloud className="h-5 w-5 text-accent-text" />
                    </div>
                    <h2 className="text-[14px] font-semibold text-ink tracking-tight">
                      {t.dropTitle}
                    </h2>
                    <p className="text-xs text-ink-muted mt-1.5 leading-relaxed max-w-md mx-auto">
                      {t.dropSubtitle}
                    </p>

                    <div className="mt-5 flex flex-wrap items-center justify-center gap-2">
                      <button
                        type="button"
                        onClick={handleOpenSingle}
                        className="aw-btn aw-btn-primary h-8 px-3.5"
                      >
                        <FileSpreadsheet className="h-3.5 w-3.5" />
                        {t.openFile}
                      </button>
                      {isTauriRuntime() && (
                        <button
                          type="button"
                          onClick={() => setMode('live')}
                          className="aw-btn h-8 px-3"
                        >
                          <Radio className="h-3.5 w-3.5 text-accent-text" />
                          {t.modeLive}
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={handleOpenFolder}
                        className="aw-btn h-8 px-3"
                      >
                        <FolderOpen className="h-3.5 w-3.5 text-ink-muted" />
                        {t.openFolder}
                      </button>
                    </div>
                  </div>

                  <div className="mt-4 grid grid-cols-1 sm:grid-cols-2 gap-2 text-left">
                    <button
                      type="button"
                      onClick={() => void handleLoadDemoSheet()}
                      className="flex items-center gap-2.5 rounded-lg border border-hairline bg-inset/50 hover:bg-subtle hover:border-accent-border px-3 py-2 text-xs transition-colors cursor-pointer"
                    >
                      <span className="h-7 w-7 rounded-md bg-accent-soft border border-accent-border flex items-center justify-center shrink-0">
                        <Sparkles className="h-3.5 w-3.5 text-accent-text" />
                      </span>
                      <span className="min-w-0">
                        <span className="block font-medium text-ink truncate">
                          {t.loadDemoFile}
                        </span>
                        <span className="block text-[10.5px] font-mono text-ink-muted truncate">
                          .xlsm · Defined Names
                        </span>
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleLoadDemoDoc()}
                      className="flex items-center gap-2.5 rounded-lg border border-hairline bg-inset/50 hover:bg-subtle hover:border-strong px-3 py-2 text-xs transition-colors cursor-pointer"
                    >
                      <span className="h-7 w-7 rounded-md bg-subtle border border-hairline flex items-center justify-center shrink-0">
                        <FileText className="h-3.5 w-3.5" style={{ color: 'var(--doc-icon)' }} />
                      </span>
                      <span className="min-w-0">
                        <span className="block font-medium text-ink truncate">
                          {t.loadDemoDocx}
                        </span>
                        <span className="block text-[10.5px] font-mono text-ink-muted truncate">
                          .docm · Bookmarks
                        </span>
                      </span>
                    </button>
                  </div>

                  {isTauriRuntime() && recentFiles.length > 0 && (
                    <div className="mt-4 pt-3.5 border-t border-hairline text-left">
                      <div className="flex items-center justify-between mb-2">
                        <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-ink-secondary">
                          <Clock className="h-3 w-3 text-ink-muted" />
                          {t.recentFilesTitle}
                        </span>
                        <button
                          type="button"
                          onClick={() => {
                            clearRecentFiles();
                            setRecentFiles([]);
                          }}
                          className="text-[11px] text-ink-muted hover:text-ink cursor-pointer"
                        >
                          {t.clearRecent}
                        </button>
                      </div>
                      <div className="flex flex-wrap gap-1.5">
                        {recentFiles.map((rf) => (
                          <button
                            key={rf.filePath}
                            type="button"
                            onClick={() => void handleOpenOfflineFromLive(rf.filePath)}
                            title={rf.filePath}
                            className="inline-flex items-center gap-1.5 rounded-md border border-hairline bg-subtle/60 px-2.5 py-1 text-[11px] text-ink-secondary hover:bg-hover hover:border-strong max-w-[240px] cursor-pointer transition-colors"
                          >
                            {rf.kind === 'document' ? (
                              <FileText
                                className="h-3 w-3 shrink-0"
                                style={{ color: 'var(--doc-icon)' }}
                              />
                            ) : (
                              <FileSpreadsheet
                                className="h-3 w-3 shrink-0"
                                style={{ color: 'var(--sheet-icon)' }}
                              />
                            )}
                            <span className="truncate">{rf.fileName}</span>
                          </button>
                        ))}
                      </div>
                    </div>
                  )}
                </div>

                <div className="px-5 py-2.5 border-t border-hairline bg-subtle/60 flex flex-wrap items-center justify-between gap-2 text-[11px] text-ink-muted">
                  <div className="flex flex-wrap items-center gap-2">
                    <span>{t.supportedFormats}</span>
                    <span className="text-ink-faint">·</span>
                    <span className="inline-flex items-center gap-1 text-accent-text">
                      <ShieldCheck className="h-3.5 w-3.5" />
                      {t.privacyNote}
                    </span>
                  </div>
                  <div className="flex items-center gap-1.5 text-[10.5px]">
                    <kbd className="aw-kbd">Ctrl+F</kbd>
                    <kbd className="aw-kbd">Ctrl+S</kbd>
                    <kbd className="aw-kbd">F5</kbd>
                  </div>
                </div>
              </div>
            </div>
          )}
        </div>

        {/* 3. Batch Audit & Clean Workspace */}
        <div className={mode === 'batch' ? 'flex-1 min-h-0 flex flex-col' : 'hidden'}>
          <BatchWorkspace
            t={t}
            items={batchItems}
            onAddFiles={handleOpenMultiple}
            onAddFolder={handleOpenFolder}
            onClearAll={() => setBatchItems([])}
            onInspectSingle={(item) => {
              const seq = ++loadSeqRef.current;
              if (item.kind === 'document' && item.docAnalysis) {
                setSingleTarget({
                  kind: 'document',
                  loadSeq: seq,
                  analysis: item.docAnalysis,
                  rawBytes: item.bytes,
                });
                setSingleDirty(false);
                setMode('single');
              } else if (item.analysis) {
                setSingleTarget({
                  kind: 'spreadsheet',
                  loadSeq: seq,
                  analysis: item.analysis,
                  rawBytes: item.bytes,
                });
                setSingleDirty(false);
                setMode('single');
              }
            }}
            onUpdateItems={setBatchItems}
            onToast={showToast}
          />
        </div>

        {/* 4. Excel -> Word Direct Fill Workspace */}
        <div className={mode === 'crossfill' ? 'flex-1 min-h-0 flex flex-col' : 'hidden'}>
          <CrossFillWorkspace
            t={t}
            locale={locale}
            isActiveView={mode === 'crossfill'}
            onToast={showToast}
          />
        </div>

        {/* Drag Overlay */}
        {isDragging && (
          <div
            className="absolute inset-0 z-40 backdrop-blur-[2px] flex items-center justify-center pointer-events-none"
            style={{ backgroundColor: 'var(--backdrop)' }}
          >
            <div className="rounded-lg bg-surface px-7 py-5 border border-accent text-center" style={{ boxShadow: 'var(--shadow-modal)' }}>
              <UploadCloud className="h-8 w-8 text-accent-text mx-auto mb-2" />
              <p className="text-sm font-semibold text-ink">{t.dropOverlay}</p>
            </div>
          </div>
        )}
      </main>

      {/* Unsaved Changes Window Close Modal (replaces native window.confirm) */}
      {showUnsavedCloseModal && (
        <ConfirmDialog
          t={t}
          title={t.unsavedCloseTitle}
          tone="danger"
          confirmLabel={t.unsavedCloseDiscardBtn}
          onCancel={() => setShowUnsavedCloseModal(false)}
          onConfirm={() => void handleConfirmDiscardAndClose()}
        >
          <p className="leading-relaxed text-ink-secondary">{t.unsavedCloseConfirm}</p>
        </ConfirmDialog>
      )}

      {/* Help / Quick Start Guide Modal */}
      {showHelp && (
        <HelpModal
          t={t}
          locale={locale}
          activeMode={mode}
          offlineOnly={offlineOnly}
          onToggleOfflineOnly={handleToggleOfflineOnly}
          updateInfo={updateInfo}
          checkingUpdate={checkingUpdate}
          onManualCheckUpdate={() => void handleManualCheckUpdate()}
          onToast={showToast}
          onClose={() => setShowHelp(false)}
        />
      )}

      {/* Toast Notification (selectable text + copy on error + manual dismiss) */}
      {toast && (
        <div
          role="status"
          style={{
            boxShadow: 'var(--shadow-modal)',
            backgroundColor:
              toast.tone === 'error'
                ? 'var(--status-danger-dot)'
                : toast.tone === 'success'
                  ? 'var(--accent)'
                  : 'var(--bg-code)',
            borderColor:
              toast.tone === 'error'
                ? 'var(--status-danger-border)'
                : toast.tone === 'success'
                  ? 'var(--accent-border)'
                  : 'var(--border-strong)',
          }}
          className="fixed bottom-4 right-4 z-50 max-w-md rounded-lg px-3.5 py-2.5 text-xs font-medium text-white border flex items-start gap-2 select-text"
        >
          <span className="flex-1 break-words leading-relaxed">{toast.message}</span>
          {toast.tone === 'error' && (
            <CopyButton
              text={toast.message}
              title={t.copyText}
              className="!text-white/80 hover:!text-white hover:!bg-white/15 shrink-0"
            />
          )}
          <button
            type="button"
            onClick={() => setToast(null)}
            aria-label={t.close}
            className="rounded p-0.5 text-white/75 hover:text-white hover:bg-white/15 shrink-0 cursor-pointer"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}
    </div>
  );
}

export default App;
