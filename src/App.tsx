import React, { useCallback, useEffect, useState } from 'react';
import { getCurrentWebview } from '@tauri-apps/api/webview';
import {
  Bookmark,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Globe,
  HelpCircle,
  Layers,
  Pin,
  PinOff,
  Radio,
  ShieldCheck,
  Sparkles,
  UploadCloud,
} from 'lucide-react';
import {
  DocxError,
  OoxmlError,
  analyzeDocx,
  analyzeWorkbook,
  type DocxAnalysis,
  type WorkbookAnalysis,
} from './core';
import { BatchWorkspace, type BatchWorkbookItem } from './components/BatchWorkspace';
import { HelpModal } from './components/HelpModal';
import { LiveWordWorkspace } from './components/LiveWordWorkspace';
import { LiveWorkspace } from './components/LiveWorkspace';
import { SingleDocWorkspace } from './components/SingleDocWorkspace';
import { SingleFileWorkspace } from './components/SingleFileWorkspace';
import { detectDefaultLocale, dictionaries, type Locale, type Translations } from './i18n';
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

type AppMode = 'live' | 'single' | 'batch';
type LiveHostKind = 'spreadsheet' | 'document';

type SingleTarget =
  | {
      kind: 'spreadsheet';
      analysis: WorkbookAnalysis;
      rawBytes: Uint8Array;
      isOpenInApp?: boolean;
    }
  | {
      kind: 'document';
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
  const [locale, setLocale] = useState<Locale>(detectDefaultLocale);
  const t = dictionaries[locale];

  const [mode, setMode] = useState<AppMode>('single');
  const [liveHost, setLiveHost] = useState<LiveHostKind>('spreadsheet');
  const [pinned, setPinned] = useState(false);
  const [showHelp, setShowHelp] = useState(false);
  const [singleTarget, setSingleTarget] = useState<SingleTarget | null>(null);
  const [batchItems, setBatchItems] = useState<BatchWorkbookItem[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);

  const showToast = useCallback(
    (message: string, tone: 'success' | 'info' | 'error' = 'info') => {
      setToast({ message, tone });
    },
    [],
  );

  useEffect(() => {
    if (!toast) return;
    const timer = setTimeout(() => setToast(null), 5000);
    return () => clearTimeout(timer);
  }, [toast]);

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
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const ingestLoadedFiles = useCallback(
    (loaded: LoadedFile[], preferredMode?: AppMode) => {
      if (loaded.length === 0) return;

      const targetMode =
        preferredMode ?? (loaded.length > 1 ? 'batch' : mode === 'batch' ? 'batch' : 'single');
      if (targetMode === 'single' && loaded.length === 1) {
        const f = loaded[0];
        const kind = detectLoadedKind(f.fileName);
        try {
          if (kind === 'document') {
            const analysis = analyzeDocx(f.bytes, f.fileName, f.filePath);
            setSingleTarget({
              kind: 'document',
              analysis,
              rawBytes: f.bytes,
              isOpenInApp: f.isOpenInApp,
            });
          } else {
            const analysis = analyzeWorkbook(f.bytes, f.fileName, f.filePath);
            setSingleTarget({
              kind: 'spreadsheet',
              analysis,
              rawBytes: f.bytes,
              isOpenInApp: f.isOpenInApp,
            });
          }
          setMode('single');
        } catch (err) {
          showToast(`${f.fileName}: ${formatOfficeError(err, t)}`, 'error');
        }
        return;
      }

      const parsedItems: BatchWorkbookItem[] = loaded.map((f) => {
        const kind = detectLoadedKind(f.fileName);
        const id = `${f.filePath ?? f.fileName}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
        try {
          if (kind === 'document') {
            const docAnalysis = analyzeDocx(f.bytes, f.fileName, f.filePath);
            return {
              id,
              kind: 'document',
              fileName: f.fileName,
              filePath: f.filePath,
              bytes: f.bytes,
              docAnalysis,
              status: 'pending',
            };
          }
          const analysis = analyzeWorkbook(f.bytes, f.fileName, f.filePath);
          return {
            id,
            kind: 'spreadsheet',
            fileName: f.fileName,
            filePath: f.filePath,
            bytes: f.bytes,
            analysis,
            status: 'pending',
          };
        } catch (err) {
          return {
            id,
            kind,
            fileName: f.fileName,
            filePath: f.filePath,
            bytes: f.bytes,
            error: formatOfficeError(err, t),
            status: 'error',
          };
        }
      });

      setBatchItems((prev) => [...prev, ...parsedItems]);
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

  const handleLoadDemoSheet = () => {
    const bytes = generateDemoWorkbookBytes();
    const analysis = analyzeWorkbook(bytes, '示例财务底稿_2026.xlsm');
    setSingleTarget({ kind: 'spreadsheet', analysis, rawBytes: bytes, isOpenInApp: false });
    setMode('single');
  };

  const handleLoadDemoDoc = () => {
    const bytes = generateDemoDocxBytes();
    const analysis = analyzeDocx(bytes, '示例审计报告模板_2026.docm');
    setSingleTarget({ kind: 'document', analysis, rawBytes: bytes, isOpenInApp: false });
    setMode('single');
  };

  return (
    <div
      className="h-full flex flex-col bg-slate-50 select-none"
      onDragOver={(e) => {
        e.preventDefault();
        if (!isTauriRuntime()) setIsDragging(true);
      }}
      onDragLeave={(e) => {
        if (!isTauriRuntime() && e.currentTarget === e.target) setIsDragging(false);
      }}
      onDrop={handleHtmlDrop}
    >
      {/* Top Title / Navigation Bar */}
      <header className="shrink-0 h-13 bg-slate-900 text-white px-4 flex items-center justify-between gap-4 border-b border-slate-800">
        <div className="flex items-center gap-3">
          <div className="h-8 w-8 rounded-lg bg-emerald-500/20 border border-emerald-400/30 flex items-center justify-center">
            <Bookmark className="h-4 w-4 text-emerald-400" />
          </div>
          <div className="flex items-center gap-2">
            <h1 className="text-sm font-semibold tracking-tight">{t.appName}</h1>
            <span className="rounded-full bg-emerald-500/15 border border-emerald-400/30 px-2 py-0.5 text-[10px] font-medium text-emerald-300">
              {isTauriRuntime() ? t.desktopBadge : t.webBadge}
            </span>
            <span
              title="当前版本 / Current version"
              className="rounded-full bg-slate-700/60 border border-slate-600 px-1.5 py-0.5 text-[10px] font-mono font-medium text-slate-300"
            >
              v{__APP_VERSION__}
            </span>
          </div>
        </div>

        {/* 3-Mode Switcher */}
        <nav className="inline-flex rounded-lg bg-slate-800 p-0.5 border border-slate-700">
          <button
            type="button"
            onClick={() => setMode('live')}
            className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition ${
              mode === 'live'
                ? 'bg-emerald-600 text-white shadow-xs'
                : 'text-slate-300 hover:text-white'
            }`}
          >
            <Radio className="h-3.5 w-3.5" />
            {t.modeLive}
          </button>
          <button
            type="button"
            onClick={() => setMode('single')}
            className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition ${
              mode === 'single'
                ? 'bg-emerald-600 text-white shadow-xs'
                : 'text-slate-300 hover:text-white'
            }`}
          >
            <FileSpreadsheet className="h-3.5 w-3.5" />
            {t.modeSingle}
          </button>
          <button
            type="button"
            onClick={() => setMode('batch')}
            className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition ${
              mode === 'batch'
                ? 'bg-emerald-600 text-white shadow-xs'
                : 'text-slate-300 hover:text-white'
            }`}
          >
            <Layers className="h-3.5 w-3.5" />
            {t.modeBatch}
            {batchItems.length > 0 && (
              <span className="rounded-full bg-white/20 px-1.5 text-[10px] tabular-nums">
                {batchItems.length}
              </span>
            )}
          </button>
        </nav>

        {/* Right Controls */}
        <div className="flex items-center gap-2">
          {isTauriRuntime() && (
            <button
              type="button"
              onClick={() => void handleTogglePin()}
              title={pinned ? t.unpinWindow : t.pinWindow}
              className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1 text-xs font-medium transition ${
                pinned
                  ? 'border-amber-400/60 bg-amber-500/20 text-amber-200'
                  : 'border-slate-700 bg-slate-800 text-slate-300 hover:bg-slate-700'
              }`}
            >
              {pinned ? <PinOff className="h-3.5 w-3.5" /> : <Pin className="h-3.5 w-3.5" />}
              {pinned ? t.unpinWindow : t.pinWindow}
            </button>
          )}

          <button
            type="button"
            onClick={() => setShowHelp(true)}
            className="inline-flex items-center gap-1 rounded-md border border-slate-700 bg-slate-800 px-2.5 py-1 text-xs text-slate-200 hover:bg-slate-700"
          >
            <HelpCircle className="h-3.5 w-3.5 text-amber-400" />
            {t.helpBtn}
          </button>

          <button
            type="button"
            onClick={() => setLocale((l) => (l === 'zh' ? 'en' : 'zh'))}
            className="inline-flex items-center gap-1 rounded-md border border-slate-700 bg-slate-800 px-2.5 py-1 text-xs text-slate-200 hover:bg-slate-700"
          >
            <Globe className="h-3.5 w-3.5 text-emerald-400" />
            {locale === 'zh' ? 'EN' : '中文'}
          </button>
        </div>
      </header>

      {/* Main Content Area */}
      <main className="flex-1 min-h-0 relative overflow-hidden flex flex-col">
        {mode === 'live' ? (
          <div className="flex-1 min-h-0 flex flex-col">
            {/* Live Host Sub-Bar: Spreadsheets vs Documents */}
            <div className="shrink-0 bg-slate-100 border-b border-slate-200 px-5 py-1.5 flex items-center gap-2">
              <button
                type="button"
                onClick={() => setLiveHost('spreadsheet')}
                className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition ${
                  liveHost === 'spreadsheet'
                    ? 'bg-emerald-600 text-white shadow-xs'
                    : 'bg-white text-slate-700 border border-slate-200 hover:bg-slate-50'
                }`}
              >
                <FileSpreadsheet className="h-3.5 w-3.5" />
                {t.liveHostSpreadsheets}
              </button>
              <button
                type="button"
                onClick={() => setLiveHost('document')}
                className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition ${
                  liveHost === 'document'
                    ? 'bg-blue-600 text-white shadow-xs'
                    : 'bg-white text-slate-700 border border-slate-200 hover:bg-slate-50'
                }`}
              >
                <FileText className="h-3.5 w-3.5" />
                {t.liveHostDocuments}
              </button>
            </div>
            <div className="flex-1 min-h-0">
              {liveHost === 'spreadsheet' ? (
                <LiveWorkspace
                  t={t}
                  onOpenOfflinePath={(p) => void handleOpenOfflineFromLive(p)}
                  onToast={showToast}
                />
              ) : (
                <LiveWordWorkspace
                  t={t}
                  onOpenOfflinePath={(p) => void handleOpenOfflineFromLive(p)}
                  onToast={showToast}
                />
              )}
            </div>
          </div>
        ) : mode === 'single' ? (
          singleTarget ? (
            singleTarget.kind === 'spreadsheet' ? (
              <SingleFileWorkspace
                t={t}
                analysis={singleTarget.analysis}
                rawBytes={singleTarget.rawBytes}
                isOpenInApp={singleTarget.isOpenInApp}
                onSwitchToLive={() => {
                  setLiveHost('spreadsheet');
                  setMode('live');
                }}
                onOpenFile={handleOpenSingle}
                onToast={showToast}
              />
            ) : (
              <SingleDocWorkspace
                t={t}
                analysis={singleTarget.analysis}
                rawBytes={singleTarget.rawBytes}
                isOpenInApp={singleTarget.isOpenInApp}
                onSwitchToLive={() => {
                  setLiveHost('document');
                  setMode('live');
                }}
                onOpenFile={handleOpenSingle}
                onToast={showToast}
              />
            )
          ) : (
            <div className="h-full flex flex-col items-center justify-center p-8">
              <div className="w-full max-w-2xl rounded-2xl border-2 border-dashed border-slate-300 bg-white p-10 text-center shadow-xs hover:border-emerald-400 transition">
                <div className="mx-auto h-14 w-14 rounded-2xl bg-emerald-50 border border-emerald-200 flex items-center justify-center mb-4">
                  <UploadCloud className="h-7 w-7 text-emerald-600" />
                </div>
                <h2 className="text-base font-semibold text-slate-900">{t.dropTitle}</h2>
                <p className="text-xs text-slate-500 mt-2 leading-relaxed">{t.dropSubtitle}</p>

                <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
                  <button
                    type="button"
                    onClick={handleOpenSingle}
                    className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-4 py-2 text-xs font-semibold text-white shadow-xs hover:bg-emerald-700"
                  >
                    <FileSpreadsheet className="h-4 w-4" />
                    {t.openFile}
                  </button>
                  {isTauriRuntime() && (
                    <button
                      type="button"
                      onClick={() => setMode('live')}
                      className="inline-flex items-center gap-2 rounded-lg border border-emerald-300 bg-emerald-50 px-4 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-100"
                    >
                      <Radio className="h-4 w-4" />
                      {t.modeLive}
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={handleOpenFolder}
                    className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                  >
                    <FolderOpen className="h-4 w-4" />
                    {t.openFolder}
                  </button>
                </div>

                <div className="mt-4 flex flex-wrap items-center justify-center gap-2">
                  <button
                    type="button"
                    onClick={handleLoadDemoSheet}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100"
                  >
                    <Sparkles className="h-3.5 w-3.5" />
                    {t.loadDemoFile}
                  </button>
                  <button
                    type="button"
                    onClick={handleLoadDemoDoc}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-blue-300 bg-blue-50 px-3 py-1.5 text-xs font-medium text-blue-900 hover:bg-blue-100"
                  >
                    <FileText className="h-3.5 w-3.5" />
                    {t.loadDemoDocx}
                  </button>
                </div>

                <div className="mt-6 pt-4 border-t border-slate-100 flex flex-wrap items-center justify-center gap-4 text-[11px] text-slate-400">
                  <span>{t.supportedFormats}</span>
                  <span>·</span>
                  <span className="inline-flex items-center gap-1 text-emerald-700">
                    <ShieldCheck className="h-3.5 w-3.5" />
                    {t.privacyNote}
                  </span>
                </div>
              </div>
            </div>
          )
        ) : (
          <BatchWorkspace
            t={t}
            items={batchItems}
            onAddFiles={handleOpenMultiple}
            onAddFolder={handleOpenFolder}
            onClearAll={() => setBatchItems([])}
            onInspectSingle={(item) => {
              if (item.kind === 'document' && item.docAnalysis) {
                setSingleTarget({
                  kind: 'document',
                  analysis: item.docAnalysis,
                  rawBytes: item.bytes,
                });
                setMode('single');
              } else if (item.analysis) {
                setSingleTarget({
                  kind: 'spreadsheet',
                  analysis: item.analysis,
                  rawBytes: item.bytes,
                });
                setMode('single');
              }
            }}
            onUpdateItems={setBatchItems}
            onToast={showToast}
          />
        )}

        {/* Drag Overlay */}
        {isDragging && (
          <div className="absolute inset-0 z-40 bg-emerald-950/60 backdrop-blur-[2px] flex items-center justify-center pointer-events-none">
            <div className="rounded-2xl bg-white px-8 py-6 shadow-2xl border-2 border-emerald-500 text-center">
              <UploadCloud className="h-10 w-10 text-emerald-600 mx-auto mb-2" />
              <p className="text-sm font-semibold text-slate-900">{t.dropOverlay}</p>
            </div>
          </div>
        )}
      </main>

      {/* Help / Quick Start Guide Modal */}
      {showHelp && (
        <HelpModal t={t} locale={locale} onClose={() => setShowHelp(false)} />
      )}

      {/* Toast Notification */}
      {toast && (
        <div
          className={`fixed bottom-4 right-4 z-50 max-w-md rounded-xl px-4 py-3 text-xs font-medium shadow-xl border ${
            toast.tone === 'success'
              ? 'bg-emerald-900 text-white border-emerald-700'
              : toast.tone === 'error'
                ? 'bg-rose-900 text-white border-rose-700'
                : 'bg-slate-900 text-white border-slate-700'
          }`}
        >
          {toast.message}
        </div>
      )}
    </div>
  );
}

export default App;
