import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  ArrowRightLeft,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  FolderUp,
  Lock,
  Play,
  Radio,
  RefreshCw,
  Save,
  Search,
  Upload,
} from 'lucide-react';
import {
  DEFAULT_FORMATTER,
  DEFAULT_RECIPE_OPTIONS,
  bookmarkEntriesToDrafts,
  buildCrossFillAuditCsv,
  buildCrossFillAuditMarkdown,
  buildCrossFillPreview,
  describeFormatter,
  parseCrossFillRecipe,
  serializeCrossFillRecipe,
  type CrossFillAuditEntry,
  type CrossFillPreviewRow,
  type CrossFillRecipe,
  type CrossFillRecipeOptions,
  type DocxAnalysis,
  type ExcelNameValue,
  type TargetBookmarkDescriptor,
  type ValueFormatterSpec,
} from '../core';
import {
  analyzeDocxAsync,
  readWorkbookNameValuesAsync,
  writeDocxChangesAsync,
} from '../workers/ooxmlClient';
import { fmt, type Locale, type Translations } from '../i18n';
import {
  getFileKind,
  isTauriRuntime,
  liveListWorkbooks,
  liveReadNameValues,
  pickSpreadsheetFiles,
  saveOfficeBytes,
  saveTextFile,
  wordBatchFillBookmarks,
  wordGetSnapshot,
  wordListDocuments,
  type LiveWorkbookInfo,
  type LiveWordDocInfo,
  type LiveWordSnapshot,
} from '../platform/bridge';
import { loadPreferences } from '../platform/preferences';
import { useTableVirtualizer } from './shared/VirtualTableSupport';

interface CrossFillWorkspaceProps {
  t: Translations;
  locale: Locale;
  isActiveView?: boolean;
  onToast: (message: string, tone?: 'success' | 'info' | 'error') => void;
}

type Channel = 'live' | 'offline';
type RowFilter = 'all' | 'ready' | 'blocked' | 'unmatched';

interface FormatterPreset {
  id: string;
  labelZh: string;
  labelEn: string;
  spec: ValueFormatterSpec;
}

const FORMATTER_PRESETS: FormatterPreset[] = [
  { id: 'raw', labelZh: '原样文本', labelEn: 'Raw Text', spec: { kind: 'raw' } },
  {
    id: 'yuan_2',
    labelZh: '元 · 千分位 2位',
    labelEn: '1x · 2dp (1,234.56)',
    spec: { kind: 'number', scale: 1, decimals: 2, thousandsSep: true },
  },
  {
    id: 'wan_2_suffix',
    labelZh: '万元 · 2位（带“万元”）',
    labelEn: '10k · 2dp + 万元',
    spec: { kind: 'number', scale: 10000, decimals: 2, thousandsSep: true, suffix: '万元' },
  },
  {
    id: 'wan_2',
    labelZh: '万元 · 2位（纯数字）',
    labelEn: '10k · 2dp (plain)',
    spec: { kind: 'number', scale: 10000, decimals: 2, thousandsSep: true },
  },
  {
    id: 'wan_2_parens',
    labelZh: '万元 · 括号负数',
    labelEn: '10k · (parens neg)',
    spec: {
      kind: 'number',
      scale: 10000,
      decimals: 2,
      thousandsSep: true,
      negativeStyle: 'parens',
    },
  },
  {
    id: 'yi_2_suffix',
    labelZh: '亿元 · 2位（带“亿元”）',
    labelEn: '100M · 2dp + 亿元',
    spec: { kind: 'number', scale: 100000000, decimals: 2, thousandsSep: true, suffix: '亿元' },
  },
  {
    id: 'pct_2',
    labelZh: '百分比 · 2位小数',
    labelEn: 'Percent · 2dp',
    spec: { kind: 'percent', decimals: 2 },
  },
  {
    id: 'date_cn',
    labelZh: '日期 · YYYY年MM月DD日',
    labelEn: 'Date · YYYY年MM月DD日',
    spec: { kind: 'date', pattern: 'YYYY年MM月DD日' },
  },
  {
    id: 'date_iso',
    labelZh: '日期 · YYYY-MM-DD',
    labelEn: 'Date · YYYY-MM-DD',
    spec: { kind: 'date', pattern: 'YYYY-MM-DD' },
  },
];

function matchPresetId(spec: ValueFormatterSpec): string {
  for (const preset of FORMATTER_PRESETS) {
    if (JSON.stringify(preset.spec) === JSON.stringify(spec)) {
      return preset.id;
    }
  }
  return '__custom__';
}

function buildFilledDocName(fileName: string): string {
  const dot = fileName.lastIndexOf('.');
  if (dot <= 0) return `${fileName}_filled.docx`;
  return `${fileName.slice(0, dot)}_filled${fileName.slice(dot)}`;
}

export const CrossFillWorkspace: React.FC<CrossFillWorkspaceProps> = ({
  t,
  locale,
  onToast,
}) => {
  const [channel, setChannel] = useState<Channel>(() => (isTauriRuntime() ? 'live' : 'offline'));
  const [loading, setLoading] = useState(false);
  const [running, setRunning] = useState(false);

  // Live channel state
  const [liveWbs, setLiveWbs] = useState<LiveWorkbookInfo[]>([]);
  const [liveDocs, setLiveDocs] = useState<LiveWordDocInfo[]>([]);
  const [selectedWbKey, setSelectedWbKey] = useState('');
  const [selectedDocKey, setSelectedDocKey] = useState('');
  const [liveExcelValues, setLiveExcelValues] = useState<ExcelNameValue[]>([]);
  const [liveWordSnap, setLiveWordSnap] = useState<LiveWordSnapshot | null>(null);

  // Offline channel state
  const [offlineExcelFile, setOfflineExcelFile] = useState<{
    fileName: string;
    values: ExcelNameValue[];
  } | null>(null);
  const [offlineDocFile, setOfflineDocFile] = useState<{
    fileName: string;
    filePath?: string;
    rawBytes: Uint8Array;
    analysis: DocxAnalysis;
  } | null>(null);

  // Shared mapping, options, selection & audit trail
  const [options, setOptions] = useState<CrossFillRecipeOptions>(DEFAULT_RECIPE_OPTIONS);
  const [manualMappings, setManualMappings] = useState<
    Map<string, { sourceName: string | null; formatter: ValueFormatterSpec }>
  >(() => new Map());
  const [selectionOverrides, setSelectionOverrides] = useState<Map<string, boolean>>(() => new Map());
  const [rowFilter, setRowFilter] = useState<RowFilter>('all');
  const [search, setSearch] = useState('');
  const [lastAudit, setLastAudit] = useState<{
    entries: CrossFillAuditEntry[];
    sourceWorkbook: string;
    targetDocument: string;
    channel: Channel;
  } | null>(null);

  const tableScrollRef = useRef<HTMLDivElement>(null);

  const makeWbKey = (w: LiveWorkbookInfo) => `${w.hostProgId}::${w.name}`;
  const makeDocKey = (d: LiveWordDocInfo) => `${d.hostProgId}::${d.name}`;

  const loadLiveExcel = useCallback(
    async (wb: LiveWorkbookInfo) => {
      const res = await liveReadNameValues(wb.hostProgId, wb.name);
      setLiveExcelValues(res.values);
    },
    [],
  );

  const loadLiveWord = useCallback(async (doc: LiveWordDocInfo) => {
    const snap = await wordGetSnapshot(doc.hostProgId, doc.name);
    setLiveWordSnap(snap);
  }, []);

  const refreshLiveHosts = useCallback(async () => {
    if (!isTauriRuntime()) return;
    setLoading(true);
    try {
      const [wbs, docs] = await Promise.all([
        liveListWorkbooks().catch(() => [] as LiveWorkbookInfo[]),
        wordListDocuments().catch(() => [] as LiveWordDocInfo[]),
      ]);
      setLiveWbs(wbs);
      setLiveDocs(docs);

      if (wbs.length > 0) {
        const chosenWb = wbs.find((w) => makeWbKey(w) === selectedWbKey) ?? wbs[0];
        setSelectedWbKey(makeWbKey(chosenWb));
        await loadLiveExcel(chosenWb);
      } else {
        setSelectedWbKey('');
        setLiveExcelValues([]);
      }

      if (docs.length > 0) {
        const chosenDoc = docs.find((d) => makeDocKey(d) === selectedDocKey) ?? docs[0];
        setSelectedDocKey(makeDocKey(chosenDoc));
        await loadLiveWord(chosenDoc);
      } else {
        setSelectedDocKey('');
        setLiveWordSnap(null);
      }
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    } finally {
      setLoading(false);
    }
  }, [selectedWbKey, selectedDocKey, loadLiveExcel, loadLiveWord, onToast]);

  useEffect(() => {
    if (channel === 'live' && isTauriRuntime()) {
      void refreshLiveHosts();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [channel]);

  const handlePickOfflineExcel = async () => {
    try {
      const files = await pickSpreadsheetFiles(false);
      const picked = files[0];
      if (!picked) return;
      if (getFileKind(picked.fileName) !== 'spreadsheet') {
        onToast(t.errMissingWorkbook, 'error');
        return;
      }
      setLoading(true);
      const res = await readWorkbookNameValuesAsync(picked.bytes, picked.fileName);
      setOfflineExcelFile({ fileName: picked.fileName, values: res.values });
      setSelectionOverrides(new Map());
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    } finally {
      setLoading(false);
    }
  };

  const handlePickOfflineWord = async () => {
    try {
      const files = await pickSpreadsheetFiles(false);
      const picked = files[0];
      if (!picked) return;
      if (getFileKind(picked.fileName) !== 'document') {
        onToast(t.errMissingDocument, 'error');
        return;
      }
      setLoading(true);
      const analysis = await analyzeDocxAsync(picked.bytes, picked.fileName, picked.filePath);
      setOfflineDocFile({
        fileName: picked.fileName,
        filePath: picked.filePath,
        rawBytes: picked.bytes,
        analysis,
      });
      setSelectionOverrides(new Map());
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    } finally {
      setLoading(false);
    }
  };

  const activeExcelValues: ExcelNameValue[] = useMemo(
    () => (channel === 'live' ? liveExcelValues : (offlineExcelFile?.values ?? [])),
    [channel, liveExcelValues, offlineExcelFile],
  );

  const activeBookmarks: TargetBookmarkDescriptor[] = useMemo(() => {
    if (channel === 'live') {
      if (!liveWordSnap) return [];
      return liveWordSnap.bookmarks
        .filter((b) => !b.isProtected && !b.isJunk)
        .map((b) => ({
          name: b.name,
          currentText: b.fullText,
          locationLabel: b.pageNumber ? `P.${b.pageNumber}` : '-',
          isTextEditable: true,
          isProtected: b.isProtected,
        }));
    }
    if (!offlineDocFile) return [];
    return offlineDocFile.analysis.bookmarks
      .filter((b) => !b.isProtected && !b.isJunk)
      .map((b) => ({
        name: b.name,
        currentText: b.fullText,
        locationLabel: b.partLabel,
        isTextEditable: b.isTextEditable,
        isProtected: b.isProtected,
      }));
  }, [channel, liveWordSnap, offlineDocFile]);

  const previewRows = useMemo(
    () => buildCrossFillPreview(activeBookmarks, activeExcelValues, manualMappings, options),
    [activeBookmarks, activeExcelValues, manualMappings, options],
  );

  const isRowSelectable = (row: CrossFillPreviewRow): boolean =>
    row.status === 'ready' ||
    row.status === 'unchanged' ||
    row.status === 'blocked-error' ||
    row.status === 'blocked-empty';

  const isRowSelected = useCallback(
    (row: CrossFillPreviewRow): boolean => {
      if (!isRowSelectable(row)) return false;
      const ov = selectionOverrides.get(row.bookmarkName);
      return ov !== undefined ? ov : row.defaultSelected;
    },
    [selectionOverrides],
  );

  const counts = useMemo(() => {
    let ready = 0;
    let blocked = 0;
    let unmatched = 0;
    let selected = 0;
    for (const r of previewRows) {
      if (r.status === 'ready') ready++;
      else if (r.status === 'unmatched') unmatched++;
      else if (r.status.startsWith('blocked-')) blocked++;
      if (isRowSelected(r)) selected++;
    }
    return { all: previewRows.length, ready, blocked, unmatched, selected };
  }, [previewRows, isRowSelected]);

  const filteredRows = useMemo(() => {
    let list = previewRows;
    if (rowFilter === 'ready') list = list.filter((r) => r.status === 'ready');
    else if (rowFilter === 'blocked') list = list.filter((r) => r.status.startsWith('blocked-'));
    else if (rowFilter === 'unmatched') list = list.filter((r) => r.status === 'unmatched');

    if (search.trim()) {
      const lower = search.trim().toLowerCase();
      list = list.filter(
        (r) =>
          r.bookmarkName.toLowerCase().includes(lower) ||
          (r.sourceName?.toLowerCase().includes(lower) ?? false) ||
          r.currentText.toLowerCase().includes(lower) ||
          r.formattedText.toLowerCase().includes(lower),
      );
    }
    return list;
  }, [previewRows, rowFilter, search]);

  const { virtualItems, paddingTop, paddingBottom } = useTableVirtualizer(
    filteredRows.length,
    tableScrollRef,
    52,
  );

  const updateRowMapping = (
    bookmarkName: string,
    patch: { sourceName?: string | null; formatter?: ValueFormatterSpec },
  ) => {
    setManualMappings((prev) => {
      const next = new Map(prev);
      const row = previewRows.find((r) => r.bookmarkName === bookmarkName);
      const cur = next.get(bookmarkName) ?? {
        sourceName: row?.sourceName ?? null,
        formatter: row?.formatter ?? DEFAULT_FORMATTER,
      };
      next.set(bookmarkName, {
        sourceName: patch.sourceName !== undefined ? patch.sourceName : cur.sourceName,
        formatter: patch.formatter !== undefined ? patch.formatter : cur.formatter,
      });
      return next;
    });
    setSelectionOverrides((prev) => {
      if (!prev.has(bookmarkName)) return prev;
      const next = new Map(prev);
      next.delete(bookmarkName);
      return next;
    });
  };

  const handleSaveRecipe = async () => {
    const mappings = previewRows
      .filter((r) => r.sourceName)
      .map((r) => ({
        bookmarkName: r.bookmarkName,
        sourceName: r.sourceName!,
        sourceScope: r.sourceValue?.scopeName,
        formatter: r.formatter,
      }));
    const recipe: CrossFillRecipe = {
      schemaVersion: 1,
      name: `${activeSourceName || 'Workbook'} -> ${activeTargetName || 'Document'}`,
      updatedAt: new Date().toISOString(),
      options,
      mappings,
    };
    try {
      const saved = await saveTextFile(
        serializeCrossFillRecipe(recipe),
        'fill-recipe.snm-map.json',
        'Recipe JSON',
        'json',
      );
      if (saved) onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleLoadRecipeFile = async (file: File) => {
    try {
      const text = await file.text();
      const recipe = parseCrossFillRecipe(text);
      setOptions(recipe.options);
      const nextMap = new Map<string, { sourceName: string | null; formatter: ValueFormatterSpec }>();
      for (const m of recipe.mappings) {
        nextMap.set(m.bookmarkName, { sourceName: m.sourceName, formatter: m.formatter });
      }
      setManualMappings(nextMap);
      setSelectionOverrides(new Map());
      onToast(
        fmt(t.crossFillRecipeLoaded, { name: recipe.name, n: recipe.mappings.length }),
        'success',
      );
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const activeSourceName =
    channel === 'live'
      ? (liveWbs.find((w) => makeWbKey(w) === selectedWbKey)?.name ?? '')
      : (offlineExcelFile?.fileName ?? '');
  const activeTargetName =
    channel === 'live'
      ? (liveWordSnap?.document.name ?? '')
      : (offlineDocFile?.fileName ?? '');

  const handleExecuteFill = async () => {
    const toFill = previewRows.filter((r) => isRowSelected(r));
    if (toFill.length === 0) return;

    setRunning(true);
    try {
      if (channel === 'live') {
        if (!liveWordSnap) return;
        const res = await wordBatchFillBookmarks(
          liveWordSnap.document.hostProgId,
          liveWordSnap.document.name,
          toFill.map((r) => ({ name: r.bookmarkName, text: r.formattedText })),
        );
        const resultByName = new Map(res.results.map((x) => [x.name, x]));
        const auditEntries: CrossFillAuditEntry[] = previewRows.map((r) => {
          const itemRes = resultByName.get(r.bookmarkName);
          if (!itemRes) {
            return {
              bookmarkName: r.bookmarkName,
              sourceName: r.sourceName ?? '',
              rawValue: r.sourceValue?.rawText ?? '',
              formatterLabel: describeFormatter(r.formatter, locale),
              oldText: r.currentText,
              newText: r.formattedText,
              outcome: 'skipped',
              note: r.reason ?? r.status,
            };
          }
          return {
            bookmarkName: r.bookmarkName,
            sourceName: r.sourceName ?? '',
            rawValue: r.sourceValue?.rawText ?? '',
            formatterLabel: describeFormatter(r.formatter, locale),
            oldText: r.currentText,
            newText: r.formattedText,
            outcome: itemRes.ok ? 'applied' : 'error',
            note: itemRes.error ?? undefined,
          };
        });
        setLastAudit({
          entries: auditEntries,
          sourceWorkbook: activeSourceName,
          targetDocument: activeTargetName,
          channel: 'live',
        });
        onToast(
          fmt(t.crossFillLiveDoneToast, { filled: res.filledCount, failed: res.failedCount }),
          res.failedCount > 0 ? 'info' : 'success',
        );
        await loadLiveWord(liveWordSnap.document);
        setSelectionOverrides(new Map());
      } else {
        if (!offlineDocFile) return;
        const fillMap = new Map(toFill.map((r) => [r.bookmarkName, r.formattedText]));
        const drafts = bookmarkEntriesToDrafts(offlineDocFile.analysis.bookmarks).map((d) =>
          fillMap.has(d.name) && d.isTextEditable ? { ...d, text: fillMap.get(d.name)! } : d,
        );
        const written = await writeDocxChangesAsync(offlineDocFile.rawBytes, { drafts });
        const suggested = buildFilledDocName(offlineDocFile.fileName);
        const savedPath = await saveOfficeBytes(
          written.bytes,
          suggested,
          offlineDocFile.filePath,
          {
            document: true,
            createBackupOnOverwrite: loadPreferences().createBackupOnOverwrite,
          },
        );
        if (!savedPath) return;

        const auditEntries: CrossFillAuditEntry[] = previewRows.map((r) => {
          const applied = fillMap.has(r.bookmarkName);
          return {
            bookmarkName: r.bookmarkName,
            sourceName: r.sourceName ?? '',
            rawValue: r.sourceValue?.rawText ?? '',
            formatterLabel: describeFormatter(r.formatter, locale),
            oldText: r.currentText,
            newText: r.formattedText,
            outcome: applied ? 'applied' : 'skipped',
            note: applied ? undefined : (r.reason ?? r.status),
          };
        });
        setLastAudit({
          entries: auditEntries,
          sourceWorkbook: activeSourceName,
          targetDocument: savedPath,
          channel: 'offline',
        });
        onToast(
          fmt(t.crossFillOfflineDoneToast, {
            file: savedPath,
            filled: written.summary.textFilledCount,
          }),
          'success',
        );
      }
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    } finally {
      setRunning(false);
    }
  };

  const handleExportAudit = async (format: 'md' | 'csv') => {
    if (!lastAudit) return;
    try {
      const content =
        format === 'md'
          ? buildCrossFillAuditMarkdown(lastAudit.entries, {
              sourceWorkbook: lastAudit.sourceWorkbook,
              targetDocument: lastAudit.targetDocument,
              channel: lastAudit.channel,
            })
          : buildCrossFillAuditCsv(lastAudit.entries, {
              sourceWorkbook: lastAudit.sourceWorkbook,
              targetDocument: lastAudit.targetDocument,
              channel: lastAudit.channel,
            });
      const saved = await saveTextFile(
        content,
        `cross-fill-reconciliation.${format}`,
        format === 'md' ? 'Markdown' : 'CSV',
        format,
      );
      if (saved) onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const renderStatusBadge = (row: CrossFillPreviewRow) => {
    switch (row.status) {
      case 'ready':
        return (
          <span className="inline-flex items-center gap-1 rounded-full bg-emerald-100 text-emerald-800 px-2 py-0.5 text-[10px] font-medium">
            <CheckCircle2 className="h-3 w-3" />
            {t.crossFillStatusReady}
          </span>
        );
      case 'unchanged':
        return (
          <span className="rounded-full bg-slate-100 text-slate-600 px-2 py-0.5 text-[10px] font-medium">
            {t.crossFillStatusUnchanged}
          </span>
        );
      case 'unmatched':
        return (
          <span className="rounded-full bg-slate-100 text-slate-400 px-2 py-0.5 text-[10px] font-medium">
            {t.crossFillStatusUnmatched}
          </span>
        );
      case 'blocked-error':
        return (
          <span
            title={row.reason}
            className="inline-flex items-center gap-1 rounded-full bg-rose-100 text-rose-700 px-2 py-0.5 text-[10px] font-medium"
          >
            <AlertTriangle className="h-3 w-3" />
            {t.crossFillStatusBlockedError}
          </span>
        );
      case 'blocked-empty':
        return (
          <span
            title={row.reason}
            className="inline-flex items-center gap-1 rounded-full bg-amber-100 text-amber-800 px-2 py-0.5 text-[10px] font-medium"
          >
            <AlertTriangle className="h-3 w-3" />
            {t.crossFillStatusBlockedEmpty}
          </span>
        );
      case 'blocked-unavailable':
        return (
          <span
            title={row.reason}
            className="inline-flex items-center gap-1 rounded-full bg-orange-100 text-orange-800 px-2 py-0.5 text-[10px] font-medium"
          >
            <AlertTriangle className="h-3 w-3" />
            {t.crossFillStatusBlockedUnavailable}
          </span>
        );
      case 'blocked-readonly':
        return (
          <span
            title={row.reason}
            className="inline-flex items-center gap-1 rounded-full bg-indigo-100 text-indigo-700 px-2 py-0.5 text-[10px] font-medium"
          >
            <Lock className="h-3 w-3" />
            {t.crossFillStatusBlockedReadonly}
          </span>
        );
    }
  };

  const hasBothEndpoints =
    channel === 'live'
      ? Boolean(selectedWbKey && liveWordSnap)
      : Boolean(offlineExcelFile && offlineDocFile);

  return (
    <div className="flex flex-col h-full min-h-0 bg-slate-50">
      {/* Top Channel Selector + Source/Target Picker Bar */}
      <div className="shrink-0 bg-white border-b border-slate-200 px-5 py-3 space-y-2.5">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="inline-flex rounded-lg bg-slate-100 p-0.5 border border-slate-200">
            {isTauriRuntime() && (
              <button
                type="button"
                onClick={() => setChannel('live')}
                className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition ${
                  channel === 'live'
                    ? 'bg-emerald-600 text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Radio className="h-3.5 w-3.5" />
                {t.crossFillChannelLive}
              </button>
            )}
            <button
              type="button"
              onClick={() => setChannel('offline')}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition ${
                channel === 'offline'
                  ? 'bg-blue-600 text-white shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <FolderUp className="h-3.5 w-3.5" />
              {t.crossFillChannelOffline}
            </button>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <label className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer">
              <Upload className="h-3.5 w-3.5" />
              <span>{t.crossFillLoadRecipe}</span>
              <input
                type="file"
                accept=".json,.snm-map.json"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) void handleLoadRecipeFile(f);
                  e.target.value = '';
                }}
              />
            </label>

            <button
              type="button"
              disabled={previewRows.length === 0}
              onClick={() => void handleSaveRecipe()}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40"
            >
              <Save className="h-3.5 w-3.5" />
              {t.crossFillSaveRecipe}
            </button>

            <button
              type="button"
              disabled={!hasBothEndpoints || counts.selected === 0 || running}
              onClick={() => void handleExecuteFill()}
              className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3.5 py-1.5 text-xs font-semibold text-white shadow-xs hover:bg-emerald-700 disabled:opacity-40 disabled:cursor-not-allowed"
            >
              {channel === 'live' ? (
                <Play className="h-3.5 w-3.5" />
              ) : (
                <Download className="h-3.5 w-3.5" />
              )}
              {channel === 'live' ? t.crossFillRunLiveBtn : t.crossFillRunOfflineBtn} (
              {counts.selected})
            </button>
          </div>
        </div>

        {/* Source Excel -> Target Word Selectors */}
        <div className="flex flex-wrap items-center gap-2.5 text-xs">
          {channel === 'live' ? (
            <>
              <div className="flex items-center gap-2 flex-1 min-w-[220px]">
                <FileSpreadsheet className="h-4 w-4 text-emerald-600 shrink-0" />
                <span className="text-slate-500 shrink-0">{t.crossFillSourceExcel}:</span>
                <select
                  value={selectedWbKey}
                  onChange={(e) => {
                    const key = e.target.value;
                    setSelectedWbKey(key);
                    const wb = liveWbs.find((w) => makeWbKey(w) === key);
                    if (wb) void loadLiveExcel(wb);
                  }}
                  className="flex-1 min-w-0 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-900"
                >
                  {liveWbs.length === 0 ? (
                    <option value="">{t.crossFillNoLiveExcel}</option>
                  ) : (
                    liveWbs.map((w) => (
                      <option key={makeWbKey(w)} value={makeWbKey(w)}>
                        [{w.hostLabel}] {w.name}
                      </option>
                    ))
                  )}
                </select>
              </div>

              <ArrowRight className="h-4 w-4 text-slate-400 shrink-0" />

              <div className="flex items-center gap-2 flex-1 min-w-[220px]">
                <FileText className="h-4 w-4 text-blue-600 shrink-0" />
                <span className="text-slate-500 shrink-0">{t.crossFillTargetWord}:</span>
                <select
                  value={selectedDocKey}
                  onChange={(e) => {
                    const key = e.target.value;
                    setSelectedDocKey(key);
                    const doc = liveDocs.find((d) => makeDocKey(d) === key);
                    if (doc) void loadLiveWord(doc);
                  }}
                  className="flex-1 min-w-0 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-900"
                >
                  {liveDocs.length === 0 ? (
                    <option value="">{t.crossFillNoLiveWord}</option>
                  ) : (
                    liveDocs.map((d) => (
                      <option key={makeDocKey(d)} value={makeDocKey(d)}>
                        [{d.hostLabel}] {d.name}
                      </option>
                    ))
                  )}
                </select>
              </div>

              <button
                type="button"
                disabled={loading}
                onClick={() => void refreshLiveHosts()}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <RefreshCw className={`h-3.5 w-3.5 ${loading ? 'animate-spin' : ''}`} />
                {t.liveRefresh}
              </button>
            </>
          ) : (
            <>
              <button
                type="button"
                onClick={() => void handlePickOfflineExcel()}
                className="flex-1 min-w-[220px] inline-flex items-center justify-between gap-2 rounded-lg border border-emerald-300 bg-emerald-50/50 px-3 py-1.5 text-xs font-medium text-emerald-900 hover:bg-emerald-50"
              >
                <span className="inline-flex items-center gap-1.5 truncate">
                  <FileSpreadsheet className="h-4 w-4 text-emerald-600 shrink-0" />
                  <span className="truncate">
                    {offlineExcelFile
                      ? `${offlineExcelFile.fileName} (${offlineExcelFile.values.length})`
                      : t.crossFillPickExcel}
                  </span>
                </span>
                <Upload className="h-3.5 w-3.5 shrink-0 text-emerald-600" />
              </button>

              <ArrowRight className="h-4 w-4 text-slate-400 shrink-0" />

              <button
                type="button"
                onClick={() => void handlePickOfflineWord()}
                className="flex-1 min-w-[220px] inline-flex items-center justify-between gap-2 rounded-lg border border-blue-300 bg-blue-50/50 px-3 py-1.5 text-xs font-medium text-blue-900 hover:bg-blue-50"
              >
                <span className="inline-flex items-center gap-1.5 truncate">
                  <FileText className="h-4 w-4 text-blue-600 shrink-0" />
                  <span className="truncate">
                    {offlineDocFile
                      ? `${offlineDocFile.fileName} (${offlineDocFile.analysis.bookmarks.length})`
                      : t.crossFillPickWord}
                  </span>
                </span>
                <Upload className="h-3.5 w-3.5 shrink-0 text-blue-600" />
              </button>
            </>
          )}
        </div>
      </div>

      {/* Audit Trail Banner after execution */}
      {lastAudit && (
        <div className="shrink-0 bg-emerald-50 border-b border-emerald-200 px-5 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-emerald-950">
          <div className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />
            <span>
              {fmt(t.crossFillAuditBanner, {
                applied: lastAudit.entries.filter((e) => e.outcome === 'applied').length,
                skipped: lastAudit.entries.filter((e) => e.outcome !== 'applied').length,
              })}
            </span>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => void handleExportAudit('md')}
              className="rounded-md border border-emerald-300 bg-white px-2.5 py-1 text-[11px] font-medium text-emerald-800 hover:bg-emerald-100"
            >
              {t.crossFillExportAuditMd}
            </button>
            <button
              type="button"
              onClick={() => void handleExportAudit('csv')}
              className="rounded-md border border-emerald-300 bg-white px-2.5 py-1 text-[11px] font-medium text-emerald-800 hover:bg-emerald-100"
            >
              {t.crossFillExportAuditCsv}
            </button>
          </div>
        </div>
      )}

      {/* Safety Options + Filter Pills + Search */}
      <div className="shrink-0 bg-slate-50/90 border-b border-slate-200 px-5 py-2 flex flex-wrap items-center justify-between gap-2.5 text-xs">
        <div className="flex items-center gap-1.5 flex-wrap">
          {(
            [
              ['all', t.filterAll, counts.all],
              ['ready', t.crossFillFilterReady, counts.ready],
              ['blocked', t.crossFillFilterBlocked, counts.blocked],
              ['unmatched', t.crossFillFilterUnmatched, counts.unmatched],
            ] as const
          ).map(([k, label, cnt]) => (
            <button
              key={k}
              type="button"
              onClick={() => setRowFilter(k)}
              className={`inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 text-xs font-medium border transition ${
                rowFilter === k
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-200 hover:border-slate-300'
              }`}
            >
              <span>{label}</span>
              <span className={rowFilter === k ? 'text-slate-300' : 'text-slate-400'}>{cnt}</span>
            </button>
          ))}
        </div>

        <div className="flex items-center gap-3 flex-wrap">
          <label className="inline-flex items-center gap-1.5 cursor-pointer select-none text-slate-700">
            <input
              type="checkbox"
              checked={options.autoMatchByName}
              onChange={(e) => setOptions((o) => ({ ...o, autoMatchByName: e.target.checked }))}
              className="h-3.5 w-3.5 rounded border-slate-300 text-emerald-600"
            />
            <span>{t.crossFillAutoMatch}</span>
          </label>
          <label className="inline-flex items-center gap-1.5 cursor-pointer select-none text-slate-700">
            <input
              type="checkbox"
              checked={options.blockErrorValues}
              onChange={(e) => setOptions((o) => ({ ...o, blockErrorValues: e.target.checked }))}
              className="h-3.5 w-3.5 rounded border-slate-300 text-rose-600"
            />
            <span>{t.crossFillBlockErrors}</span>
          </label>
          <label className="inline-flex items-center gap-1.5 cursor-pointer select-none text-slate-700">
            <input
              type="checkbox"
              checked={options.blockEmptyValues}
              onChange={(e) => setOptions((o) => ({ ...o, blockEmptyValues: e.target.checked }))}
              className="h-3.5 w-3.5 rounded border-slate-300 text-amber-600"
            />
            <span>{t.crossFillBlockEmpty}</span>
          </label>

          <div className="relative">
            <Search className="h-3.5 w-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t.docxSearchPlaceholder}
              className="w-48 rounded-lg border border-slate-200 bg-white pl-8 pr-3 py-1 text-xs focus:border-emerald-500 focus:outline-none"
            />
          </div>
        </div>
      </div>

      {/* Main Mapping & Diff Preview Table */}
      <div ref={tableScrollRef} className="flex-1 min-h-0 overflow-auto bg-white">
        {!hasBothEndpoints ? (
          <div className="h-full flex items-center justify-center p-10">
            <div className="max-w-lg text-center space-y-3">
              <div className="mx-auto h-14 w-14 rounded-2xl bg-emerald-50 border border-emerald-200 flex items-center justify-center">
                <ArrowRightLeft className="h-7 w-7 text-emerald-600" />
              </div>
              <h3 className="text-sm font-semibold text-slate-900">{t.modeCrossFill}</h3>
              <p className="text-xs text-slate-500 leading-relaxed">{t.crossFillEmptyGuide}</p>
            </div>
          </div>
        ) : (
          <table className="w-full text-left border-collapse">
            <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600 uppercase tracking-wider">
              <tr>
                <th className="w-9 px-3 py-2.5">
                  <input
                    type="checkbox"
                    checked={
                      filteredRows.some(isRowSelectable) &&
                      filteredRows.filter(isRowSelectable).every(isRowSelected)
                    }
                    onChange={() => {
                      const selectable = filteredRows.filter(isRowSelectable);
                      const allChecked =
                        selectable.length > 0 && selectable.every(isRowSelected);
                      setSelectionOverrides((prev) => {
                        const next = new Map(prev);
                        for (const r of selectable) {
                          next.set(r.bookmarkName, !allChecked);
                        }
                        return next;
                      });
                    }}
                    className="h-3.5 w-3.5 rounded border-slate-300 text-emerald-600"
                  />
                </th>
                <th className="px-3 py-2.5 w-44">{t.crossFillColBookmark}</th>
                <th className="px-3 py-2.5 w-52">{t.crossFillColSource}</th>
                <th className="px-3 py-2.5 w-36">{t.crossFillColRaw}</th>
                <th className="px-3 py-2.5 w-48">{t.crossFillColFormatter}</th>
                <th className="px-3 py-2.5">{t.crossFillColDiff}</th>
                <th className="px-3 py-2.5 w-32">{t.crossFillColStatus}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-16 text-center text-slate-400">
                    {t.docxNoMatchingBookmarks}
                  </td>
                </tr>
              ) : (
                <>
                  {paddingTop > 0 && (
                    <tr aria-hidden="true">
                      <td colSpan={7} style={{ height: paddingTop, padding: 0, border: 0 }} />
                    </tr>
                  )}
                  {virtualItems.map((vItem) => {
                    const row = filteredRows[vItem.index];
                    const checked = isRowSelected(row);
                    const selectable = isRowSelectable(row);
                    const presetId = matchPresetId(row.formatter);
                    return (
                      <tr
                        key={row.bookmarkName}
                        className={checked ? 'bg-emerald-50/40' : 'hover:bg-slate-50/70'}
                      >
                        <td className="px-3 py-2">
                          <input
                            type="checkbox"
                            disabled={!selectable}
                            checked={checked}
                            onChange={(e) => {
                              const val = e.target.checked;
                              setSelectionOverrides((prev) => {
                                const next = new Map(prev);
                                next.set(row.bookmarkName, val);
                                return next;
                              });
                            }}
                            className="h-3.5 w-3.5 rounded border-slate-300 text-emerald-600 disabled:opacity-35"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <div className="font-mono font-medium text-slate-900 truncate max-w-[170px] select-text">
                            {row.bookmarkName}
                          </div>
                          <div className="text-[10px] text-slate-400">{row.locationLabel}</div>
                        </td>
                        <td className="px-3 py-2">
                          <select
                            value={row.sourceName ?? ''}
                            onChange={(e) =>
                              updateRowMapping(row.bookmarkName, {
                                sourceName: e.target.value || null,
                              })
                            }
                            className="w-full rounded border border-slate-200 bg-white px-2 py-1 text-xs font-mono text-slate-800 focus:border-emerald-500 focus:outline-none"
                          >
                            <option value="">{t.crossFillUnmapped}</option>
                            {activeExcelValues.map((v) => (
                              <option key={v.id} value={v.name}>
                                {v.name}
                                {v.scopeName !== 'Workbook' ? ` (${v.scopeName})` : ''}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="px-3 py-2 font-mono text-[11px] text-slate-600 max-w-[140px] truncate select-text">
                          {row.sourceValue ? (
                            row.sourceValue.displayText || row.sourceValue.rawText || (
                              <span className="text-slate-400 italic">{row.sourceValue.kind}</span>
                            )
                          ) : (
                            <span className="text-slate-300">-</span>
                          )}
                        </td>
                        <td className="px-3 py-2">
                          <select
                            value={presetId}
                            disabled={!row.sourceName}
                            onChange={(e) => {
                              const found = FORMATTER_PRESETS.find((p) => p.id === e.target.value);
                              if (found) {
                                updateRowMapping(row.bookmarkName, { formatter: found.spec });
                              }
                            }}
                            className="w-full rounded border border-slate-200 bg-white px-2 py-1 text-xs text-slate-700 disabled:opacity-40"
                          >
                            {presetId === '__custom__' && (
                              <option value="__custom__">
                                {describeFormatter(row.formatter, locale)}
                              </option>
                            )}
                            {FORMATTER_PRESETS.map((p) => (
                              <option key={p.id} value={p.id}>
                                {locale === 'zh' ? p.labelZh : p.labelEn}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="px-3 py-2 max-w-[300px]">
                          <div className="flex items-center gap-1.5 text-[11px] font-mono truncate select-text">
                            <span className="text-slate-400 line-through truncate max-w-[120px]">
                              {row.currentText || t.docxEmptyAnchor}
                            </span>
                            <ArrowRight className="h-3 w-3 text-slate-400 shrink-0" />
                            <span
                              className={`truncate font-semibold ${
                                row.status === 'ready'
                                  ? 'text-emerald-700'
                                  : row.status === 'blocked-error'
                                    ? 'text-rose-700'
                                    : 'text-slate-600'
                              }`}
                            >
                              {row.formattedText || '-'}
                            </span>
                          </div>
                        </td>
                        <td className="px-3 py-2">{renderStatusBadge(row)}</td>
                      </tr>
                    );
                  })}
                  {paddingBottom > 0 && (
                    <tr aria-hidden="true">
                      <td colSpan={7} style={{ height: paddingBottom, padding: 0, border: 0 }} />
                    </tr>
                  )}
                </>
              )}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
};
