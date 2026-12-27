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
  type ManualCrossFillMapping,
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
  const [manualMappings, setManualMappings] = useState<Map<string, ManualCrossFillMapping>>(
    () => new Map(),
  );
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
          isTextEditable: !b.isCrossStructure,
          isProtected: b.isProtected,
          structureWarning: b.structureWarning,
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
    patch: {
      sourceName?: string | null;
      sourceId?: string | null;
      sourceScope?: string;
      formatter?: ValueFormatterSpec;
    },
  ) => {
    setManualMappings((prev) => {
      const next = new Map(prev);
      const row = previewRows.find((r) => r.bookmarkName === bookmarkName);
      const cur = next.get(bookmarkName) ?? {
        sourceName: row?.sourceName ?? null,
        sourceId: row?.sourceValue?.id ?? null,
        sourceScope: row?.sourceValue?.scopeName,
        formatter: row?.formatter ?? DEFAULT_FORMATTER,
      };
      next.set(bookmarkName, {
        sourceName: patch.sourceName !== undefined ? patch.sourceName : cur.sourceName,
        sourceId: patch.sourceId !== undefined ? patch.sourceId : cur.sourceId,
        sourceScope: patch.sourceScope !== undefined ? patch.sourceScope : cur.sourceScope,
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
        sourceId: r.sourceValue?.id,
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
      const nextMap = new Map<string, ManualCrossFillMapping>();
      for (const m of recipe.mappings) {
        nextMap.set(m.bookmarkName, {
          sourceName: m.sourceName,
          sourceId: m.sourceId,
          sourceScope: m.sourceScope,
          formatter: m.formatter,
        });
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
          <span className="aw-badge aw-badge-ok">
            <CheckCircle2 className="h-3 w-3" />
            {t.crossFillStatusReady}
          </span>
        );
      case 'unchanged':
        return <span className="aw-badge aw-badge-neutral">{t.crossFillStatusUnchanged}</span>;
      case 'unmatched':
        return <span className="aw-badge aw-badge-neutral opacity-75">{t.crossFillStatusUnmatched}</span>;
      case 'blocked-error':
        return (
          <span title={row.reason} className="aw-badge aw-badge-danger">
            <AlertTriangle className="h-3 w-3" />
            {t.crossFillStatusBlockedError}
          </span>
        );
      case 'blocked-empty':
        return (
          <span title={row.reason} className="aw-badge aw-badge-warn">
            <AlertTriangle className="h-3 w-3" />
            {t.crossFillStatusBlockedEmpty}
          </span>
        );
      case 'blocked-unavailable':
        return (
          <span title={row.reason} className="aw-badge aw-badge-orange">
            <AlertTriangle className="h-3 w-3" />
            {t.crossFillStatusBlockedUnavailable}
          </span>
        );
      case 'blocked-readonly':
        return (
          <span title={row.reason} className="aw-badge aw-badge-info">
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
    <div className="flex flex-col h-full min-h-0 bg-canvas">
      {/* Compact Channel Selector + Source/Target Pipeline Bar */}
      <div className="shrink-0 bg-surface border-b border-hairline px-4 py-2 space-y-2">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="inline-flex rounded-lg bg-subtle p-0.5 border border-hairline">
            {isTauriRuntime() && (
              <button
                type="button"
                onClick={() => setChannel('live')}
                className={`inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium transition cursor-pointer whitespace-nowrap border ${
                  channel === 'live'
                    ? 'bg-surface text-ink border-hairline shadow-2xs font-semibold'
                    : 'text-ink-muted hover:text-ink border-transparent'
                }`}
              >
                <Radio className={`h-3.5 w-3.5 shrink-0 ${channel === 'live' ? 'text-accent-text' : ''}`} />
                {t.crossFillChannelLive}
              </button>
            )}
            <button
              type="button"
              onClick={() => setChannel('offline')}
              className={`inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium transition cursor-pointer whitespace-nowrap border ${
                channel === 'offline'
                  ? 'bg-surface text-ink border-hairline shadow-2xs font-semibold'
                  : 'text-ink-muted hover:text-ink border-transparent'
              }`}
            >
              <FolderUp className={`h-3.5 w-3.5 shrink-0 ${channel === 'offline' ? 'text-accent-text' : ''}`} />
              {t.crossFillChannelOffline}
            </button>
          </div>

          <div className="flex items-center gap-1.5 flex-wrap">
            <label className="aw-btn cursor-pointer">
              <Upload className="h-3.5 w-3.5 text-ink-muted" />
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
              className="aw-btn"
            >
              <Save className="h-3.5 w-3.5 text-ink-muted" />
              {t.crossFillSaveRecipe}
            </button>

            <button
              type="button"
              disabled={!hasBothEndpoints || counts.selected === 0 || running}
              onClick={() => void handleExecuteFill()}
              className="aw-btn aw-btn-primary"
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

        {/* Source Excel -> Target Word Pipeline Bar */}
        <div className="rounded-lg bg-inset border border-hairline px-2.5 py-1.5 flex flex-wrap items-center gap-2 text-xs">
          {channel === 'live' ? (
            <>
              <div className="flex items-center gap-1.5 flex-1 min-w-[210px]">
                <FileSpreadsheet
                  className="h-4 w-4 shrink-0"
                  style={{ color: 'var(--sheet-icon)' }}
                />
                <span className="text-ink-muted shrink-0 font-medium">{t.crossFillSourceExcel}</span>
                <select
                  value={selectedWbKey}
                  onChange={(e) => {
                    const key = e.target.value;
                    setSelectedWbKey(key);
                    const wb = liveWbs.find((w) => makeWbKey(w) === key);
                    if (wb) void loadLiveExcel(wb);
                  }}
                  className="aw-select h-[28px] flex-1 min-w-0 px-2 font-medium"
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

              <span className="h-5 w-5 rounded-full bg-surface border border-hairline flex items-center justify-center shrink-0">
                <ArrowRight className="h-3 w-3 text-ink-muted" />
              </span>

              <div className="flex items-center gap-1.5 flex-1 min-w-[210px]">
                <FileText className="h-4 w-4 shrink-0" style={{ color: 'var(--doc-icon)' }} />
                <span className="text-ink-muted shrink-0 font-medium">{t.crossFillTargetWord}</span>
                <select
                  value={selectedDocKey}
                  onChange={(e) => {
                    const key = e.target.value;
                    setSelectedDocKey(key);
                    const doc = liveDocs.find((d) => makeDocKey(d) === key);
                    if (doc) void loadLiveWord(doc);
                  }}
                  className="aw-select h-[28px] flex-1 min-w-0 px-2 font-medium"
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
                className="aw-btn shrink-0"
              >
                <RefreshCw className={`h-3.5 w-3.5 text-ink-muted ${loading ? 'animate-spin' : ''}`} />
                {t.liveRefresh}
              </button>
            </>
          ) : (
            <>
              <button
                type="button"
                onClick={() => void handlePickOfflineExcel()}
                title={offlineExcelFile?.fileName ?? t.crossFillPickExcel}
                className="aw-btn flex-1 min-w-[220px] justify-between h-[30px]"
              >
                <span className="inline-flex items-center gap-1.5 min-w-0">
                  <FileSpreadsheet
                    className="h-3.5 w-3.5 shrink-0"
                    style={{ color: 'var(--sheet-icon)' }}
                  />
                  <span className="truncate font-medium text-ink">
                    {offlineExcelFile ? offlineExcelFile.fileName : t.crossFillPickExcel}
                  </span>
                </span>
                <span className="inline-flex items-center gap-1.5 shrink-0">
                  {offlineExcelFile && (
                    <span className="aw-badge aw-badge-ok tabular-nums">
                      {offlineExcelFile.values.length}
                    </span>
                  )}
                  <Upload className="h-3.5 w-3.5 text-ink-muted" />
                </span>
              </button>

              <span className="h-5 w-5 rounded-full bg-surface border border-hairline flex items-center justify-center shrink-0">
                <ArrowRight className="h-3 w-3 text-ink-muted" />
              </span>

              <button
                type="button"
                onClick={() => void handlePickOfflineWord()}
                title={offlineDocFile?.fileName ?? t.crossFillPickWord}
                className="aw-btn flex-1 min-w-[220px] justify-between h-[30px]"
              >
                <span className="inline-flex items-center gap-1.5 min-w-0">
                  <FileText className="h-3.5 w-3.5 shrink-0" style={{ color: 'var(--doc-icon)' }} />
                  <span className="truncate font-medium text-ink">
                    {offlineDocFile ? offlineDocFile.fileName : t.crossFillPickWord}
                  </span>
                </span>
                <span className="inline-flex items-center gap-1.5 shrink-0">
                  {offlineDocFile && (
                    <span className="aw-badge aw-badge-info tabular-nums">
                      {offlineDocFile.analysis.bookmarks.length}
                    </span>
                  )}
                  <Upload className="h-3.5 w-3.5 text-ink-muted" />
                </span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* Audit Trail Banner after execution */}
      {lastAudit && (
        <div
          className="shrink-0 border-b px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 text-xs"
          style={{
            backgroundColor: 'var(--status-ok-bg)',
            borderColor: 'var(--status-ok-border)',
            color: 'var(--status-ok-text)',
          }}
        >
          <div className="flex items-center gap-2 min-w-0">
            <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
            <span className="truncate">
              {fmt(t.crossFillAuditBanner, {
                applied: lastAudit.entries.filter((e) => e.outcome === 'applied').length,
                skipped: lastAudit.entries.filter((e) => e.outcome !== 'applied').length,
              })}
            </span>
          </div>
          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => void handleExportAudit('md')}
              className="aw-btn h-6 text-[11px]"
            >
              {t.crossFillExportAuditMd}
            </button>
            <button
              type="button"
              onClick={() => void handleExportAudit('csv')}
              className="aw-btn h-6 text-[11px]"
            >
              {t.crossFillExportAuditCsv}
            </button>
          </div>
        </div>
      )}

      {/* Filter Pills + Safety Options + Search */}
      <div className="shrink-0 bg-subtle/70 border-b border-hairline px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 text-xs">
        <div className="flex items-center gap-1 flex-wrap">
          {(
            [
              ['all', t.filterAll, counts.all, undefined],
              ['ready', t.crossFillFilterReady, counts.ready, 'var(--status-ok-dot)'],
              ['blocked', t.crossFillFilterBlocked, counts.blocked, 'var(--status-danger-dot)'],
              ['unmatched', t.crossFillFilterUnmatched, counts.unmatched, 'var(--text-faint)'],
            ] as const
          ).map(([k, label, cnt, dotVar]) => (
            <button
              key={k}
              type="button"
              onClick={() => setRowFilter(k)}
              className={`inline-flex items-center gap-1.5 rounded-md px-2 py-1 text-[11.5px] font-medium border transition cursor-pointer whitespace-nowrap ${
                rowFilter === k
                  ? 'bg-accent-soft text-accent-text border-accent-border'
                  : 'bg-surface text-ink-secondary border-hairline hover:border-strong hover:text-ink'
              }`}
            >
              {dotVar && (
                <span
                  className="h-1.5 w-1.5 rounded-full shrink-0"
                  style={{ backgroundColor: dotVar }}
                />
              )}
              <span>{label}</span>
              <span className="text-[11px] tabular-nums text-ink-muted">{cnt}</span>
            </button>
          ))}
        </div>

        <div className="flex items-center gap-2.5 flex-wrap">
          <div className="flex items-center gap-2.5 flex-wrap text-[11.5px]">
            <label className="inline-flex items-center gap-1.5 cursor-pointer select-none text-ink-secondary whitespace-nowrap">
              <input
                type="checkbox"
                checked={options.autoMatchByName}
                onChange={(e) => setOptions((o) => ({ ...o, autoMatchByName: e.target.checked }))}
                className="h-3.5 w-3.5 rounded"
              />
              <span>{t.crossFillAutoMatch}</span>
            </label>
            <label className="inline-flex items-center gap-1.5 cursor-pointer select-none text-ink-secondary whitespace-nowrap">
              <input
                type="checkbox"
                checked={options.blockErrorValues}
                onChange={(e) => setOptions((o) => ({ ...o, blockErrorValues: e.target.checked }))}
                className="h-3.5 w-3.5 rounded"
              />
              <span>{t.crossFillBlockErrors}</span>
            </label>
            <label className="inline-flex items-center gap-1.5 cursor-pointer select-none text-ink-secondary whitespace-nowrap">
              <input
                type="checkbox"
                checked={options.blockEmptyValues}
                onChange={(e) => setOptions((o) => ({ ...o, blockEmptyValues: e.target.checked }))}
                className="h-3.5 w-3.5 rounded"
              />
              <span>{t.crossFillBlockEmpty}</span>
            </label>
          </div>

          <div className="hidden lg:block h-4 w-px bg-hairline shrink-0" />

          <div className="relative">
            <Search className="h-3.5 w-3.5 text-ink-faint absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t.docxSearchPlaceholder}
              className="aw-input h-[28px] w-40 xl:w-52 pl-8 pr-2.5"
            />
          </div>
        </div>
      </div>

      {/* Main Mapping & Diff Preview Table */}
      <div ref={tableScrollRef} className="flex-1 min-h-0 overflow-auto bg-surface">
        {!hasBothEndpoints ? (
          <div className="h-full flex items-center justify-center p-6 bg-canvas">
            <div className="max-w-md w-full rounded-xl border border-hairline bg-surface p-6 text-center">
              <div className="rounded-lg border border-dashed border-strong bg-inset/60 px-5 py-6 space-y-2.5">
                <div className="mx-auto h-10 w-10 rounded-lg bg-accent-soft border border-accent-border flex items-center justify-center">
                  <ArrowRightLeft className="h-5 w-5 text-accent-text" />
                </div>
                <h3 className="text-[14px] font-semibold text-ink">{t.modeCrossFill}</h3>
                <p className="text-xs text-ink-muted leading-relaxed">{t.crossFillEmptyGuide}</p>
                {channel === 'offline' && (
                  <div className="pt-2 flex flex-wrap items-center justify-center gap-2">
                    <button
                      type="button"
                      onClick={() => void handlePickOfflineExcel()}
                      className={`aw-btn h-8 px-3 ${!offlineExcelFile ? 'aw-btn-primary' : ''}`}
                    >
                      <FileSpreadsheet className="h-3.5 w-3.5" />
                      {offlineExcelFile ? offlineExcelFile.fileName : t.crossFillPickExcel}
                    </button>
                    <button
                      type="button"
                      onClick={() => void handlePickOfflineWord()}
                      className={`aw-btn h-8 px-3 ${offlineExcelFile && !offlineDocFile ? 'aw-btn-primary' : ''}`}
                    >
                      <FileText className="h-3.5 w-3.5" />
                      {offlineDocFile ? offlineDocFile.fileName : t.crossFillPickWord}
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>
        ) : (
          <table className="w-full min-w-[880px] text-left border-collapse">
            <thead className="aw-table-head">
              <tr>
                <th className="w-9 px-3 py-2">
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
                    className="h-3.5 w-3.5 rounded"
                  />
                </th>
                <th className="px-3 py-2 w-[15%] min-w-[136px] whitespace-nowrap">{t.crossFillColBookmark}</th>
                <th className="px-3 py-2 w-[18%] min-w-[155px] whitespace-nowrap">{t.crossFillColSource}</th>
                <th className="px-3 py-2 w-[11%] min-w-[96px] whitespace-nowrap">{t.crossFillColRaw}</th>
                <th className="px-3 py-2 w-[16%] min-w-[148px] whitespace-nowrap">{t.crossFillColFormatter}</th>
                <th className="px-3 py-2 min-w-[200px] whitespace-nowrap">{t.crossFillColDiff}</th>
                <th className="px-3 py-2 w-[112px] whitespace-nowrap">{t.crossFillColStatus}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-border-subtle text-xs">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-16 text-center text-ink-faint">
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
                    const rawDisplay = row.sourceValue
                      ? row.sourceValue.displayText || row.sourceValue.rawText || row.sourceValue.kind
                      : '-';
                    return (
                      <tr
                        key={row.bookmarkName}
                        className={`transition-colors ${
                          checked ? 'aw-row-active' : 'hover:bg-subtle/50'
                        }`}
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
                            className="h-3.5 w-3.5 rounded disabled:opacity-35"
                          />
                        </td>
                        <td className="px-3 py-2 max-w-[180px]">
                          <div
                            className="font-mono font-medium text-ink truncate select-text"
                            title={row.bookmarkName}
                          >
                            {row.bookmarkName}
                          </div>
                          <div className="text-[10.5px] text-ink-faint truncate" title={row.locationLabel}>
                            {row.locationLabel}
                          </div>
                        </td>
                        <td className="px-3 py-2">
                          <select
                            value={row.sourceValue?.id ?? ''}
                            onChange={(e) => {
                              const pickedId = e.target.value;
                              if (!pickedId) {
                                updateRowMapping(row.bookmarkName, {
                                  sourceName: null,
                                  sourceId: null,
                                  sourceScope: undefined,
                                });
                                return;
                              }
                              const picked = activeExcelValues.find((v) => v.id === pickedId);
                              updateRowMapping(row.bookmarkName, {
                                sourceName: picked?.name ?? null,
                                sourceId: picked?.id ?? null,
                                sourceScope: picked?.scopeName,
                              });
                            }}
                            className="aw-select w-full px-2 py-1 text-xs font-mono"
                          >
                            <option value="">{t.crossFillUnmapped}</option>
                            {activeExcelValues.map((v) => (
                              <option key={v.id} value={v.id}>
                                {v.name}
                                {v.scopeName !== 'Workbook' ? ` (${v.scopeName})` : ''}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td
                          className="px-3 py-2 font-mono text-[11px] text-ink-muted max-w-[130px] truncate select-text tabular-nums"
                          title={rawDisplay}
                        >
                          {row.sourceValue ? (
                            row.sourceValue.displayText || row.sourceValue.rawText || (
                              <span className="text-ink-faint italic">{row.sourceValue.kind}</span>
                            )
                          ) : (
                            <span className="text-ink-faint">-</span>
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
                            className="aw-select w-full px-2 py-1 text-xs disabled:opacity-40"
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
                        <td className="px-3 py-2 max-w-[320px]">
                          <div className="grid grid-cols-[minmax(0,1fr)_auto_minmax(0,1fr)] items-center gap-1.5 text-[11px] font-mono select-text">
                            <span
                              className="text-ink-faint line-through truncate"
                              title={row.currentText || t.docxEmptyAnchor}
                            >
                              {row.currentText || t.docxEmptyAnchor}
                            </span>
                            <ArrowRight className="h-3 w-3 text-ink-faint shrink-0" />
                            <span
                              className="truncate font-semibold"
                              title={row.formattedText || '-'}
                              style={{
                                color:
                                  row.status === 'ready'
                                    ? 'var(--status-ok-text)'
                                    : row.status === 'blocked-error'
                                      ? 'var(--status-danger-text)'
                                      : 'var(--text-secondary)',
                              }}
                            >
                              {row.formattedText || '-'}
                            </span>
                          </div>
                        </td>
                        <td className="px-3 py-2 whitespace-nowrap">{renderStatusBadge(row)}</td>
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

      {/* Consistent Desktop Status Bar */}
      <footer className="aw-status-bar">
        <span className="truncate tabular-nums">
          {fmt(t.crossFillStatusSummary, {
            all: counts.all,
            ready: counts.ready,
            blocked: counts.blocked,
            selected: counts.selected,
          })}
        </span>
        <span className="shrink-0 tabular-nums">
          {filteredRows.length} / {previewRows.length}
        </span>
      </footer>
    </div>
  );
};
