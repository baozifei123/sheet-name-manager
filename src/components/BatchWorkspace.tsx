import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Play,
  Plus,
  Trash2,
} from 'lucide-react';
import {
  bookmarkEntriesToDrafts,
  buildBatchReportCsv,
  buildBatchReportMarkdown,
  buildCleanedFileName,
  entriesToDrafts,
  selectBookmarksForCleanup,
  selectNamesForCleanup,
  type BatchCleanupReportItem,
  type CleanupRule,
  type DocxAnalysis,
  type DocxCleanupRule,
  type WorkbookAnalysis,
  type WriteSummary,
} from '../core';
import { writeDocxChangesAsync, writeWorkbookChangesAsync } from '../workers/ooxmlClient';
import { fmt, type Translations } from '../i18n';
import { saveBatchOutputs, saveTextFile } from '../platform/bridge';
import { loadPreferences, savePreferences } from '../platform/preferences';
import {
  SortableTh,
  nextSortState,
  useTableVirtualizer,
  type SortState,
} from './shared/VirtualTableSupport';

export interface BatchWorkbookItem {
  id: string;
  kind: 'spreadsheet' | 'document';
  fileName: string;
  filePath?: string;
  bytes: Uint8Array;
  analysis?: WorkbookAnalysis;
  docAnalysis?: DocxAnalysis;
  error?: string;
  status: 'pending' | 'cleaned' | 'skipped' | 'error';
  writeSummary?: WriteSummary;
}

interface BatchWorkspaceProps {
  t: Translations;
  items: BatchWorkbookItem[];
  onAddFiles: () => void;
  onAddFolder: () => void;
  onClearAll: () => void;
  onInspectSingle: (item: BatchWorkbookItem) => void;
  onUpdateItems: (updater: (prev: BatchWorkbookItem[]) => BatchWorkbookItem[]) => void;
  onToast: (message: string, tone?: 'success' | 'info' | 'error') => void;
}

export const BatchWorkspace: React.FC<BatchWorkspaceProps> = ({
  t,
  items,
  onAddFiles,
  onAddFolder,
  onClearAll,
  onInspectSingle,
  onUpdateItems,
  onToast,
}) => {
  const [rule, setRule] = useState<CleanupRule>(() => loadPreferences().sheetCleanRule);
  const [docRule, setDocRule] = useState<DocxCleanupRule>(() => loadPreferences().docCleanRule);

  const updateSheetRule = (patch: Partial<CleanupRule>) => {
    setRule((prev) => {
      const next = { ...prev, ...patch };
      savePreferences({ sheetCleanRule: next });
      return next;
    });
  };

  const updateDocRule = (patch: Partial<DocxCleanupRule>) => {
    setDocRule((prev) => {
      const next = { ...prev, ...patch };
      savePreferences({ docCleanRule: next });
      return next;
    });
  };

  const handleExportReport = async (
    content: string,
    fileName: string,
    filterName: string,
    ext: string,
  ) => {
    try {
      const saved = await saveTextFile(content, fileName, filterName, ext);
      if (saved) {
        onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
      }
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState<{
    completed: number;
    total: number;
    currentFile: string;
  } | null>(null);

  const hasDocs = items.some((i) => i.kind === 'document');
  const hasSheets = items.some((i) => i.kind === 'spreadsheet');

  const [sort, setSort] = useState<SortState<'file' | 'health' | 'total' | 'clean' | 'status'> | null>(null);
  const tableScrollRef = useRef<HTMLDivElement>(null);

  const enriched = useMemo(() => {
    const base = items.map((item) => {
      if (item.kind === 'document') {
        const toRemove = item.docAnalysis
          ? selectBookmarksForCleanup(item.docAnalysis.bookmarks, docRule)
          : [];
        return { item, toRemoveCount: toRemove.length };
      }
      const toRemove = item.analysis ? selectNamesForCleanup(item.analysis.names, rule) : [];
      return { item, toRemoveCount: toRemove.length };
    });
    if (!sort) return base;
    const dir = sort.dir === 'asc' ? 1 : -1;
    return [...base].sort((a, b) => {
      switch (sort.key) {
        case 'file':
          return a.item.fileName.localeCompare(b.item.fileName) * dir;
        case 'health': {
          const ha =
            a.item.kind === 'document'
              ? (a.item.docAnalysis?.healthScore ?? -1)
              : (a.item.analysis?.healthScore ?? -1);
          const hb =
            b.item.kind === 'document'
              ? (b.item.docAnalysis?.healthScore ?? -1)
              : (b.item.analysis?.healthScore ?? -1);
          return (ha - hb) * dir;
        }
        case 'total': {
          const ta =
            a.item.kind === 'document'
              ? (a.item.docAnalysis?.summary.total ?? -1)
              : (a.item.analysis?.summary.total ?? -1);
          const tb =
            b.item.kind === 'document'
              ? (b.item.docAnalysis?.summary.total ?? -1)
              : (b.item.analysis?.summary.total ?? -1);
          return (ta - tb) * dir;
        }
        case 'clean':
          return (a.toRemoveCount - b.toRemoveCount) * dir;
        case 'status':
          return a.item.status.localeCompare(b.item.status) * dir;
      }
    });
  }, [items, rule, docRule, sort]);

  const { virtualItems, paddingTop, paddingBottom } = useTableVirtualizer(
    enriched.length,
    tableScrollRef,
    52,
  );

  const totalToCleanFiles = useMemo(
    () =>
      enriched.filter(({ item, toRemoveCount }) => {
        if (item.kind === 'document') {
          return Boolean(item.docAnalysis && toRemoveCount > 0);
        }
        return Boolean(
          item.analysis &&
            (toRemoveCount > 0 ||
              (rule.removeOrphanExternalLinks &&
                item.analysis.externalLinks.some((l) => l.referenceCount === 0))),
        );
      }).length,
    [enriched, rule.removeOrphanExternalLinks],
  );

  const reportItems: BatchCleanupReportItem[] = useMemo(
    () =>
      items.map((item) => ({
        fileName: item.fileName,
        filePath: item.filePath,
        status: item.status === 'pending' ? 'skipped' : item.status,
        errorMessage: item.error,
        healthScoreBefore:
          item.kind === 'document' ? item.docAnalysis?.healthScore : item.analysis?.healthScore,
        summary: item.writeSummary,
      })),
    [items],
  );

  const handleRunBatchClean = async () => {
    if (items.length === 0) return;
    setRunning(true);
    setProgress({ completed: 0, total: items.length, currentFile: items[0].fileName });
    try {
      const outputs: Array<{ fileName: string; bytes: Uint8Array }> = [];
      let cleanedCount = 0;
      let skippedCount = 0;
      let errorCount = 0;

      const nextItems: BatchWorkbookItem[] = [];
      for (let idx = 0; idx < items.length; idx++) {
        const item = items[idx];
        setProgress({ completed: idx, total: items.length, currentFile: item.fileName });

        if (item.error || (item.kind === 'spreadsheet' ? !item.analysis : !item.docAnalysis)) {
          errorCount++;
          nextItems.push({ ...item, status: 'error' });
          continue;
        }

        if (item.kind === 'document' && item.docAnalysis) {
          const toRemove = selectBookmarksForCleanup(item.docAnalysis.bookmarks, docRule);
          if (toRemove.length === 0) {
            skippedCount++;
            nextItems.push({ ...item, status: 'skipped' });
            continue;
          }
          try {
            const removeIds = new Set(toRemove.map((b) => b.id));
            const keptDrafts = bookmarkEntriesToDrafts(
              item.docAnalysis.bookmarks.filter((b) => !removeIds.has(b.id)),
            );
            const result = await writeDocxChangesAsync(item.bytes, { drafts: keptDrafts });
            outputs.push({
              fileName: buildCleanedFileName(item.fileName),
              bytes: result.bytes,
            });
            cleanedCount++;
            nextItems.push({
              ...item,
              status: 'cleaned',
              writeSummary: {
                originalNameCount: result.summary.originalCount,
                finalNameCount: result.summary.finalCount,
                addedCount: 0,
                removedCount: result.summary.removedCount,
                inlinedCount: 0,
                modifiedCount: 0,
                renamedCount: 0,
                rewrittenFormulaCount: 0,
                rewrittenFileCount: result.summary.rewrittenPartCount,
                removedExternalLinkCount: 0,
                remappedExternalLinkCount: 0,
                pivotWarnings: [],
                setFullCalcOnLoad: false,
              },
            });
          } catch (err) {
            errorCount++;
            nextItems.push({
              ...item,
              status: 'error',
              error: err instanceof Error ? err.message : String(err),
            });
          }
          continue;
        }

        const analysis = item.analysis!;
        const toRemove = selectNamesForCleanup(analysis.names, rule);
        const hasOrphanLinks =
          rule.removeOrphanExternalLinks &&
          analysis.externalLinks.some((l) => l.referenceCount === 0);

        if (toRemove.length === 0 && !hasOrphanLinks) {
          skippedCount++;
          nextItems.push({ ...item, status: 'skipped' });
          continue;
        }

        try {
          const removeIds = new Set(toRemove.map((n) => n.id));
          const keptDrafts = entriesToDrafts(analysis.names.filter((n) => !removeIds.has(n.id)));
          const result = await writeWorkbookChangesAsync(item.bytes, {
            drafts: keptDrafts,
            removeOrphanExternalLinks: rule.removeOrphanExternalLinks,
          });
          outputs.push({
            fileName: buildCleanedFileName(item.fileName),
            bytes: result.bytes,
          });
          cleanedCount++;
          nextItems.push({
            ...item,
            status: 'cleaned',
            writeSummary: result.summary,
          });
        } catch (err) {
          errorCount++;
          nextItems.push({
            ...item,
            status: 'error',
            error: err instanceof Error ? err.message : String(err),
          });
        }
      }

      setProgress({ completed: items.length, total: items.length, currentFile: '' });

      if (outputs.length > 0) {
        const reportMd = buildBatchReportMarkdown(
          nextItems.map((it) => ({
            fileName: it.fileName,
            filePath: it.filePath,
            status: it.status === 'pending' ? 'skipped' : it.status,
            errorMessage: it.error,
            healthScoreBefore:
              it.kind === 'document' ? it.docAnalysis?.healthScore : it.analysis?.healthScore,
            summary: it.writeSummary,
          })),
        );
        outputs.push({
          fileName: 'cleanup-report.md',
          bytes: new TextEncoder().encode(reportMd),
        });
        const savedTarget = await saveBatchOutputs(outputs);
        // If user cancelled the output folder picker, do NOT falsely mark files as cleaned or toast success!
        if (!savedTarget) {
          return;
        }
      }

      onUpdateItems(() => nextItems);

      onToast(
        fmt(t.batchDoneToast, {
          cleaned: cleanedCount,
          skipped: skippedCount,
          errors: errorCount,
        }),
        cleanedCount > 0 ? 'success' : 'info',
      );
    } finally {
      setRunning(false);
      setProgress(null);
    }
  };

  return (
    <div className="flex h-full min-h-0 overflow-hidden">
      {/* Left: Batch File Table */}
      <div className="flex-1 min-w-0 flex flex-col bg-white">
        <div className="shrink-0 px-5 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onAddFiles}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <Plus className="h-3.5 w-3.5" />
              {t.batchAddFiles}
            </button>
            <button
              type="button"
              onClick={onAddFolder}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <FolderOpen className="h-3.5 w-3.5" />
              {t.batchAddFolder}
            </button>
            {items.length > 0 && (
              <button
                type="button"
                onClick={onClearAll}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-500 hover:text-rose-600 hover:border-rose-200"
              >
                <Trash2 className="h-3.5 w-3.5" />
                {t.batchClearList}
              </button>
            )}
          </div>

          {items.length > 0 && (
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() =>
                  void handleExportReport(
                    buildBatchReportMarkdown(reportItems),
                    'batch-cleanup-report.md',
                    'Markdown',
                    'md',
                  )
                }
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <FileText className="h-3.5 w-3.5" />
                {t.batchExportMd}
              </button>
              <button
                type="button"
                onClick={() =>
                  void handleExportReport(
                    buildBatchReportCsv(reportItems),
                    'batch-cleanup-report.csv',
                    'CSV',
                    'csv',
                  )
                }
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <FileText className="h-3.5 w-3.5" />
                {t.batchExportCsv}
              </button>
            </div>
          )}
        </div>

        <div ref={tableScrollRef} className="flex-1 overflow-auto">
          {items.length === 0 ? (
            <div className="h-full flex flex-col items-center justify-center p-10 text-center">
              <div className="h-14 w-14 rounded-2xl bg-emerald-50 border border-emerald-200 flex items-center justify-center mb-4">
                <FolderOpen className="h-7 w-7 text-emerald-600" />
              </div>
              <h3 className="text-base font-semibold text-slate-900">{t.batchEmptyTitle}</h3>
              <p className="text-xs text-slate-500 max-w-md mt-1.5 leading-relaxed">
                {t.batchEmptySubtitle}
              </p>
              <div className="mt-5 flex items-center gap-2.5">
                <button
                  type="button"
                  onClick={onAddFiles}
                  className="rounded-lg bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
                >
                  {t.openFiles}
                </button>
                <button
                  type="button"
                  onClick={onAddFolder}
                  className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                >
                  {t.openFolder}
                </button>
              </div>
            </div>
          ) : (
            <table className="w-full text-left border-collapse">
              <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600 uppercase tracking-wider">
                <tr>
                  <SortableTh
                    label={t.batchColFile}
                    sortKey="file"
                    sort={sort}
                    onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                    className="px-4 py-2.5"
                  />
                  <SortableTh
                    label={t.batchColHealth}
                    sortKey="health"
                    sort={sort}
                    onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                    align="center"
                    className="px-3 py-2.5 w-20 text-center"
                  />
                  <SortableTh
                    label={t.batchColNames}
                    sortKey="total"
                    sort={sort}
                    onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                    align="right"
                    className="px-3 py-2.5 w-20 text-right"
                  />
                  <th className="px-3 py-2.5">{t.batchColIssues}</th>
                  <SortableTh
                    label={t.batchColToClean}
                    sortKey="clean"
                    sort={sort}
                    onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                    align="right"
                    className="px-3 py-2.5 w-20 text-right"
                  />
                  <SortableTh
                    label={t.batchColStatus}
                    sortKey="status"
                    sort={sort}
                    onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                    className="px-3 py-2.5 w-24"
                  />
                  <th className="px-3 py-2.5 w-24 text-right">{t.colActions}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {paddingTop > 0 && (
                  <tr aria-hidden="true">
                    <td colSpan={7} style={{ height: paddingTop, padding: 0, border: 0 }} />
                  </tr>
                )}
                {virtualItems.map((vItem) => {
                  const { item, toRemoveCount } = enriched[vItem.index];
                  const health =
                    item.kind === 'document'
                      ? item.docAnalysis?.healthScore
                      : item.analysis?.healthScore;
                  const totalCount =
                    item.kind === 'document'
                      ? item.docAnalysis?.summary.total
                      : item.analysis?.summary.total;
                  return (
                    <tr key={item.id} className="hover:bg-slate-50/70">
                      <td className="px-4 py-2.5">
                        <div className="flex items-center gap-2 min-w-0">
                          {item.kind === 'document' ? (
                            <FileText className="h-4 w-4 text-blue-600 shrink-0" />
                          ) : (
                            <FileSpreadsheet className="h-4 w-4 text-emerald-600 shrink-0" />
                          )}
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5">
                              <span
                                className={`rounded px-1 py-0.2 text-[10px] font-semibold ${
                                  item.kind === 'document'
                                    ? 'bg-blue-100 text-blue-700'
                                    : 'bg-emerald-100 text-emerald-700'
                                }`}
                              >
                                {item.kind === 'document' ? t.batchKindDoc : t.batchKindSheet}
                              </span>
                              <span className="font-medium text-slate-900 truncate max-w-xs">
                                {item.fileName}
                              </span>
                            </div>
                            {item.filePath && (
                              <div className="text-[10px] font-mono text-slate-400 truncate max-w-xs">
                                {item.filePath}
                              </div>
                            )}
                          </div>
                        </div>
                      </td>
                      <td className="px-3 py-2.5 text-center">
                        {health !== undefined ? (
                          <span
                            className={`inline-flex rounded-full px-2 py-0.5 text-[11px] font-semibold ${
                              health >= 85
                                ? 'bg-emerald-50 text-emerald-700'
                                : health >= 60
                                  ? 'bg-amber-50 text-amber-700'
                                  : 'bg-rose-50 text-rose-700'
                            }`}
                          >
                            {health}
                          </span>
                        ) : (
                          '-'
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-right tabular-nums text-slate-700">
                        {totalCount ?? '-'}
                      </td>
                      <td className="px-3 py-2.5">
                        {item.error ? (
                          <span className="inline-flex items-center gap-1 text-rose-600 text-[11px]">
                            <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                            {item.error}
                          </span>
                        ) : item.kind === 'document' && item.docAnalysis ? (
                          <div className="flex flex-wrap gap-1 text-[10px]">
                            {item.docAnalysis.summary.junk > 0 && (
                              <span className="rounded bg-rose-100 text-rose-700 px-1.5 py-0.5 font-medium">
                                {t.docxFilterJunk} {item.docAnalysis.summary.junk}
                              </span>
                            )}
                            {item.docAnalysis.summary.danglingRefs > 0 && (
                              <span className="rounded bg-orange-100 text-orange-800 px-1.5 py-0.5 font-medium">
                                {fmt(t.docxDanglingTab, { n: item.docAnalysis.summary.danglingRefs })}
                              </span>
                            )}
                            {item.docAnalysis.summary.empty > 0 && (
                              <span className="rounded bg-amber-100 text-amber-800 px-1.5 py-0.5 font-medium">
                                {t.docxFilterEmpty} {item.docAnalysis.summary.empty}
                              </span>
                            )}
                            {item.docAnalysis.summary.junk === 0 &&
                              item.docAnalysis.summary.danglingRefs === 0 && (
                                <span className="inline-flex items-center gap-0.5 text-emerald-600">
                                  <CheckCircle2 className="h-3 w-3" />
                                  Clean
                                </span>
                              )}
                          </div>
                        ) : item.analysis ? (
                          <div className="flex flex-wrap gap-1 text-[10px]">
                            {item.analysis.summary.error > 0 && (
                              <span className="rounded bg-rose-100 text-rose-700 px-1.5 py-0.5 font-medium">
                                {t.filterError} {item.analysis.summary.error}
                              </span>
                            )}
                            {item.analysis.summary.external > 0 && (
                              <span className="rounded bg-orange-100 text-orange-800 px-1.5 py-0.5 font-medium">
                                {t.filterExternal} {item.analysis.summary.external}
                              </span>
                            )}
                            {item.analysis.summary.hidden > 0 && (
                              <span className="rounded bg-purple-100 text-purple-700 px-1.5 py-0.5 font-medium">
                                {t.filterHidden} {item.analysis.summary.hidden}
                              </span>
                            )}
                            {item.analysis.summary.dynamicRef > 0 && (
                              <span className="rounded bg-amber-100 text-amber-800 px-1.5 py-0.5 font-medium">
                                {t.filterDynamicRef} {item.analysis.summary.dynamicRef}
                              </span>
                            )}
                            {item.analysis.summary.unused > 0 && (
                              <span className="rounded bg-slate-100 text-slate-600 px-1.5 py-0.5 font-medium">
                                {t.filterUnused} {item.analysis.summary.unused}
                              </span>
                            )}
                            {item.analysis.summary.error === 0 &&
                              item.analysis.summary.external === 0 &&
                              item.analysis.summary.hidden === 0 &&
                              item.analysis.summary.unused === 0 && (
                                <span className="inline-flex items-center gap-0.5 text-emerald-600">
                                  <CheckCircle2 className="h-3 w-3" />
                                  Clean
                                </span>
                              )}
                          </div>
                        ) : null}
                      </td>
                      <td className="px-3 py-2.5 text-right tabular-nums font-semibold text-amber-700">
                        {toRemoveCount > 0 ? `-${toRemoveCount}` : '0'}
                      </td>
                      <td className="px-3 py-2.5">
                        {item.status === 'cleaned' && (
                          <span className="rounded-full bg-emerald-100 text-emerald-800 px-2 py-0.5 text-[10px] font-medium">
                            {t.statusCleaned}
                          </span>
                        )}
                        {item.status === 'skipped' && (
                          <span className="rounded-full bg-slate-100 text-slate-600 px-2 py-0.5 text-[10px] font-medium">
                            {t.statusSkipped}
                          </span>
                        )}
                        {item.status === 'pending' && (
                          <span className="rounded-full bg-amber-50 text-amber-700 px-2 py-0.5 text-[10px] font-medium">
                            {t.statusPending}
                          </span>
                        )}
                        {item.status === 'error' && (
                          <span className="rounded-full bg-rose-100 text-rose-700 px-2 py-0.5 text-[10px] font-medium">
                            {t.statusError}
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-right">
                        {(item.analysis || item.docAnalysis) && (
                          <button
                            type="button"
                            onClick={() => onInspectSingle(item)}
                            className="rounded-md border border-slate-200 px-2 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100"
                          >
                            {t.batchInspectSingle}
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
                {paddingBottom > 0 && (
                  <tr aria-hidden="true">
                    <td colSpan={7} style={{ height: paddingBottom, padding: 0, border: 0 }} />
                  </tr>
                )}
              </tbody>
            </table>
          )}
        </div>
      </div>

      {/* Right: Cleanup Rules Panel (auto-shows Sheet and/or Doc rules) */}
      <aside className="w-80 shrink-0 border-l border-slate-200 bg-slate-50/70 p-4 flex flex-col justify-between gap-4 overflow-y-auto">
        <div className="space-y-4">
          <h3 className="text-xs font-semibold text-slate-900 uppercase tracking-wider">
            {t.batchRuleTitle}
          </h3>

          {(hasSheets || !hasDocs) && (
            <div className="space-y-2.5">
              <div className="text-[11px] font-semibold text-emerald-800">{t.liveHostSpreadsheets}</div>
              <div className="rounded-xl bg-white border border-slate-200 p-3 space-y-2 text-xs">
                {(
                  [
                    ['removeErrors', t.ruleErrors],
                    ['removeExternal', t.ruleExternal],
                    ['removeHidden', t.ruleHidden],
                    ['removeUnused', t.ruleUnused],
                  ] as const
                ).map(([key, label]) => (
                  <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={rule[key]}
                      onChange={(e) => updateSheetRule({ [key]: e.target.checked })}
                      className="h-4 w-4 mt-0.5 rounded border-slate-300 text-emerald-600"
                    />
                    <span className="text-slate-700 leading-snug">{label}</span>
                  </label>
                ))}
              </div>
              <div className="rounded-xl bg-white border border-emerald-200 p-3 space-y-2 text-xs">
                {(
                  [
                    ['protectBuiltIn', t.ruleProtectBuiltin],
                    ['protectReferenced', t.ruleProtectReferenced],
                    ['protectDynamicRefs', t.ruleProtectDynamicRefs],
                    ['removeOrphanExternalLinks', t.ruleRemoveOrphanExt],
                  ] as const
                ).map(([key, label]) => (
                  <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={rule[key]}
                      onChange={(e) => updateSheetRule({ [key]: e.target.checked })}
                      className="h-4 w-4 mt-0.5 rounded border-slate-300 text-emerald-600"
                    />
                    <span className="text-slate-700 leading-snug">{label}</span>
                  </label>
                ))}
              </div>
            </div>
          )}

          {hasDocs && (
            <div className="space-y-2.5">
              <div className="text-[11px] font-semibold text-blue-800">{t.liveHostDocuments}</div>
              <div className="rounded-xl bg-white border border-blue-200 p-3 space-y-2 text-xs">
                {(
                  [
                    ['removeJunk', t.docxRuleJunk],
                    ['removeEmpty', t.docxRuleEmpty],
                    ['removeHidden', t.docxRuleHidden],
                    ['removeUnused', t.docxRuleUnused],
                    ['protectSystemBookmarks', t.docxRuleProtectSystem],
                    ['protectReferenced', t.ruleProtectReferenced],
                  ] as const
                ).map(([key, label]) => (
                  <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={docRule[key]}
                      onChange={(e) => updateDocRule({ [key]: e.target.checked })}
                      className="h-4 w-4 mt-0.5 rounded border-slate-300 text-blue-600"
                    />
                    <span className="text-slate-700 leading-snug">{label}</span>
                  </label>
                ))}
              </div>
            </div>
          )}
        </div>

        {progress && (
          <div className="rounded-xl bg-white border border-emerald-200 p-3 space-y-1.5">
            <div className="flex items-center justify-between text-[11px] font-medium text-emerald-800">
              <span>
                {progress.completed} / {progress.total}
              </span>
              <span>
                {progress.total > 0
                  ? `${Math.round((progress.completed / progress.total) * 100)}%`
                  : '0%'}
              </span>
            </div>
            <div className="h-1.5 w-full rounded-full bg-emerald-100 overflow-hidden">
              <div
                className="h-full bg-emerald-600 transition-all duration-150"
                style={{
                  width: `${progress.total > 0 ? Math.round((progress.completed / progress.total) * 100) : 0}%`,
                }}
              />
            </div>
            {progress.currentFile && (
              <div className="text-[11px] text-slate-500 truncate" title={progress.currentFile}>
                {progress.currentFile}
              </div>
            )}
          </div>
        )}

        <button
          type="button"
          disabled={items.length === 0 || running}
          onClick={handleRunBatchClean}
          className="w-full inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700 disabled:opacity-40 disabled:cursor-not-allowed"
        >
          <Play className="h-3.5 w-3.5" />
          {running && progress
            ? `${progress.completed}/${progress.total}...`
            : `${t.batchRunClean} (${totalToCleanFiles})`}
        </button>
      </aside>
    </div>
  );
};
