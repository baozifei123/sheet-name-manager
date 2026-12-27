import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Play,
  Plus,
  Shield,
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
import { ExportMenu } from './shared/ExportMenu';
import { ResizableInspector } from './shared/ResizableInspector';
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
  const [rulesOpen, setRulesOpen] = useState(true);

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

  const totalToRemoveItems = useMemo(
    () => enriched.reduce((sum, entry) => sum + entry.toRemoveCount, 0),
    [enriched],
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
    <div className="flex flex-col h-full min-h-0 overflow-hidden bg-canvas">
      <div className="flex-1 min-h-0 flex overflow-hidden">
        {/* Left: Batch File Table */}
        <div className="flex-1 min-w-0 flex flex-col bg-surface">
          <div className="shrink-0 px-4 py-2 border-b border-hairline bg-surface flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-1.5 flex-wrap">
              <button type="button" onClick={onAddFiles} className="aw-btn">
                <Plus className="h-3.5 w-3.5 text-accent-text" />
                {t.batchAddFiles}
              </button>
              <button type="button" onClick={onAddFolder} className="aw-btn">
                <FolderOpen className="h-3.5 w-3.5 text-ink-muted" />
                {t.batchAddFolder}
              </button>
              {items.length > 0 && (
                <button
                  type="button"
                  onClick={onClearAll}
                  className="aw-btn aw-btn-ghost hover:text-ink"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  {t.batchClearList}
                </button>
              )}
            </div>

            {items.length > 0 && (
              <div className="flex items-center gap-1.5">
                <ExportMenu
                  label={t.exportMenuBtn}
                  items={[
                    {
                      label: t.batchExportMd,
                      onClick: () =>
                        void handleExportReport(
                          buildBatchReportMarkdown(reportItems),
                          'batch-cleanup-report.md',
                          'Markdown',
                          'md',
                        ),
                    },
                    {
                      label: t.batchExportCsv,
                      onClick: () =>
                        void handleExportReport(
                          buildBatchReportCsv(reportItems),
                          'batch-cleanup-report.csv',
                          'CSV',
                          'csv',
                        ),
                    },
                  ]}
                />
                {!rulesOpen && (
                  <button
                    type="button"
                    disabled={items.length === 0 || running}
                    onClick={handleRunBatchClean}
                    className="aw-btn aw-btn-primary"
                  >
                    <Play className="h-3.5 w-3.5" />
                    {running && progress
                      ? `${progress.completed}/${progress.total}...`
                      : `${t.batchRunClean} (${totalToCleanFiles})`}
                  </button>
                )}
              </div>
            )}
          </div>

          <div ref={tableScrollRef} className="flex-1 min-h-0 overflow-auto">
            {items.length === 0 ? (
              <div className="h-full flex flex-col items-center justify-center p-6 text-center bg-canvas">
                <div className="max-w-md w-full rounded-xl border border-hairline bg-surface p-6">
                  <div className="rounded-lg border border-dashed border-strong bg-inset/60 px-5 py-6">
                    <div className="mx-auto h-10 w-10 rounded-lg bg-accent-soft border border-accent-border flex items-center justify-center mb-3">
                      <FolderOpen className="h-5 w-5 text-accent-text" />
                    </div>
                    <h3 className="text-[14px] font-semibold text-ink">{t.batchEmptyTitle}</h3>
                    <p className="text-xs text-ink-muted mt-1.5 leading-relaxed">
                      {t.batchEmptySubtitle}
                    </p>
                    <div className="mt-5 flex items-center justify-center gap-2">
                      <button
                        type="button"
                        onClick={onAddFiles}
                        className="aw-btn aw-btn-primary h-8 px-3.5"
                      >
                        {t.openFiles}
                      </button>
                      <button
                        type="button"
                        onClick={onAddFolder}
                        className="aw-btn h-8 px-3.5"
                      >
                        {t.openFolder}
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            ) : (
              <table className="w-full min-w-[680px] text-left border-collapse">
                <thead className="aw-table-head">
                  <tr>
                    <SortableTh
                      label={t.batchColFile}
                      sortKey="file"
                      sort={sort}
                      onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                      className="px-4 py-2 min-w-[200px]"
                    />
                    <SortableTh
                      label={t.batchColHealth}
                      sortKey="health"
                      sort={sort}
                      onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                      align="center"
                      className="px-3 py-2 w-[72px] text-center"
                    />
                    <SortableTh
                      label={t.batchColNames}
                      sortKey="total"
                      sort={sort}
                      onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                      align="right"
                      className="px-3 py-2 w-[68px] text-right"
                    />
                    <th className="px-3 py-2 min-w-[150px]">{t.batchColIssues}</th>
                    <SortableTh
                      label={t.batchColToClean}
                      sortKey="clean"
                      sort={sort}
                      onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                      align="right"
                      className="px-3 py-2 w-[76px] text-right"
                    />
                    <SortableTh
                      label={t.batchColStatus}
                      sortKey="status"
                      sort={sort}
                      onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                      className="px-3 py-2 w-[84px]"
                    />
                    <th className="px-3 py-2 w-[84px] text-right">{t.colActions}</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-border-subtle text-xs">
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
                      <tr key={item.id} className="hover:bg-subtle/50 transition-colors">
                        <td className="px-4 py-2 max-w-[280px]">
                          <div className="flex items-center gap-2 min-w-0">
                            {item.kind === 'document' ? (
                              <FileText
                                className="h-4 w-4 shrink-0"
                                style={{ color: 'var(--doc-icon)' }}
                              />
                            ) : (
                              <FileSpreadsheet
                                className="h-4 w-4 shrink-0"
                                style={{ color: 'var(--sheet-icon)' }}
                              />
                            )}
                            <div className="min-w-0 flex-1">
                              <div className="flex items-center gap-1.5 min-w-0">
                                <span
                                  className={`aw-badge shrink-0 ${
                                    item.kind === 'document'
                                      ? 'aw-badge-info'
                                      : 'aw-badge-ok'
                                  }`}
                                >
                                  {item.kind === 'document' ? t.batchKindDoc : t.batchKindSheet}
                                </span>
                                <span
                                  className="font-medium text-ink truncate"
                                  title={item.fileName}
                                >
                                  {item.fileName}
                                </span>
                              </div>
                              {item.filePath && (
                                <div
                                  className="text-[10.5px] font-mono text-ink-faint truncate mt-0.5"
                                  title={item.filePath}
                                >
                                  {item.filePath}
                                </div>
                              )}
                            </div>
                          </div>
                        </td>
                        <td className="px-3 py-2 text-center">
                          {health !== undefined ? (
                            <span
                              className={`aw-badge ${
                                health >= 85
                                  ? 'aw-badge-ok'
                                  : health >= 60
                                    ? 'aw-badge-warn'
                                    : 'aw-badge-danger'
                              }`}
                            >
                              {health}
                            </span>
                          ) : (
                            <span className="text-ink-faint">-</span>
                          )}
                        </td>
                        <td className="px-3 py-2 text-right tabular-nums text-ink-secondary">
                          {totalCount ?? '-'}
                        </td>
                        <td className="px-3 py-2">
                          {item.error ? (
                            <span
                              className="inline-flex items-center gap-1 text-[11px] max-w-[220px] truncate"
                              style={{ color: 'var(--status-danger-text)' }}
                              title={item.error}
                            >
                              <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                              <span className="truncate">{item.error}</span>
                            </span>
                          ) : item.kind === 'document' && item.docAnalysis ? (
                            <div className="flex flex-wrap gap-1">
                              {item.docAnalysis.summary.junk > 0 && (
                                <span className="aw-badge aw-badge-danger">
                                  {t.docxFilterJunk} {item.docAnalysis.summary.junk}
                                </span>
                              )}
                              {item.docAnalysis.summary.danglingRefs > 0 && (
                                <span className="aw-badge aw-badge-orange">
                                  {fmt(t.docxDanglingTab, { n: item.docAnalysis.summary.danglingRefs })}
                                </span>
                              )}
                              {item.docAnalysis.summary.empty > 0 && (
                                <span className="aw-badge aw-badge-warn">
                                  {t.docxFilterEmpty} {item.docAnalysis.summary.empty}
                                </span>
                              )}
                              {item.docAnalysis.summary.junk === 0 &&
                                item.docAnalysis.summary.danglingRefs === 0 && (
                                  <span
                                    className="inline-flex items-center gap-0.5 text-[11px]"
                                    style={{ color: 'var(--status-ok-text)' }}
                                  >
                                    <CheckCircle2 className="h-3 w-3" />
                                    Clean
                                  </span>
                                )}
                            </div>
                          ) : item.analysis ? (
                            <div className="flex flex-wrap gap-1">
                              {item.analysis.summary.error > 0 && (
                                <span className="aw-badge aw-badge-danger">
                                  {t.filterError} {item.analysis.summary.error}
                                </span>
                              )}
                              {item.analysis.summary.external > 0 && (
                                <span className="aw-badge aw-badge-orange">
                                  {t.filterExternal} {item.analysis.summary.external}
                                </span>
                              )}
                              {item.analysis.summary.hidden > 0 && (
                                <span className="aw-badge aw-badge-purple">
                                  {t.filterHidden} {item.analysis.summary.hidden}
                                </span>
                              )}
                              {item.analysis.summary.dynamicRef > 0 && (
                                <span className="aw-badge aw-badge-warn">
                                  {t.filterDynamicRef} {item.analysis.summary.dynamicRef}
                                </span>
                              )}
                              {item.analysis.summary.unused > 0 && (
                                <span className="aw-badge aw-badge-neutral">
                                  {t.filterUnused} {item.analysis.summary.unused}
                                </span>
                              )}
                              {item.analysis.summary.error === 0 &&
                                item.analysis.summary.external === 0 &&
                                item.analysis.summary.hidden === 0 &&
                                item.analysis.summary.unused === 0 && (
                                  <span
                                    className="inline-flex items-center gap-0.5 text-[11px]"
                                    style={{ color: 'var(--status-ok-text)' }}
                                  >
                                    <CheckCircle2 className="h-3 w-3" />
                                    Clean
                                  </span>
                                )}
                            </div>
                          ) : null}
                        </td>
                        <td
                          className="px-3 py-2 text-right tabular-nums font-semibold"
                          style={{
                            color: toRemoveCount > 0 ? 'var(--status-warn-text)' : 'var(--text-faint)',
                          }}
                        >
                          {toRemoveCount > 0 ? `-${toRemoveCount}` : '0'}
                        </td>
                        <td className="px-3 py-2">
                          {item.status === 'cleaned' && (
                            <span className="aw-badge aw-badge-ok">{t.statusCleaned}</span>
                          )}
                          {item.status === 'skipped' && (
                            <span className="aw-badge aw-badge-neutral">{t.statusSkipped}</span>
                          )}
                          {item.status === 'pending' && (
                            <span className="aw-badge aw-badge-warn">{t.statusPending}</span>
                          )}
                          {item.status === 'error' && (
                            <span className="aw-badge aw-badge-danger">{t.statusError}</span>
                          )}
                        </td>
                        <td className="px-3 py-2 text-right">
                          {(item.analysis || item.docAnalysis) && (
                            <button
                              type="button"
                              onClick={() => onInspectSingle(item)}
                              className="aw-btn h-6 px-2 text-[11px]"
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

        {/* Right: Collapsible & Resizable Cleanup Rules Panel (sticky CTA footer) */}
        <ResizableInspector
          open={rulesOpen}
          onToggle={() => setRulesOpen((v) => !v)}
          defaultWidth={316}
          minWidth={272}
          maxWidth={420}
          storageKey="snm_batch_rules_width"
          collapseTitle={t.toggleInspectorHide}
          expandTitle={t.toggleInspectorShow}
          header={
            <h3 className="text-xs font-semibold text-ink px-1 truncate">
              {t.batchRuleTitle}
            </h3>
          }
          footer={
            <>
              {progress && (
                <div className="rounded-lg bg-inset border border-accent-border p-2.5 space-y-1.5">
                  <div className="flex items-center justify-between text-[11px] font-medium text-accent-text tabular-nums">
                    <span>
                      {progress.completed} / {progress.total}
                    </span>
                    <span>
                      {progress.total > 0
                        ? `${Math.round((progress.completed / progress.total) * 100)}%`
                        : '0%'}
                    </span>
                  </div>
                  <div className="h-1.5 w-full rounded-full bg-accent-soft overflow-hidden">
                    <div
                      className="h-full bg-accent transition-all duration-150"
                      style={{
                        width: `${progress.total > 0 ? Math.round((progress.completed / progress.total) * 100) : 0}%`,
                      }}
                    />
                  </div>
                  {progress.currentFile && (
                    <div className="text-[11px] text-ink-muted truncate" title={progress.currentFile}>
                      {progress.currentFile}
                    </div>
                  )}
                </div>
              )}

              <button
                type="button"
                disabled={items.length === 0 || running}
                onClick={handleRunBatchClean}
                className="aw-btn aw-btn-primary w-full h-9"
              >
                <Play className="h-3.5 w-3.5" />
                {running && progress
                  ? `${progress.completed}/${progress.total}...`
                  : `${t.batchRunClean} (${totalToCleanFiles})`}
              </button>
            </>
          }
        >
          <div className="space-y-3.5">
            {(hasSheets || !hasDocs) && (
              <div className="space-y-2.5">
                <div className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-accent-text">
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                  <span>{t.liveHostSpreadsheets}</span>
                </div>
                <div className="rounded-lg bg-surface border border-hairline p-3 text-xs">
                  <div className="aw-section-label">
                    <Trash2 className="h-3 w-3 text-ink-muted" />
                    <span>{t.ruleSectionTargets}</span>
                  </div>
                  <div className="space-y-2">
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
                          className="h-3.5 w-3.5 mt-0.5 rounded shrink-0"
                        />
                        <span className="text-ink-secondary leading-snug">{label}</span>
                      </label>
                    ))}
                  </div>
                </div>
                <div className="rounded-lg bg-surface border border-accent-border p-3 text-xs">
                  <div className="aw-section-label text-accent-text" style={{ borderColor: 'var(--accent-border)' }}>
                    <Shield className="h-3 w-3" />
                    <span>{t.ruleSectionSafety}</span>
                  </div>
                  <div className="space-y-2">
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
                          className="h-3.5 w-3.5 mt-0.5 rounded shrink-0"
                        />
                        <span className="text-ink-secondary leading-snug">{label}</span>
                      </label>
                    ))}
                  </div>
                </div>
              </div>
            )}

            {hasDocs && (
              <div className="space-y-2.5">
                <div className="inline-flex items-center gap-1.5 text-[11px] font-semibold" style={{ color: 'var(--doc-icon)' }}>
                  <FileText className="h-3.5 w-3.5" />
                  <span>{t.liveHostDocuments}</span>
                </div>
                <div className="rounded-lg bg-surface border border-hairline p-3 text-xs">
                  <div className="aw-section-label">
                    <Trash2 className="h-3 w-3 text-ink-muted" />
                    <span>{t.ruleSectionTargets}</span>
                  </div>
                  <div className="space-y-2">
                    {(
                      [
                        ['removeJunk', t.docxRuleJunk],
                        ['removeEmpty', t.docxRuleEmpty],
                        ['removeHidden', t.docxRuleHidden],
                        ['removeUnused', t.docxRuleUnused],
                      ] as const
                    ).map(([key, label]) => (
                      <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={docRule[key]}
                          onChange={(e) => updateDocRule({ [key]: e.target.checked })}
                          className="h-3.5 w-3.5 mt-0.5 rounded shrink-0"
                        />
                        <span className="text-ink-secondary leading-snug">{label}</span>
                      </label>
                    ))}
                  </div>
                </div>
                <div className="rounded-lg bg-surface border border-accent-border p-3 text-xs">
                  <div className="aw-section-label text-accent-text" style={{ borderColor: 'var(--accent-border)' }}>
                    <Shield className="h-3 w-3" />
                    <span>{t.ruleSectionSafety}</span>
                  </div>
                  <div className="space-y-2">
                    {(
                      [
                        ['protectSystemBookmarks', t.docxRuleProtectSystem],
                        ['protectReferenced', t.ruleProtectReferenced],
                      ] as const
                    ).map(([key, label]) => (
                      <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={docRule[key]}
                          onChange={(e) => updateDocRule({ [key]: e.target.checked })}
                          className="h-3.5 w-3.5 mt-0.5 rounded shrink-0"
                        />
                        <span className="text-ink-secondary leading-snug">{label}</span>
                      </label>
                    ))}
                  </div>
                </div>
              </div>
            )}
          </div>
        </ResizableInspector>
      </div>

      {/* Consistent Desktop Status Bar */}
      <footer className="aw-status-bar">
        <span className="truncate tabular-nums">
          {fmt(t.batchSummaryStats, {
            files: items.length,
            cleanFiles: totalToCleanFiles,
            items: totalToRemoveItems,
          })}
        </span>
        <span className="shrink-0 text-ink-faint">{t.privacyNote}</span>
      </footer>
    </div>
  );
};
