import React, { useMemo, useState } from 'react';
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
  DEFAULT_CLEANUP_RULE,
  buildBatchReportCsv,
  buildBatchReportMarkdown,
  buildCleanedFileName,
  entriesToDrafts,
  selectNamesForCleanup,
  writeWorkbookChanges,
  type BatchCleanupReportItem,
  type CleanupRule,
  type WorkbookAnalysis,
  type WriteSummary,
} from '../core';
import { fmt, type Translations } from '../i18n';
import { saveBatchOutputs, saveTextFile } from '../platform/bridge';

export interface BatchWorkbookItem {
  id: string;
  fileName: string;
  filePath?: string;
  bytes: Uint8Array;
  analysis?: WorkbookAnalysis;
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
  const [rule, setRule] = useState<CleanupRule>(DEFAULT_CLEANUP_RULE);
  const [running, setRunning] = useState(false);

  const enriched = useMemo(() => {
    return items.map((item) => {
      const toRemove = item.analysis
        ? selectNamesForCleanup(item.analysis.names, rule)
        : [];
      return { item, toRemoveCount: toRemove.length };
    });
  }, [items, rule]);

  const totalToCleanFiles = useMemo(
    () =>
      enriched.filter(
        ({ item, toRemoveCount }) =>
          item.analysis &&
          (toRemoveCount > 0 ||
            (rule.removeOrphanExternalLinks &&
              item.analysis.externalLinks.some((l) => l.referenceCount === 0))),
      ).length,
    [enriched, rule.removeOrphanExternalLinks],
  );

  const reportItems: BatchCleanupReportItem[] = useMemo(
    () =>
      items.map((item) => ({
        fileName: item.fileName,
        filePath: item.filePath,
        status: item.status === 'pending' ? 'skipped' : item.status,
        errorMessage: item.error,
        healthScoreBefore: item.analysis?.healthScore,
        summary: item.writeSummary,
      })),
    [items],
  );

  const handleRunBatchClean = async () => {
    if (items.length === 0) return;
    setRunning(true);
    try {
      const outputs: Array<{ fileName: string; bytes: Uint8Array }> = [];
      let cleanedCount = 0;
      let skippedCount = 0;
      let errorCount = 0;

      const nextItems: BatchWorkbookItem[] = [];
      for (const item of items) {
        if (!item.analysis || item.error) {
          errorCount++;
          nextItems.push({ ...item, status: 'error' });
          continue;
        }

        const toRemove = selectNamesForCleanup(item.analysis.names, rule);
        const hasOrphanLinks =
          rule.removeOrphanExternalLinks &&
          item.analysis.externalLinks.some((l) => l.referenceCount === 0);

        if (toRemove.length === 0 && !hasOrphanLinks) {
          skippedCount++;
          nextItems.push({ ...item, status: 'skipped' });
          continue;
        }

        try {
          const removeIds = new Set(toRemove.map((n) => n.id));
          const keptDrafts = entriesToDrafts(
            item.analysis.names.filter((n) => !removeIds.has(n.id)),
          );
          const result = writeWorkbookChanges(item.bytes, {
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

      onUpdateItems(() => nextItems);

      if (outputs.length > 0) {
        // Attach batch cleanup report alongside cleaned files
        const reportMd = buildBatchReportMarkdown(
          nextItems.map((it) => ({
            fileName: it.fileName,
            filePath: it.filePath,
            status: it.status === 'pending' ? 'skipped' : it.status,
            errorMessage: it.error,
            healthScoreBefore: it.analysis?.healthScore,
            summary: it.writeSummary,
          })),
        );
        outputs.push({
          fileName: 'cleanup-report.md',
          bytes: new TextEncoder().encode(reportMd),
        });
        await saveBatchOutputs(outputs);
      }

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
                  saveTextFile(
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
                  saveTextFile(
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

        <div className="flex-1 overflow-auto">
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
              <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600 uppercase tracking-wider">
                <tr>
                  <th className="px-4 py-2.5">{t.batchColFile}</th>
                  <th className="px-3 py-2.5 w-20 text-center">{t.batchColHealth}</th>
                  <th className="px-3 py-2.5 w-20 text-right">{t.batchColNames}</th>
                  <th className="px-3 py-2.5">{t.batchColIssues}</th>
                  <th className="px-3 py-2.5 w-20 text-right">{t.batchColToClean}</th>
                  <th className="px-3 py-2.5 w-24">{t.batchColStatus}</th>
                  <th className="px-3 py-2.5 w-24 text-right">{t.colActions}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {enriched.map(({ item, toRemoveCount }) => (
                  <tr key={item.id} className="hover:bg-slate-50/70">
                    <td className="px-4 py-2.5">
                      <div className="flex items-center gap-2 min-w-0">
                        <FileSpreadsheet className="h-4 w-4 text-emerald-600 shrink-0" />
                        <div className="min-w-0">
                          <div className="font-medium text-slate-900 truncate max-w-xs">
                            {item.fileName}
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
                      {item.analysis ? (
                        <span
                          className={`inline-flex rounded-full px-2 py-0.5 text-[11px] font-semibold ${
                            item.analysis.healthScore >= 85
                              ? 'bg-emerald-50 text-emerald-700'
                              : item.analysis.healthScore >= 60
                                ? 'bg-amber-50 text-amber-700'
                                : 'bg-rose-50 text-rose-700'
                          }`}
                        >
                          {item.analysis.healthScore}
                        </span>
                      ) : (
                        '-'
                      )}
                    </td>
                    <td className="px-3 py-2.5 text-right tabular-nums text-slate-700">
                      {item.analysis ? item.analysis.summary.total : '-'}
                    </td>
                    <td className="px-3 py-2.5">
                      {item.error ? (
                        <span className="inline-flex items-center gap-1 text-rose-600 text-[11px]">
                          <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                          {item.error}
                        </span>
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
                      {item.analysis && (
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
                ))}
              </tbody>
            </table>
          )}
        </div>
      </div>

      {/* Right: Cleanup Rules Panel */}
      <aside className="w-80 shrink-0 border-l border-slate-200 bg-slate-50/70 p-4 flex flex-col justify-between gap-4 overflow-y-auto">
        <div className="space-y-4">
          <h3 className="text-xs font-semibold text-slate-900 uppercase tracking-wider">
            {t.batchRuleTitle}
          </h3>

          <div className="rounded-xl bg-white border border-slate-200 p-3.5 space-y-2.5 text-xs">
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
                  onChange={(e) => setRule((r) => ({ ...r, [key]: e.target.checked }))}
                  className="h-4 w-4 mt-0.5 rounded border-slate-300 text-emerald-600"
                />
                <span className="text-slate-700 leading-snug">{label}</span>
              </label>
            ))}
          </div>

          <div className="rounded-xl bg-white border border-emerald-200 p-3.5 space-y-2.5 text-xs">
            {(
              [
                ['protectBuiltIn', t.ruleProtectBuiltin],
                ['protectReferenced', t.ruleProtectReferenced],
                ['removeOrphanExternalLinks', t.ruleRemoveOrphanExt],
              ] as const
            ).map(([key, label]) => (
              <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={rule[key]}
                  onChange={(e) => setRule((r) => ({ ...r, [key]: e.target.checked }))}
                  className="h-4 w-4 mt-0.5 rounded border-slate-300 text-emerald-600"
                />
                <span className="text-slate-700 leading-snug">{label}</span>
              </label>
            ))}
          </div>
        </div>

        <button
          type="button"
          disabled={items.length === 0 || running}
          onClick={handleRunBatchClean}
          className="w-full inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700 disabled:opacity-40 disabled:cursor-not-allowed"
        >
          <Play className="h-3.5 w-3.5" />
          {t.batchRunClean} ({totalToCleanFiles})
        </button>
      </aside>
    </div>
  );
};
