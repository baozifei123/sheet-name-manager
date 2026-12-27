import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpRight,
  CheckCircle2,
  Download,
  Edit3,
  ExternalLink,
  Eye,
  EyeOff,
  FileSpreadsheet,
  Link2,
  Plus,
  Redo2,
  RotateCcw,
  Search,
  Shield,
  Sparkles,
  Trash2,
  Undo2,
  Upload,
  Wand2,
} from 'lucide-react';
import {
  buildCleanedFileName,
  entriesToDrafts,
  exportRowsToCsv,
  exportRowsToJson,
  extractErrorTokens,
  extractExternalRefs,
  isBuiltInName,
  makeScopeKey,
  type DefinedNameDraft,
  type DefinedNameEntry,
  type DiagnosticCategory,
  type ImportedNameRow,
  type NameReference,
  type WorkbookAnalysis,
} from '../core';
import { writeWorkbookChangesAsync } from '../workers/ooxmlClient';
import { fmt, type Translations } from '../i18n';
import {
  isTauriRuntime,
  openInSystemApp,
  saveOfficeBytes,
  saveTextFile,
} from '../platform/bridge';
import { loadPreferences, savePreferences } from '../platform/preferences';
import { useUndoRedo } from '../hooks/useUndoRedo';
import { BatchRenameModal } from './BatchRenameModal';
import { ConfirmDialog } from './ConfirmDialog';
import { ImportModal } from './ImportModal';
import { NameEditModal } from './NameEditModal';
import { SmartCleanModal } from './SmartCleanModal';
import { CopyButton } from './shared/CopyButton';
import { ExportMenu } from './shared/ExportMenu';
import { ResizableInspector } from './shared/ResizableInspector';
import {
  SortableTh,
  nextSortState,
  useTableVirtualizer,
  type SortState,
} from './shared/VirtualTableSupport';

interface SingleFileWorkspaceProps {
  t: Translations;
  analysis: WorkbookAnalysis;
  rawBytes: Uint8Array;
  isOpenInApp?: boolean;
  isActiveView?: boolean;
  onDirtyChange?: (dirty: boolean) => void;
  onSwitchToLive?: () => void;
  onOpenFile: () => void;
  onToast: (message: string, tone?: 'success' | 'info' | 'error') => void;
}

type FilterKey = 'all' | DiagnosticCategory;

interface MergedRow {
  draft: DefinedNameDraft;
  original?: DefinedNameEntry;
  scopeName: string;
  isBuiltIn: boolean;
  categories: DiagnosticCategory[];
  errorTokens: string[];
  externalTargets: string[];
  conflictScopes: string[];
  references: NameReference[];
  isModified: boolean;
  isNew: boolean;
}

function formatBytes(size: number): string {
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
  return `${(size / (1024 * 1024)).toFixed(2)} MB`;
}

function getHealthBadgeClass(score: number): string {
  if (score >= 85) return 'aw-badge aw-badge-ok';
  if (score >= 60) return 'aw-badge aw-badge-warn';
  return 'aw-badge aw-badge-danger';
}

export const SingleFileWorkspace: React.FC<SingleFileWorkspaceProps> = ({
  t,
  analysis,
  rawBytes,
  isOpenInApp,
  isActiveView = true,
  onDirtyChange,
  onSwitchToLive,
  onOpenFile,
  onToast,
}) => {
  const history = useUndoRedo<{ drafts: DefinedNameDraft[]; inlineDeletedIds: string[] }>({
    drafts: entriesToDrafts(analysis.names),
    inlineDeletedIds: [],
  });
  const drafts = history.present.drafts;
  const inlineDeletedIds = useMemo(
    () => new Set(history.present.inlineDeletedIds),
    [history.present.inlineDeletedIds],
  );
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [activeId, setActiveId] = useState<string | null>(() => analysis.names[0]?.id ?? null);
  const [filter, setFilter] = useState<FilterKey>('all');
  const [search, setSearch] = useState('');
  const [regexMode, setRegexMode] = useState(false);
  const [inspectorTab, setInspectorTab] = useState<'details' | 'external'>('details');
  const [inspectorOpen, setInspectorOpen] = useState(true);

  const [editModal, setEditModal] = useState<{ mode: 'add' | 'edit'; draft?: DefinedNameDraft } | null>(
    null,
  );
  const [showBatchRename, setShowBatchRename] = useState(false);
  const [showImport, setShowImport] = useState(false);
  const [pendingDeleteIds, setPendingDeleteIds] = useState<string[] | null>(null);
  const [showSaveModal, setShowSaveModal] = useState(false);
  const [removeOrphanExtOnSave, setRemoveOrphanExtOnSave] = useState(true);
  const [createBackupOnOverwrite, setCreateBackupOnOverwrite] = useState(
    () => loadPreferences().createBackupOnOverwrite,
  );
  const [pivotWarnings, setPivotWarnings] = useState<string[]>([]);
  const [showSmartCleanModal, setShowSmartCleanModal] = useState(false);
  const searchInputRef = useRef<HTMLInputElement>(null);

  const commitDrafts = useCallback(
    (updater: (prev: DefinedNameDraft[]) => DefinedNameDraft[]) => {
      history.commit((prev) => ({ ...prev, drafts: updater(prev.drafts) }));
    },
    [history],
  );

  const handleUndo = history.undo;
  const handleRedo = history.redo;

  const originalById = useMemo(
    () => new Map(analysis.names.map((n) => [n.id, n])),
    [analysis.names],
  );

  const sheetByIndex = useMemo(
    () => new Map(analysis.sheets.map((s) => [s.index, s.name])),
    [analysis.sheets],
  );

  const mergedRows: MergedRow[] = useMemo(() => {
    const extTargetByIndex = new Map(analysis.externalLinks.map((l) => [l.index, l.target]));
    const scopesByLowerName = new Map<string, Array<{ id: string; scopeName: string }>>();
    for (const d of drafts) {
      const k = d.name.toLowerCase();
      const sName =
        d.localSheetId === null
          ? t.scopeWorkbook
          : (sheetByIndex.get(d.localSheetId) ?? `Sheet #${d.localSheetId + 1}`);
      const list = scopesByLowerName.get(k);
      if (list) list.push({ id: d.id, scopeName: sName });
      else scopesByLowerName.set(k, [{ id: d.id, scopeName: sName }]);
    }

    return drafts.map((draft) => {
      const orig = originalById.get(draft.id);
      const scopeName =
        draft.localSheetId === null
          ? t.scopeWorkbook
          : (sheetByIndex.get(draft.localSheetId) ?? `Sheet #${draft.localSheetId + 1}`);
      const builtIn = isBuiltInName(draft.name);
      const references = orig?.references ?? [];

      const errorTokens = extractErrorTokens(draft.refersTo);
      if (
        draft.localSheetId !== null &&
        (draft.localSheetId < 0 || !sheetByIndex.has(draft.localSheetId))
      ) {
        errorTokens.push('#INVALID_SCOPE');
      }
      const extInfo = extractExternalRefs(draft.refersTo);
      const externalTargets = extInfo.rawRefs.map((raw) => {
        const m = /^\[(\d+)\]$/.exec(raw);
        if (m) {
          const target = extTargetByIndex.get(Number.parseInt(m[1], 10));
          return target ? `${raw} ${target}` : raw;
        }
        return raw;
      });
      const conflictScopes = (scopesByLowerName.get(draft.name.toLowerCase()) ?? [])
        .filter((s) => s.id !== draft.id)
        .map((s) => s.scopeName);

      const hasDynamicRef = references.some((r) => r.sourceType === 'indirect');
      const categories: DiagnosticCategory[] = [];
      if (builtIn) categories.push('builtin');
      if (errorTokens.length > 0) categories.push('error');
      if (extInfo.rawRefs.length > 0) categories.push('external');
      if (draft.hidden) categories.push('hidden');
      if (hasDynamicRef) categories.push('dynamicRef');
      if (!builtIn && references.length === 0) categories.push('unused');
      if (!builtIn && conflictScopes.length > 0) categories.push('conflict');

      const isNew = !orig;
      const isModified =
        !orig ||
        orig.name !== draft.name ||
        orig.refersTo !== draft.refersTo ||
        orig.localSheetId !== draft.localSheetId ||
        orig.hidden !== draft.hidden ||
        orig.comment !== draft.comment;

      return {
        draft,
        original: orig,
        scopeName,
        isBuiltIn: builtIn,
        categories,
        errorTokens,
        externalTargets,
        conflictScopes,
        references,
        isModified,
        isNew,
      };
    });
  }, [drafts, originalById, sheetByIndex, analysis.externalLinks, t.scopeWorkbook]);

  const filterCounts = useMemo(() => {
    const counts: Record<FilterKey, number> = {
      all: mergedRows.length,
      error: 0,
      external: 0,
      hidden: 0,
      dynamicRef: 0,
      unused: 0,
      conflict: 0,
      builtin: 0,
    };
    for (const row of mergedRows) {
      for (const c of row.categories) counts[c]++;
    }
    return counts;
  }, [mergedRows]);

  const [sort, setSort] = useState<SortState<'name' | 'scope' | 'refs' | 'status'> | null>(null);
  const tableScrollRef = useRef<HTMLDivElement>(null);

  const regexInvalid = useMemo(() => {
    if (!regexMode || !search.trim()) return false;
    try {
      new RegExp(search.trim(), 'i');
      return false;
    } catch {
      return true;
    }
  }, [regexMode, search]);

  const filteredRows = useMemo(() => {
    let list = mergedRows;
    if (filter !== 'all') {
      list = list.filter((r) => r.categories.includes(filter));
    }
    if (search.trim()) {
      const q = search.trim();
      if (regexMode) {
        try {
          const re = new RegExp(q, 'i');
          list = list.filter(
            (r) =>
              re.test(r.draft.name) ||
              re.test(r.draft.refersTo) ||
              re.test(r.draft.comment) ||
              re.test(r.scopeName),
          );
        } catch {
          return [];
        }
      } else {
        const lower = q.toLowerCase();
        list = list.filter(
          (r) =>
            r.draft.name.toLowerCase().includes(lower) ||
            r.draft.refersTo.toLowerCase().includes(lower) ||
            r.draft.comment.toLowerCase().includes(lower) ||
            r.scopeName.toLowerCase().includes(lower),
        );
      }
    }
    if (sort) {
      const dir = sort.dir === 'asc' ? 1 : -1;
      list = [...list].sort((a, b) => {
        switch (sort.key) {
          case 'name':
            return a.draft.name.localeCompare(b.draft.name) * dir;
          case 'scope':
            return a.scopeName.localeCompare(b.scopeName) * dir;
          case 'refs':
            return (a.references.length - b.references.length) * dir;
          case 'status':
            return (a.categories.length - b.categories.length) * dir;
        }
      });
    }
    return list;
  }, [mergedRows, filter, search, regexMode, sort]);

  const { virtualizer, virtualItems, paddingTop, paddingBottom } = useTableVirtualizer(
    filteredRows.length,
    tableScrollRef,
    42,
  );

  // Diff stats vs original workbook
  const diffStats = useMemo(() => {
    const keptIds = new Set<string>();
    let added = 0;
    let modified = 0;
    let renamed = 0;
    for (const d of drafts) {
      const orig = originalById.get(d.id);
      if (!orig) {
        added++;
        continue;
      }
      keptIds.add(orig.id);
      if (orig.name !== d.name) renamed++;
      if (
        orig.name !== d.name ||
        orig.refersTo !== d.refersTo ||
        orig.localSheetId !== d.localSheetId ||
        orig.hidden !== d.hidden ||
        orig.comment !== d.comment
      ) {
        modified++;
      }
    }
    const removed = analysis.names.length - keptIds.size;
    return {
      added,
      removed,
      modified,
      renamed,
      hasChanges: added > 0 || removed > 0 || modified > 0,
    };
  }, [drafts, originalById, analysis.names.length]);

  useEffect(() => {
    onDirtyChange?.(diffStats.hasChanges);
  }, [diffStats.hasChanges, onDirtyChange]);

  const activeRow = useMemo(
    () => mergedRows.find((r) => r.draft.id === activeId) ?? null,
    [mergedRows, activeId],
  );

  const requestDelete = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      const rows = mergedRows.filter((r) => ids.includes(r.draft.id));
      const hasBuiltIn = rows.some((r) => r.isBuiltIn);
      const hasReferenced = rows.some((r) => r.references.length > 0);
      if (hasBuiltIn || hasReferenced) {
        setPendingDeleteIds(ids);
        return;
      }
      executeDelete(ids);
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [mergedRows],
  );

  const executeDelete = (ids: string[], inlineBeforeDelete = false) => {
    const idSet = new Set(ids);
    history.commit((prev) => ({
      drafts: prev.drafts.filter((d) => !idSet.has(d.id)),
      inlineDeletedIds: inlineBeforeDelete
        ? Array.from(new Set([...prev.inlineDeletedIds, ...ids]))
        : prev.inlineDeletedIds,
    }));
    setSelectedIds((prev) => {
      const next = new Set(prev);
      for (const id of ids) next.delete(id);
      return next;
    });
    if (activeId && idSet.has(activeId)) {
      setActiveId(null);
    }
    setPendingDeleteIds(null);
  };

  useEffect(() => {
    if (!isActiveView) return;
    const anyModalOpen = Boolean(
      editModal ||
        showBatchRename ||
        showImport ||
        pendingDeleteIds ||
        showSaveModal ||
        showSmartCleanModal,
    );
    const onKeyDown = (e: KeyboardEvent) => {
      const key = e.key.toLowerCase();
      if ((e.ctrlKey || e.metaKey) && key === 'f') {
        e.preventDefault();
        searchInputRef.current?.focus();
        searchInputRef.current?.select();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && key === 's') {
        e.preventDefault();
        if (!anyModalOpen) setShowSaveModal(true);
        return;
      }
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT')
      ) {
        return;
      }
      if (anyModalOpen) return;
      if ((e.ctrlKey || e.metaKey) && key === 'z' && !e.shiftKey) {
        e.preventDefault();
        handleUndo();
      } else if ((e.ctrlKey || e.metaKey) && (key === 'y' || (e.shiftKey && key === 'z'))) {
        e.preventDefault();
        handleRedo();
      } else if (e.key === 'Delete') {
        const targets = selectedIds.size > 0 ? Array.from(selectedIds) : activeId ? [activeId] : [];
        if (targets.length > 0) {
          e.preventDefault();
          requestDelete(targets);
        }
      } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        if (filteredRows.length === 0) return;
        e.preventDefault();
        const curIdx = filteredRows.findIndex((r) => r.draft.id === activeId);
        const nextIdx =
          e.key === 'ArrowDown'
            ? Math.min(filteredRows.length - 1, curIdx < 0 ? 0 : curIdx + 1)
            : Math.max(0, curIdx < 0 ? 0 : curIdx - 1);
        setActiveId(filteredRows[nextIdx].draft.id);
        virtualizer.scrollToIndex(nextIdx, { align: 'auto' });
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    isActiveView,
    editModal,
    showBatchRename,
    showImport,
    pendingDeleteIds,
    showSaveModal,
    showSmartCleanModal,
    handleUndo,
    handleRedo,
    selectedIds,
    activeId,
    requestDelete,
    filteredRows,
    virtualizer,
  ]);

  const handleToggleVisibility = (ids: string[], hidden: boolean) => {
    const idSet = new Set(ids);
    commitDrafts((prev) => prev.map((d) => (idSet.has(d.id) ? { ...d, hidden } : d)));
  };

  const handleSmartClean = () => {
    setShowSmartCleanModal(true);
  };

  const handleSaveExport = async () => {
    try {
      const res = await writeWorkbookChangesAsync(rawBytes, {
        drafts,
        inlineDeletedIds: Array.from(inlineDeletedIds),
        removeOrphanExternalLinks: removeOrphanExtOnSave,
      });
      const suggested = buildCleanedFileName(analysis.fileName);
      const savedPath = await saveOfficeBytes(res.bytes, suggested, analysis.filePath, {
        document: false,
        createBackupOnOverwrite,
      });
      setShowSaveModal(false);
      if (res.summary.pivotWarnings.length > 0) {
        setPivotWarnings(
          res.summary.pivotWarnings.map((w) =>
            w.newName
              ? `${w.location}: ${w.oldName} → ${w.newName} (${w.filePath})`
              : `${w.location}: ${w.oldName} (${w.filePath})`,
          ),
        );
      } else {
        setPivotWarnings([]);
      }
      if (savedPath) {
        onToast(
          fmt(t.saveSuccessToast, {
            file: savedPath,
            rewritten: res.summary.rewrittenFormulaCount,
            ext: res.summary.removedExternalLinkCount,
          }),
          'success',
        );
      }
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleExportText = async (
    content: string,
    suggestedName: string,
    filterName: string,
    ext: string,
  ) => {
    try {
      const saved = await saveTextFile(content, suggestedName, filterName, ext);
      if (saved) {
        onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
      }
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleImport = (rows: ImportedNameRow[], strategy: 'skip' | 'overwrite') => {
    const sheetNameToIdx = new Map(analysis.sheets.map((s) => [s.name.toLowerCase(), s.index]));
    commitDrafts((prev) => {
      const next = [...prev];
      const indexByKey = new Map(next.map((d, i) => [makeScopeKey(d.name, d.localSheetId), i]));
      for (const row of rows) {
        const scopeLower = row.scope.toLowerCase();
        const localSheetId =
          scopeLower === 'workbook' || scopeLower === '工作簿'
            ? null
            : (sheetNameToIdx.get(scopeLower) ?? null);
        const key = makeScopeKey(row.name, localSheetId);
        const existingIdx = indexByKey.get(key);
        if (existingIdx !== undefined) {
          if (strategy === 'overwrite') {
            next[existingIdx] = {
              ...next[existingIdx],
              refersTo: row.refersTo,
              hidden: row.hidden,
              comment: row.comment,
            };
          }
        } else {
          const created: DefinedNameDraft = {
            id: `imp_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
            name: row.name,
            refersTo: row.refersTo,
            localSheetId,
            hidden: row.hidden,
            comment: row.comment,
            extraAttributes: {},
          };
          indexByKey.set(key, next.length);
          next.push(created);
        }
      }
      return next;
    });
    setShowImport(false);
  };

  const toggleSelectAllVisible = () => {
    const visibleIds = filteredRows.map((r) => r.draft.id);
    const allSelected = visibleIds.length > 0 && visibleIds.every((id) => selectedIds.has(id));
    if (allSelected) {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const id of visibleIds) next.delete(id);
        return next;
      });
    } else {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const id of visibleIds) next.add(id);
        return next;
      });
    }
  };

  const renderCategoryBadge = (cat: DiagnosticCategory) => {
    switch (cat) {
      case 'error':
        return (
          <span key={cat} className="aw-badge aw-badge-danger">
            {t.filterError}
          </span>
        );
      case 'external':
        return (
          <span key={cat} className="aw-badge aw-badge-orange">
            {t.filterExternal}
          </span>
        );
      case 'hidden':
        return (
          <span key={cat} className="aw-badge aw-badge-purple">
            {t.filterHidden}
          </span>
        );
      case 'unused':
        return (
          <span key={cat} className="aw-badge aw-badge-neutral">
            {t.filterUnused}
          </span>
        );
      case 'conflict':
        return (
          <span key={cat} className="aw-badge aw-badge-warn">
            {t.filterConflict}
          </span>
        );
      case 'builtin':
        return (
          <span key={cat} className="aw-badge aw-badge-info">
            <Shield className="h-2.5 w-2.5" />
            {t.filterBuiltin}
          </span>
        );
      case 'dynamicRef':
        return (
          <span key={cat} className="aw-badge aw-badge-warn">
            <AlertTriangle className="h-2.5 w-2.5" />
            {t.filterDynamicRef}
          </span>
        );
    }
  };

  const getSourceLabel = (sourceType: NameReference['sourceType']): string => {
    switch (sourceType) {
      case 'cell':
        return t.sourceCell;
      case 'definedName':
        return t.sourceDefinedName;
      case 'dataValidation':
        return t.sourceDataValidation;
      case 'conditionalFormatting':
        return t.sourceConditionalFormatting;
      case 'table':
        return t.sourceTable;
      case 'chart':
        return t.sourceChart;
      case 'pivotTable':
        return t.sourcePivotTable;
      case 'sparkline':
        return t.sourceSparkline;
      case 'control':
        return t.sourceControl;
      case 'queryTable':
        return t.sourceQueryTable;
      case 'indirect':
        return t.sourceIndirect;
    }
  };

  const pendingDeleteStats = useMemo(() => {
    if (!pendingDeleteIds) {
      return { builtInCount: 0, referencedCount: 0, dynamicRefCount: 0, affectedCells: 0 };
    }
    const rows = mergedRows.filter((r) => pendingDeleteIds.includes(r.draft.id));
    let affectedCells = 0;
    let hasShared = false;
    for (const r of rows) {
      for (const ref of r.references) {
        const c = ref.affectedCellCount ?? 1;
        affectedCells += c;
        if (c > 1) hasShared = true;
      }
    }
    return {
      builtInCount: rows.filter((r) => r.isBuiltIn).length,
      referencedCount: rows.filter((r) => r.references.length > 0).length,
      dynamicRefCount: rows.filter((r) => r.categories.includes('dynamicRef')).length,
      affectedCells: hasShared ? affectedCells : 0,
    };
  }, [pendingDeleteIds, mergedRows]);

  const filterTabs: Array<{ key: FilterKey; label: string; dotVar?: string }> = [
    { key: 'all', label: t.filterAll },
    { key: 'error', label: t.filterError, dotVar: 'var(--status-danger-dot)' },
    { key: 'external', label: t.filterExternal, dotVar: 'var(--status-orange-dot)' },
    { key: 'hidden', label: t.filterHidden, dotVar: 'var(--status-purple-dot)' },
    { key: 'dynamicRef', label: t.filterDynamicRef, dotVar: 'var(--status-warn-dot)' },
    { key: 'unused', label: t.filterUnused, dotVar: 'var(--text-faint)' },
    { key: 'conflict', label: t.filterConflict, dotVar: 'var(--status-warn-dot)' },
    { key: 'builtin', label: t.filterBuiltin, dotVar: 'var(--status-info-dot)' },
  ];

  return (
    <div className="flex flex-col h-full min-h-0 bg-canvas">
      {/* Compact File Summary & Primary Action Strip */}
      <div className="shrink-0 bg-surface border-b border-hairline px-4 py-2 flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex items-center gap-2.5 min-w-0">
          <div className="h-8 w-8 rounded-md bg-accent-soft border border-accent-border flex items-center justify-center shrink-0">
            <FileSpreadsheet className="h-4 w-4 text-accent-text" />
          </div>
          <div className="min-w-0">
            <div className="flex items-center gap-1.5 flex-wrap">
              <h2
                className="text-[13px] font-semibold text-ink truncate max-w-[260px] xl:max-w-md"
                title={analysis.fileName}
              >
                {analysis.fileName}
              </h2>
              <span className={getHealthBadgeClass(analysis.healthScore)}>
                {t.healthScore} {analysis.healthScore}
              </span>
              {analysis.hasMacros && (
                <span className="aw-badge aw-badge-info">
                  <Shield className="h-3 w-3" />
                  {t.macrosProtected}
                </span>
              )}
              {diffStats.hasChanges && (
                <span className="aw-badge aw-badge-warn">{t.unsavedChanges}</span>
              )}
            </div>
            <div className="text-[11px] text-ink-muted flex items-center gap-2 mt-0.5 tabular-nums">
              <span>{formatBytes(analysis.fileSize)}</span>
              <span className="text-ink-faint">·</span>
              <span>
                {analysis.sheets.length} {t.sheetsCount}
              </span>
              {analysis.filePath && (
                <>
                  <span className="text-ink-faint">·</span>
                  <span className="truncate max-w-sm font-mono text-ink-faint">
                    {analysis.filePath}
                  </span>
                </>
              )}
            </div>
          </div>
        </div>

        <div className="flex items-center gap-1.5 flex-wrap">
          <button type="button" onClick={onOpenFile} className="aw-btn">
            {t.openFile}
          </button>

          {isTauriRuntime() && analysis.filePath && (
            <button
              type="button"
              onClick={() => openInSystemApp(analysis.filePath!)}
              className="aw-btn"
            >
              <ExternalLink className="h-3.5 w-3.5 text-ink-muted" />
              {t.openWithSystem}
            </button>
          )}

          <div className="h-4 w-px bg-hairline mx-0.5" />

          <button type="button" onClick={handleSmartClean} className="aw-btn">
            <Sparkles className="h-3.5 w-3.5 text-accent-text" />
            {t.smartClean}
          </button>

          {filterCounts.hidden > 0 && (
            <button
              type="button"
              onClick={() =>
                handleToggleVisibility(
                  mergedRows.filter((r) => r.draft.hidden).map((r) => r.draft.id),
                  false,
                )
              }
              className="aw-btn"
            >
              <Eye className="h-3.5 w-3.5 text-ink-muted" />
              {t.unhideAll}
            </button>
          )}

          <div className="inline-flex items-center rounded-md border border-strong bg-surface overflow-hidden h-[28px]">
            <button
              type="button"
              disabled={!history.canUndo}
              onClick={handleUndo}
              title={`${t.undo} (Ctrl+Z)`}
              className="px-2 h-full text-ink-secondary hover:bg-subtle hover:text-ink disabled:opacity-35 disabled:cursor-not-allowed cursor-pointer"
            >
              <Undo2 className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              disabled={!history.canRedo}
              onClick={handleRedo}
              title={`${t.redo} (Ctrl+Y)`}
              className="px-2 h-full border-l border-strong text-ink-secondary hover:bg-subtle hover:text-ink disabled:opacity-35 disabled:cursor-not-allowed cursor-pointer"
            >
              <Redo2 className="h-3.5 w-3.5" />
            </button>
          </div>

          {diffStats.hasChanges && (
            <button
              type="button"
              onClick={() => {
                history.commit({ drafts: entriesToDrafts(analysis.names), inlineDeletedIds: [] });
                setSelectedIds(new Set());
              }}
              className="aw-btn"
            >
              <RotateCcw className="h-3.5 w-3.5 text-ink-muted" />
              {t.resetChanges}
            </button>
          )}

          <button
            type="button"
            onClick={() => setShowSaveModal(true)}
            className="aw-btn aw-btn-primary"
          >
            <Download className="h-3.5 w-3.5" />
            {t.saveAsNew}
          </button>
        </div>
      </div>

      {/* Open-in-App Warning Banner (bypassed lock read) */}
      {isOpenInApp && (
        <div
          className="shrink-0 border-b px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 text-xs"
          style={{
            backgroundColor: 'var(--status-warn-bg)',
            borderColor: 'var(--status-warn-border)',
            color: 'var(--status-warn-text)',
          }}
        >
          <div className="flex items-center gap-2 min-w-0">
            <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
            <span>{t.openInAppWarning}</span>
          </div>
          {isTauriRuntime() && onSwitchToLive && (
            <button
              type="button"
              onClick={onSwitchToLive}
              className="aw-btn aw-btn-primary h-6 text-[11px]"
            >
              {t.switchToLiveBtn}
            </button>
          )}
        </div>
      )}

      {/* PivotTable Warning Banner after save */}
      {pivotWarnings.length > 0 && (
        <div
          className="shrink-0 border-b px-4 py-2 flex items-start justify-between gap-3 text-xs"
          style={{
            backgroundColor: 'var(--status-warn-bg)',
            borderColor: 'var(--status-warn-border)',
            color: 'var(--status-warn-text)',
          }}
        >
          <div className="flex items-start gap-2 min-w-0">
            <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" />
            <div className="space-y-0.5 select-text">
              <div className="font-semibold">{t.savePivotWarningsTitle}</div>
              <ul className="list-disc pl-4 space-y-0.5 text-[11px] font-mono">
                {pivotWarnings.map((w, idx) => (
                  <li key={idx}>{w}</li>
                ))}
              </ul>
            </div>
          </div>
          <button
            type="button"
            onClick={() => setPivotWarnings([])}
            className="aw-icon-btn shrink-0"
            aria-label={t.close}
          >
            ×
          </button>
        </div>
      )}

      {/* Compact Filter Pills + Search + Secondary Tools Strip */}
      <div className="shrink-0 bg-subtle/70 border-b border-hairline px-4 py-1.5 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-1 flex-wrap">
          {filterTabs.map((tab) => {
            const count = filterCounts[tab.key];
            const active = filter === tab.key;
            return (
              <button
                key={tab.key}
                type="button"
                onClick={() => setFilter(tab.key)}
                className={`inline-flex items-center gap-1.5 rounded-md px-2 py-1 text-[11.5px] font-medium transition border cursor-pointer ${
                  active
                    ? 'bg-accent-soft text-accent-text border-accent-border'
                    : 'bg-surface text-ink-secondary border-hairline hover:border-strong hover:text-ink'
                }`}
              >
                {tab.dotVar && (
                  <span
                    className="h-1.5 w-1.5 rounded-full shrink-0"
                    style={{ backgroundColor: tab.dotVar }}
                  />
                )}
                <span>{tab.label}</span>
                <span className="text-[11px] tabular-nums text-ink-muted">{count}</span>
              </button>
            );
          })}
        </div>

        <div className="flex items-center gap-1.5 flex-wrap">
          <div className="relative">
            <Search className="h-3.5 w-3.5 text-ink-faint absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              ref={searchInputRef}
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t.searchPlaceholder}
              title={regexInvalid ? t.invalidRegexHint : undefined}
              className={`aw-input h-[28px] w-40 xl:w-52 pl-8 pr-11 ${
                regexInvalid ? 'aw-input-danger' : ''
              }`}
            />
            <button
              type="button"
              onClick={() => setRegexMode((v) => !v)}
              title="Regex"
              className={`absolute right-1 top-1/2 -translate-y-1/2 rounded px-1.5 py-0.5 text-[10px] font-mono font-semibold border cursor-pointer transition ${
                regexMode
                  ? 'bg-accent text-accent-fg border-accent'
                  : 'bg-subtle text-ink-muted border-hairline hover:text-ink'
              }`}
            >
              .*
            </button>
          </div>

          <button
            type="button"
            onClick={() => setEditModal({ mode: 'add' })}
            className="aw-btn"
          >
            <Plus className="h-3.5 w-3.5 text-accent-text" />
            {t.addName}
          </button>

          <button type="button" onClick={() => setShowImport(true)} className="aw-btn">
            <Upload className="h-3.5 w-3.5 text-ink-muted" />
            {t.importNames}
          </button>

          <ExportMenu
            label={t.exportMenuBtn}
            items={[
              {
                label: t.exportCsv,
                onClick: () =>
                  void handleExportText(
                    exportRowsToCsv(
                      mergedRows.map((r) => ({
                        name: r.draft.name,
                        scopeName: r.scopeName,
                        refersTo: r.draft.refersTo,
                        hidden: r.draft.hidden,
                        isBuiltIn: r.isBuiltIn,
                        referenceCount: r.references.length,
                        categories: r.categories,
                        comment: r.draft.comment,
                      })),
                    ),
                    `${analysis.fileName.replace(/\.[^.]+$/, '')}_names.csv`,
                    'CSV',
                    'csv',
                  ),
              },
              {
                label: t.exportJson,
                onClick: () =>
                  void handleExportText(
                    exportRowsToJson(
                      analysis.fileName,
                      mergedRows.map((r) => ({
                        name: r.draft.name,
                        scopeName: r.scopeName,
                        refersTo: r.draft.refersTo,
                        hidden: r.draft.hidden,
                        isBuiltIn: r.isBuiltIn,
                        referenceCount: r.references.length,
                        categories: r.categories,
                        comment: r.draft.comment,
                      })),
                    ),
                    `${analysis.fileName.replace(/\.[^.]+$/, '')}_names.json`,
                    'JSON',
                    'json',
                  ),
              },
            ]}
          />
        </div>
      </div>

      {/* Bulk Action Bar when items selected */}
      {selectedIds.size > 0 && (
        <div className="shrink-0 bg-accent-soft border-b border-accent-border text-ink px-4 py-1.5 flex items-center justify-between gap-3 text-xs">
          <span className="font-semibold text-accent-text tabular-nums">
            {fmt(t.selectedCount, { n: selectedIds.size })}
          </span>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => setShowBatchRename(true)}
              className="aw-btn h-7"
            >
              <Wand2 className="h-3.5 w-3.5 text-ink-muted" />
              {t.batchRename}
            </button>
            <button
              type="button"
              onClick={() => handleToggleVisibility(Array.from(selectedIds), false)}
              className="aw-btn h-7"
            >
              <Eye className="h-3.5 w-3.5 text-ink-muted" />
              {t.batchShow}
            </button>
            <button
              type="button"
              onClick={() => handleToggleVisibility(Array.from(selectedIds), true)}
              className="aw-btn h-7"
            >
              <EyeOff className="h-3.5 w-3.5 text-ink-muted" />
              {t.batchHide}
            </button>
            <button
              type="button"
              onClick={() => requestDelete(Array.from(selectedIds))}
              className="aw-btn aw-btn-danger h-7"
            >
              <Trash2 className="h-3.5 w-3.5" />
              {t.batchDelete}
            </button>
            <button
              type="button"
              onClick={() => setSelectedIds(new Set())}
              className="aw-btn aw-btn-ghost h-7"
            >
              {t.clearSelection}
            </button>
          </div>
        </div>
      )}

      {/* Split Pane: Left Table + Collapsible & Resizable Reference Inspector */}
      <div className="flex-1 min-h-0 flex overflow-hidden">
        {/* Left: Names Table */}
        <div ref={tableScrollRef} className="flex-1 min-w-0 overflow-auto bg-surface">
          <table className="w-full min-w-[660px] text-left border-collapse">
            <thead className="aw-table-head">
              <tr>
                <th className="w-9 px-3 py-2">
                  <input
                    type="checkbox"
                    checked={
                      filteredRows.length > 0 &&
                      filteredRows.every((r) => selectedIds.has(r.draft.id))
                    }
                    onChange={toggleSelectAllVisible}
                    className="h-3.5 w-3.5 rounded"
                  />
                </th>
                <SortableTh
                  label={t.colName}
                  sortKey="name"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2"
                />
                <SortableTh
                  label={t.colScope}
                  sortKey="scope"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2 w-28"
                />
                <th className="px-3 py-2">{t.colRefersTo}</th>
                <SortableTh
                  label={t.colRefs}
                  sortKey="refs"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  align="right"
                  className="px-3 py-2 w-20 text-right"
                />
                <SortableTh
                  label={t.colStatus}
                  sortKey="status"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2 w-40"
                />
                <th className="px-3 py-2 w-24 text-right">{t.colActions}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-border-subtle text-xs">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-16 text-center text-ink-faint">
                    {t.noMatchingNames}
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
                    const isActive = row.draft.id === activeId;
                    const isChecked = selectedIds.has(row.draft.id);
                    return (
                      <tr
                        key={row.draft.id}
                        onClick={() => {
                          setActiveId(row.draft.id);
                          setInspectorTab('details');
                        }}
                        className={`cursor-pointer transition-colors ${
                          isActive
                            ? 'aw-row-active'
                            : isChecked
                              ? 'bg-subtle/70'
                              : 'hover:bg-subtle/50'
                        }`}
                      >
                        <td
                          className="px-3 py-2"
                          onClick={(e) => {
                            e.stopPropagation();
                          }}
                        >
                          <input
                            type="checkbox"
                            checked={isChecked}
                            onChange={() => {
                              setSelectedIds((prev) => {
                                const next = new Set(prev);
                                if (next.has(row.draft.id)) next.delete(row.draft.id);
                                else next.add(row.draft.id);
                                return next;
                              });
                            }}
                            className="h-3.5 w-3.5 rounded"
                          />
                        </td>
                        <td
                          className="px-3 py-2 font-mono font-medium text-ink max-w-[200px] truncate"
                          title={row.draft.name}
                        >
                          <div className="flex items-center gap-1.5">
                            <span className="truncate">{row.draft.name}</span>
                            {row.isModified && (
                              <span
                                className="h-1.5 w-1.5 rounded-full shrink-0"
                                style={{ backgroundColor: 'var(--status-warn-dot)' }}
                                title={t.unsavedChanges}
                              />
                            )}
                          </div>
                        </td>
                        <td
                          className="px-3 py-2 text-ink-secondary truncate max-w-[120px]"
                          title={row.scopeName}
                        >
                          {row.scopeName}
                        </td>
                        <td
                          className="px-3 py-2 font-mono text-[11px] text-ink-muted max-w-[280px] truncate"
                          title={`=${row.draft.refersTo}`}
                        >
                          ={row.draft.refersTo}
                        </td>
                        <td className="px-3 py-2 text-right tabular-nums">
                          <span
                            className={`inline-flex items-center justify-center rounded-full px-2 py-0.5 text-[11px] font-medium ${
                              row.references.length > 0
                                ? 'bg-accent-soft text-accent-text'
                                : 'text-ink-faint'
                            }`}
                          >
                            {row.references.length}
                          </span>
                        </td>
                        <td className="px-3 py-2">
                          <div className="flex flex-wrap gap-1">
                            {row.categories.length === 0 ? (
                              <span
                                className="inline-flex items-center gap-0.5 text-[11px]"
                                style={{ color: 'var(--status-ok-text)' }}
                              >
                                <CheckCircle2 className="h-3 w-3" />
                                OK
                              </span>
                            ) : (
                              row.categories.map(renderCategoryBadge)
                            )}
                          </div>
                        </td>
                        <td
                          className="px-3 py-2 text-right"
                          onClick={(e) => e.stopPropagation()}
                        >
                          <div className="inline-flex items-center gap-0.5">
                            <button
                              type="button"
                              onClick={() => setEditModal({ mode: 'edit', draft: row.draft })}
                              title={t.editNameTitle}
                              className="aw-icon-btn"
                            >
                              <Edit3 className="h-3.5 w-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                handleToggleVisibility([row.draft.id], !row.draft.hidden)
                              }
                              title={row.draft.hidden ? t.batchShow : t.batchHide}
                              className="aw-icon-btn"
                            >
                              {row.draft.hidden ? (
                                <EyeOff
                                  className="h-3.5 w-3.5"
                                  style={{ color: 'var(--status-purple-dot)' }}
                                />
                              ) : (
                                <Eye className="h-3.5 w-3.5" />
                              )}
                            </button>
                            <button
                              type="button"
                              onClick={() => requestDelete([row.draft.id])}
                              title={t.batchDelete}
                              className="aw-icon-btn aw-icon-btn-danger"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        </td>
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
        </div>

        {/* Right: Collapsible & Draggable-Resizable Inspector Panel */}
        <ResizableInspector
          open={inspectorOpen}
          onToggle={() => setInspectorOpen((v) => !v)}
          collapseTitle={t.toggleInspectorHide}
          expandTitle={t.toggleInspectorShow}
          header={
            <div className="flex items-center gap-1 -mb-px">
              <button
                type="button"
                onClick={() => setInspectorTab('details')}
                className={`px-2.5 py-2 text-xs font-medium border-b-2 transition cursor-pointer ${
                  inspectorTab === 'details'
                    ? 'border-accent text-accent-text'
                    : 'border-transparent text-ink-muted hover:text-ink'
                }`}
              >
                {t.inspectorTabDetails}
              </button>
              <button
                type="button"
                onClick={() => setInspectorTab('external')}
                className={`px-2.5 py-2 text-xs font-medium border-b-2 transition inline-flex items-center gap-1 cursor-pointer ${
                  inspectorTab === 'external'
                    ? 'border-accent text-accent-text'
                    : 'border-transparent text-ink-muted hover:text-ink'
                }`}
              >
                <Link2 className="h-3.5 w-3.5" />
                {fmt(t.inspectorTabExtLinks, { n: analysis.externalLinks.length })}
              </button>
            </div>
          }
        >
          {inspectorTab === 'external' ? (
            <div className="space-y-3">
              <p className="text-[11px] text-ink-secondary leading-relaxed bg-surface border border-hairline rounded-lg p-3">
                {t.extLinkCleanupNote}
              </p>
              {analysis.externalLinks.length === 0 ? (
                <div className="text-center py-10 text-xs text-ink-faint">
                  {t.extLinksEmpty}
                </div>
              ) : (
                analysis.externalLinks.map((link) => (
                  <div
                    key={link.rId}
                    className="rounded-lg bg-surface border border-hairline p-3 space-y-1.5"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-mono text-xs font-semibold text-ink">
                        [{link.index}] ({link.rId})
                      </span>
                      <span
                        className={
                          link.referenceCount === 0
                            ? 'aw-badge aw-badge-ok'
                            : 'aw-badge aw-badge-orange'
                        }
                      >
                        {link.referenceCount === 0
                          ? t.extLinkOrphan
                          : fmt(t.extLinkActive, { n: link.referenceCount })}
                      </span>
                    </div>
                    <div className="flex items-start justify-between gap-2">
                      <div className="text-[11px] text-ink-muted break-all font-mono select-text">
                        {link.target}
                      </div>
                      <CopyButton
                        text={link.target}
                        title={t.copyText}
                        onCopied={() => onToast(t.copiedToast, 'info')}
                      />
                    </div>
                  </div>
                ))
              )}
            </div>
          ) : !activeRow ? (
            <div className="h-full flex items-center justify-center text-center text-xs text-ink-faint px-6">
              {t.inspectorEmpty}
            </div>
          ) : (
            <>
              <div className="rounded-lg bg-surface border border-hairline p-3 space-y-2.5">
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="font-mono text-[13px] font-semibold text-ink break-all">
                      {activeRow.draft.name}
                    </div>
                    <div className="text-[11px] text-ink-muted mt-0.5">
                      {t.colScope}:{' '}
                      <strong className="text-ink-secondary">{activeRow.scopeName}</strong> ·{' '}
                      {activeRow.draft.hidden ? t.hiddenLabel : t.visibleLabel}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => setEditModal({ mode: 'edit', draft: activeRow.draft })}
                    className="aw-btn h-6 px-2 text-[11px] shrink-0"
                  >
                    {t.editNameTitle}
                  </button>
                </div>

                {activeRow.categories.length > 0 && (
                  <div className="flex flex-wrap gap-1">
                    {activeRow.categories.map(renderCategoryBadge)}
                  </div>
                )}

                <div>
                  <div className="flex items-center justify-between mb-1">
                    <span className="text-[11px] font-medium text-ink-muted">{t.colRefersTo}</span>
                    <CopyButton
                      text={`=${activeRow.draft.refersTo}`}
                      title={t.copyText}
                      onCopied={() => onToast(t.copiedToast, 'info')}
                    />
                  </div>
                  <pre className="aw-code-block p-2.5 whitespace-pre-wrap break-all select-text">
                    ={activeRow.draft.refersTo}
                  </pre>
                </div>

                {activeRow.draft.comment && (
                  <div className="text-[11px] text-ink-secondary bg-subtle rounded-md px-2.5 py-1.5 border border-hairline">
                    {activeRow.draft.comment}
                  </div>
                )}
              </div>

              {/* Diagnostic Root-Cause Card */}
              {(activeRow.errorTokens.length > 0 ||
                activeRow.externalTargets.length > 0 ||
                activeRow.conflictScopes.length > 0) && (
                <div
                  className="rounded-lg border p-3 space-y-1.5 text-[11px]"
                  style={{
                    backgroundColor: 'var(--status-warn-bg)',
                    borderColor: 'var(--status-warn-border)',
                    color: 'var(--status-warn-text)',
                  }}
                >
                  <div className="font-semibold">{t.diagRootCauseTitle}</div>
                  {activeRow.errorTokens.length > 0 && (
                    <div style={{ color: 'var(--status-danger-text)' }}>
                      {fmt(t.diagErrorDetail, { tokens: activeRow.errorTokens.join(', ') })}
                    </div>
                  )}
                  {activeRow.externalTargets.length > 0 && (
                    <div className="break-all" style={{ color: 'var(--status-orange-text)' }}>
                      {fmt(t.diagExternalDetail, {
                        targets: activeRow.externalTargets.join(' ; '),
                      })}
                    </div>
                  )}
                  {activeRow.conflictScopes.length > 0 && (
                    <div>
                      {fmt(t.diagConflictDetail, {
                        scopes: activeRow.conflictScopes.join(', '),
                      })}
                    </div>
                  )}
                </div>
              )}

              {/* Upstream dependencies */}
              {activeRow.original && activeRow.original.dependencies.length > 0 && (
                <div className="space-y-1.5">
                  <h4 className="text-xs font-semibold text-ink">{t.upstreamDepsTitle}</h4>
                  <div className="flex flex-wrap gap-1.5">
                    {activeRow.original.dependencies.map((dep) => (
                      <button
                        key={dep.targetId}
                        type="button"
                        onClick={() => setActiveId(dep.targetId)}
                        className="inline-flex items-center gap-1 rounded-md border border-accent-border bg-surface px-2 py-1 text-[11px] font-mono font-medium text-accent-text hover:bg-accent-soft cursor-pointer transition-colors"
                      >
                        <span>{dep.targetName}</span>
                        <ArrowUpRight className="h-3 w-3" />
                      </button>
                    ))}
                  </div>
                </div>
              )}

              {/* References list */}
              <div className="space-y-2">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-semibold text-ink">{t.referencesTitle}</h4>
                  <span className="text-[11px] text-ink-muted tabular-nums">
                    {activeRow.references.length}
                  </span>
                </div>

                {activeRow.references.length === 0 ? (
                  <div className="rounded-lg border border-hairline bg-surface p-3.5 text-center text-[11px] text-ink-faint">
                    {t.noReferences}
                  </div>
                ) : (
                  <div className="space-y-2">
                    {activeRow.references.map((ref, i) => {
                      const before = ref.formula.slice(0, ref.matchStart);
                      const hit = ref.formula.slice(ref.matchStart, ref.matchEnd);
                      const after = ref.formula.slice(ref.matchEnd);
                      return (
                        <div
                          key={`${ref.filePath}_${ref.location}_${i}`}
                          onClick={() => {
                            if (ref.sourceNameId) setActiveId(ref.sourceNameId);
                          }}
                          className={`rounded-lg bg-surface border border-hairline p-2.5 space-y-1.5 ${
                            ref.sourceNameId
                              ? 'cursor-pointer hover:border-accent-border transition-colors'
                              : ''
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2 text-[11px]">
                            <span className="font-medium text-ink truncate">
                              {ref.sheetName ? `${ref.sheetName} · ` : ''}
                              {ref.location}
                            </span>
                            <span
                              className={
                                ref.sourceType === 'pivotTable' || ref.sourceType === 'indirect'
                                  ? 'aw-badge aw-badge-warn shrink-0'
                                  : ref.sourceType === 'chart'
                                    ? 'aw-badge aw-badge-info shrink-0'
                                    : 'aw-badge aw-badge-neutral shrink-0'
                              }
                            >
                              {getSourceLabel(ref.sourceType)}
                            </span>
                          </div>
                          {ref.sharedRange && (ref.affectedCellCount ?? 1) > 1 && (
                            <div className="aw-badge aw-badge-info">
                              {fmt(t.sharedCellsBadge, {
                                n: (ref.affectedCellCount ?? 1).toLocaleString(),
                              })}
                            </div>
                          )}
                          <div className="font-mono text-[11px] text-ink-secondary bg-subtle rounded px-2 py-1 break-all select-text">
                            <span>{before}</span>
                            <mark className="aw-mark">{hit}</mark>
                            <span>{after}</span>
                          </div>
                          {!ref.rewritable && (
                            <div
                              className="flex items-start gap-1 text-[10px]"
                              style={{ color: 'var(--status-warn-text)' }}
                            >
                              <AlertTriangle className="h-3 w-3 shrink-0 mt-0.5" />
                              <span>
                                {ref.sourceType === 'pivotTable'
                                  ? t.pivotReadonlyHint
                                  : ref.sourceType === 'indirect'
                                    ? t.indirectRefHint
                                    : t.nonRewritableHint}
                              </span>
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </>
          )}
        </ResizableInspector>
      </div>

      {/* Consistent Desktop Status Bar */}
      <footer className="aw-status-bar">
        <div className="flex items-center gap-2 min-w-0 truncate">
          <span className="truncate">{t.privacyNote}</span>
          {diffStats.hasChanges && (
            <span className="aw-badge aw-badge-warn tabular-nums shrink-0">
              +{diffStats.added} / -{diffStats.removed} / ~{diffStats.modified}
            </span>
          )}
        </div>
        <div className="flex items-center gap-2.5 shrink-0 tabular-nums">
          <span className="hidden sm:inline-flex items-center gap-1 text-[10.5px]">
            <kbd className="aw-kbd">Ctrl+F</kbd>
            <kbd className="aw-kbd">Ctrl+S</kbd>
          </span>
          <span>
            {filteredRows.length} / {mergedRows.length}
          </span>
        </div>
      </footer>

      {/* Modals */}
      {editModal && (
        <NameEditModal
          t={t}
          mode={editModal.mode}
          initial={editModal.draft}
          sheets={analysis.sheets}
          existingDrafts={drafts}
          onClose={() => setEditModal(null)}
          onSubmit={(draft) => {
            if (editModal.mode === 'add') {
              commitDrafts((prev) => [...prev, draft]);
              setActiveId(draft.id);
            } else {
              commitDrafts((prev) => prev.map((d) => (d.id === draft.id ? draft : d)));
            }
            setEditModal(null);
          }}
        />
      )}

      {showBatchRename && (
        <BatchRenameModal
          t={t}
          selectedDrafts={drafts.filter((d) => selectedIds.has(d.id))}
          allDrafts={drafts}
          onClose={() => setShowBatchRename(false)}
          onApply={(renames) => {
            commitDrafts((prev) =>
              prev.map((d) => (renames.has(d.id) ? { ...d, name: renames.get(d.id)! } : d)),
            );
            setShowBatchRename(false);
          }}
        />
      )}

      {showImport && (
        <ImportModal
          t={t}
          sheets={analysis.sheets}
          existingDrafts={drafts}
          onClose={() => setShowImport(false)}
          onImport={handleImport}
        />
      )}

      {pendingDeleteIds && (
        <ConfirmDialog
          t={t}
          title={t.dangerDeleteTitle}
          tone="danger"
          confirmLabel={t.dangerDeleteConfirm}
          secondaryAction={
            pendingDeleteStats.referencedCount > 0 && pendingDeleteStats.builtInCount === 0
              ? {
                  label: t.inlineDeleteBtn,
                  onClick: () => executeDelete(pendingDeleteIds, true),
                }
              : undefined
          }
          onCancel={() => setPendingDeleteIds(null)}
          onConfirm={() => executeDelete(pendingDeleteIds, false)}
        >
          {pendingDeleteStats.builtInCount > 0 && (
            <div
              className="rounded-lg border p-3"
              style={{
                backgroundColor: 'var(--status-danger-bg)',
                borderColor: 'var(--status-danger-border)',
                color: 'var(--status-danger-text)',
              }}
            >
              {fmt(t.dangerDeleteBuiltIn, { n: pendingDeleteStats.builtInCount })}
            </div>
          )}
          {pendingDeleteStats.dynamicRefCount > 0 && (
            <div
              className="rounded-lg border p-3"
              style={{
                backgroundColor: 'var(--status-warn-bg)',
                borderColor: 'var(--status-warn-border)',
                color: 'var(--status-warn-text)',
              }}
            >
              {fmt(t.dangerDeleteDynamicRef, { n: pendingDeleteStats.dynamicRefCount })}
            </div>
          )}
          {pendingDeleteStats.referencedCount > 0 && (
            <div
              className="rounded-lg border p-3 space-y-1.5"
              style={{
                backgroundColor: 'var(--status-warn-bg)',
                borderColor: 'var(--status-warn-border)',
                color: 'var(--status-warn-text)',
              }}
            >
              <div>{fmt(t.dangerDeleteReferenced, { n: pendingDeleteStats.referencedCount })}</div>
              {pendingDeleteStats.affectedCells > 0 && (
                <div
                  className="text-[11px] font-medium border rounded p-2"
                  style={{
                    backgroundColor: 'var(--status-info-bg)',
                    borderColor: 'var(--status-info-border)',
                    color: 'var(--status-info-text)',
                  }}
                >
                  {fmt(t.dangerDeleteSharedCells, {
                    cells: pendingDeleteStats.affectedCells.toLocaleString(),
                  })}
                </div>
              )}
              {pendingDeleteStats.builtInCount === 0 && (
                <div className="text-[11px] text-accent-text bg-accent-soft border border-accent-border rounded p-2">
                  {t.inlineDeleteHint}
                </div>
              )}
            </div>
          )}
        </ConfirmDialog>
      )}

      {showSmartCleanModal && (
        <SmartCleanModal
          t={t}
          items={mergedRows.map((r) => ({
            id: r.draft.id,
            name: r.draft.name,
            scopeName: r.scopeName,
            refersTo: r.draft.refersTo,
            isBuiltIn: r.isBuiltIn,
            referenceCount: r.references.length,
            categories: r.categories,
          }))}
          onClose={() => setShowSmartCleanModal(false)}
          onApply={(ids) => {
            executeDelete(ids);
            setShowSmartCleanModal(false);
          }}
        />
      )}

      {showSaveModal && (
        <ConfirmDialog
          t={t}
          title={t.saveSummaryTitle}
          tone="primary"
          confirmLabel={t.saveAsNew}
          onCancel={() => setShowSaveModal(false)}
          onConfirm={handleSaveExport}
        >
          <p className="text-ink-muted">{t.saveSummarySubtitle}</p>
          {diffStats.hasChanges ? (
            <div className="grid grid-cols-2 gap-2 tabular-nums">
              <div className="rounded-lg bg-subtle border border-hairline px-3 py-2 flex justify-between">
                <span>{t.saveSummaryAdded}</span>
                <strong style={{ color: 'var(--status-ok-text)' }}>+{diffStats.added}</strong>
              </div>
              <div className="rounded-lg bg-subtle border border-hairline px-3 py-2 flex justify-between">
                <span>{t.saveSummaryRemoved}</span>
                <strong style={{ color: 'var(--status-danger-text)' }}>-{diffStats.removed}</strong>
              </div>
              <div className="rounded-lg bg-subtle border border-hairline px-3 py-2 flex justify-between">
                <span>{t.saveSummaryModified}</span>
                <strong style={{ color: 'var(--status-warn-text)' }}>{diffStats.modified}</strong>
              </div>
              <div className="rounded-lg bg-subtle border border-hairline px-3 py-2 flex justify-between">
                <span>{t.saveSummaryRenamed}</span>
                <strong style={{ color: 'var(--status-info-text)' }}>{diffStats.renamed}</strong>
              </div>
              {inlineDeletedIds.size > 0 && (
                <div className="col-span-2 rounded-lg bg-accent-soft border border-accent-border px-3 py-2 flex justify-between text-accent-text">
                  <span>{t.saveSummaryInlined}</span>
                  <strong>{inlineDeletedIds.size}</strong>
                </div>
              )}
            </div>
          ) : (
            <div className="rounded-lg bg-subtle border border-hairline p-3 text-ink-secondary">
              {t.saveSummaryNoChanges}
            </div>
          )}

          <label className="flex items-start gap-2 pt-1 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={removeOrphanExtOnSave}
              onChange={(e) => setRemoveOrphanExtOnSave(e.target.checked)}
              className="h-4 w-4 mt-0.5 rounded"
            />
            <span className="text-ink-secondary">{t.saveSummaryOrphanExt}</span>
          </label>

          {isTauriRuntime() && analysis.filePath && (
            <label className="flex items-start gap-2 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={createBackupOnOverwrite}
                onChange={(e) => {
                  const checked = e.target.checked;
                  setCreateBackupOnOverwrite(checked);
                  savePreferences({ createBackupOnOverwrite: checked });
                }}
                className="h-4 w-4 mt-0.5 rounded"
              />
              <span className="text-ink-secondary">{t.saveCreateBackupLabel}</span>
            </label>
          )}

          {diffStats.hasChanges && (
            <div className="text-[11px] text-accent-text bg-accent-soft border border-accent-border rounded-lg px-3 py-2">
              {t.saveSummaryFullCalc}
            </div>
          )}
        </ConfirmDialog>
      )}
    </div>
  );
};
