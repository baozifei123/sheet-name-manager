import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Bookmark,
  CheckCircle2,
  Download,
  Edit3,
  ExternalLink,
  FileText,
  Link2Off,
  Lock,
  Redo2,
  RotateCcw,
  Search,
  Shield,
  Sparkles,
  Trash2,
  Undo2,
  Upload,
  X,
} from 'lucide-react';
import {
  bookmarkEntriesToDrafts,
  buildCleanedFileName,
  exportBookmarksToCsv,
  exportBookmarksToJson,
  isHiddenBookmarkName,
  isJunkBookmarkName,
  isProtectedBookmarkName,
  parseImportedBookmarkFills,
  validateBookmarkName,
  type DocxAnalysis,
  type DocxBookmarkDraft,
  type DocxBookmarkEntry,
  type DocxBookmarkReference,
  type DocxDiagnosticCategory,
  type ImportedBookmarkFillRow,
} from '../core';
import { writeDocxChangesAsync } from '../workers/ooxmlClient';
import { fmt, type Translations } from '../i18n';
import {
  isTauriRuntime,
  openInSystemApp,
  saveOfficeBytes,
  saveTextFile,
} from '../platform/bridge';
import { loadPreferences, savePreferences } from '../platform/preferences';
import { useUndoRedo } from '../hooks/useUndoRedo';
import { BookmarkEditModal } from './BookmarkEditModal';
import { ConfirmDialog } from './ConfirmDialog';
import { DocSmartCleanModal } from './DocSmartCleanModal';
import { CopyButton } from './shared/CopyButton';
import { ExportMenu } from './shared/ExportMenu';
import { ModalShell } from './shared/ModalShell';
import { ResizableInspector } from './shared/ResizableInspector';
import {
  SortableTh,
  VirtualPreviewList,
  nextSortState,
  useTableVirtualizer,
  type SortState,
} from './shared/VirtualTableSupport';

interface SingleDocWorkspaceProps {
  t: Translations;
  analysis: DocxAnalysis;
  rawBytes: Uint8Array;
  isOpenInApp?: boolean;
  isActiveView?: boolean;
  onDirtyChange?: (dirty: boolean) => void;
  onSwitchToLive?: () => void;
  onOpenFile: () => void;
  onToast: (message: string, tone?: 'success' | 'info' | 'error') => void;
}

type DocFilterKey = 'all' | 'junk' | 'protected' | 'hidden' | 'empty' | 'unused' | 'crossStructure';

interface MergedBookmarkRow {
  draft: DocxBookmarkDraft;
  original: DocxBookmarkEntry;
  categories: DocxDiagnosticCategory[];
  isModified: boolean;
  isTextFilled: boolean;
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

export const SingleDocWorkspace: React.FC<SingleDocWorkspaceProps> = ({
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
  const history = useUndoRedo<DocxBookmarkDraft[]>(bookmarkEntriesToDrafts(analysis.bookmarks));
  const drafts = history.present;
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [activeId, setActiveId] = useState<string | null>(() => analysis.bookmarks[0]?.id ?? null);
  const [filter, setFilter] = useState<DocFilterKey>('all');
  const [search, setSearch] = useState('');
  const [regexMode, setRegexMode] = useState(false);
  const [inspectorTab, setInspectorTab] = useState<'details' | 'dangling'>('details');
  const [inspectorOpen, setInspectorOpen] = useState(true);

  const [editingDraft, setEditingDraft] = useState<DocxBookmarkDraft | null>(null);
  const [pendingDeleteIds, setPendingDeleteIds] = useState<string[] | null>(null);
  const [showSmartClean, setShowSmartClean] = useState(false);
  const [showBatchFill, setShowBatchFill] = useState(false);
  const [fillRows, setFillRows] = useState<ImportedBookmarkFillRow[]>([]);
  const [fillFileName, setFillFileName] = useState('');
  const [showSaveModal, setShowSaveModal] = useState(false);
  const [createBackupOnOverwrite, setCreateBackupOnOverwrite] = useState(
    () => loadPreferences().createBackupOnOverwrite,
  );
  const searchInputRef = useRef<HTMLInputElement>(null);

  const commitDrafts = history.commit;
  const handleUndo = history.undo;
  const handleRedo = history.redo;

  const originalById = useMemo(
    () => new Map(analysis.bookmarks.map((b) => [b.id, b])),
    [analysis.bookmarks],
  );

  const mergedRows: MergedBookmarkRow[] = useMemo(() => {
    return drafts
      .map((draft) => {
        const orig = originalById.get(draft.id);
        if (!orig) return null;
        const isProtected = isProtectedBookmarkName(draft.name);
        const isJunk = isJunkBookmarkName(draft.name);
        const isHidden = isHiddenBookmarkName(draft.name);
        const isEmpty = draft.text.trim().length === 0 && orig.isEmpty;
        const categories: DocxDiagnosticCategory[] = [];
        if (isProtected) categories.push('protected');
        if (isJunk) categories.push('junk');
        if (isHidden) categories.push('hidden');
        if (isEmpty) categories.push('empty');
        if (orig.isCrossStructure) categories.push('crossStructure');
        if (!isProtected && !isJunk && orig.references.length === 0) categories.push('unused');

        const isTextFilled = draft.text !== draft.originalText;
        const isModified = draft.name !== draft.originalName || isTextFilled;
        return { draft, original: orig, categories, isModified, isTextFilled };
      })
      .filter((r): r is MergedBookmarkRow => r !== null);
  }, [drafts, originalById]);

  const filterCounts = useMemo(() => {
    const counts: Record<DocFilterKey, number> = {
      all: mergedRows.length,
      junk: 0,
      protected: 0,
      hidden: 0,
      empty: 0,
      unused: 0,
      crossStructure: 0,
    };
    for (const row of mergedRows) {
      for (const c of row.categories) {
        if (c in counts) counts[c as DocFilterKey]++;
      }
    }
    return counts;
  }, [mergedRows]);

  const [sort, setSort] = useState<SortState<'name' | 'location' | 'refs' | 'status'> | null>(null);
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
              re.test(r.draft.text) ||
              re.test(r.original.partLabel),
          );
        } catch {
          return [];
        }
      } else {
        const lower = q.toLowerCase();
        list = list.filter(
          (r) =>
            r.draft.name.toLowerCase().includes(lower) ||
            r.draft.text.toLowerCase().includes(lower) ||
            r.original.partLabel.toLowerCase().includes(lower),
        );
      }
    }
    if (sort) {
      const dir = sort.dir === 'asc' ? 1 : -1;
      list = [...list].sort((a, b) => {
        switch (sort.key) {
          case 'name':
            return a.draft.name.localeCompare(b.draft.name) * dir;
          case 'location':
            return a.original.partLabel.localeCompare(b.original.partLabel) * dir;
          case 'refs':
            return (a.original.references.length - b.original.references.length) * dir;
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

  const diffStats = useMemo(() => {
    const removed = analysis.bookmarks.length - drafts.length;
    let renamed = 0;
    let filled = 0;
    for (const d of drafts) {
      if (d.name !== d.originalName) renamed++;
      if (d.text !== d.originalText) filled++;
    }
    return {
      removed,
      renamed,
      filled,
      hasChanges: removed > 0 || renamed > 0 || filled > 0,
    };
  }, [drafts, analysis.bookmarks.length]);

  useEffect(() => {
    onDirtyChange?.(diffStats.hasChanges);
  }, [diffStats.hasChanges, onDirtyChange]);

  const activeRow = useMemo(
    () => mergedRows.find((r) => r.draft.id === activeId) ?? null,
    [mergedRows, activeId],
  );

  const executeDelete = useCallback(
    (ids: string[]) => {
      const idSet = new Set(ids);
      commitDrafts((prev) => prev.filter((d) => !idSet.has(d.id)));
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const id of ids) next.delete(id);
        return next;
      });
      setActiveId((cur) => (cur && idSet.has(cur) ? null : cur));
      setPendingDeleteIds(null);
    },
    [commitDrafts],
  );

  const requestDelete = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      const rows = mergedRows.filter((r) => ids.includes(r.draft.id));
      if (rows.some((r) => r.categories.includes('protected') || r.original.references.length > 0)) {
        setPendingDeleteIds(ids);
        return;
      }
      executeDelete(ids);
    },
    [mergedRows, executeDelete],
  );

  useEffect(() => {
    if (!isActiveView) return;
    const anyModalOpen = Boolean(
      editingDraft || pendingDeleteIds || showSmartClean || showBatchFill || showSaveModal,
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
      if (target && ['INPUT', 'TEXTAREA', 'SELECT'].includes(target.tagName)) return;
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
    editingDraft,
    pendingDeleteIds,
    showSmartClean,
    showBatchFill,
    showSaveModal,
    handleUndo,
    handleRedo,
    selectedIds,
    activeId,
    requestDelete,
    filteredRows,
    virtualizer,
  ]);

  const handleSaveExport = async () => {
    try {
      const res = await writeDocxChangesAsync(rawBytes, { drafts });
      const suggested = buildCleanedFileName(analysis.fileName);
      const savedPath = await saveOfficeBytes(res.bytes, suggested, analysis.filePath, {
        document: true,
        createBackupOnOverwrite,
      });
      setShowSaveModal(false);
      if (savedPath) {
        onToast(
          fmt(t.docxSaveSuccessToast, {
            file: savedPath,
            filled: res.summary.textFilledCount,
            refs: res.summary.rewrittenRefCount,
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

  const matchedFillCount = useMemo(() => {
    const byLower = new Map(drafts.map((d) => [d.name.toLowerCase(), d]));
    return fillRows.filter((r) => {
      const target = byLower.get(r.name.toLowerCase());
      return target && (target.isTextEditable || Boolean(r.newName));
    }).length;
  }, [drafts, fillRows]);

  const handleApplyBatchFill = () => {
    if (fillRows.length === 0) return;
    const fillMap = new Map(fillRows.map((r) => [r.name.toLowerCase(), r]));
    commitDrafts((prev) => {
      const usedNames = new Set(prev.map((d) => d.name.toLowerCase()));
      return prev.map((d) => {
        const match = fillMap.get(d.name.toLowerCase());
        if (!match) return d;
        let nextName = d.name;
        if (match.newName && match.newName !== d.name) {
          const check = validateBookmarkName(match.newName, usedNames, d.name.toLowerCase());
          if (check.valid) {
            usedNames.delete(d.name.toLowerCase());
            usedNames.add(match.newName.toLowerCase());
            nextName = match.newName;
          }
        }
        const nextText =
          d.isTextEditable && match.text !== undefined ? match.text : d.text;
        return { ...d, name: nextName, text: nextText };
      });
    });
    setShowBatchFill(false);
    setFillRows([]);
    setFillFileName('');
  };

  const renderBadge = (cat: DocxDiagnosticCategory) => {
    switch (cat) {
      case 'junk':
        return (
          <span key={cat} className="aw-badge aw-badge-danger">
            {t.docxFilterJunk}
          </span>
        );
      case 'protected':
        return (
          <span key={cat} className="aw-badge aw-badge-info">
            <Shield className="h-2.5 w-2.5" />
            {t.docxFilterProtected}
          </span>
        );
      case 'hidden':
        return (
          <span key={cat} className="aw-badge aw-badge-purple">
            {t.filterHidden}
          </span>
        );
      case 'empty':
        return (
          <span key={cat} className="aw-badge aw-badge-warn">
            {t.docxFilterEmpty}
          </span>
        );
      case 'crossStructure':
        return (
          <span key={cat} className="aw-badge aw-badge-info">
            <Lock className="h-2.5 w-2.5" />
            {t.docxFilterCrossStructure}
          </span>
        );
      case 'unused':
        return (
          <span key={cat} className="aw-badge aw-badge-neutral">
            {t.filterUnused}
          </span>
        );
      default:
        return null;
    }
  };

  const getRefLabel = (st: DocxBookmarkReference['sourceType']) => {
    switch (st) {
      case 'hyperlink':
        return t.docxRefHyperlink;
      case 'ref':
        return t.docxRefField;
      case 'pageref':
        return t.docxRefPageref;
      case 'noteref':
        return t.docxRefNoteref;
      case 'hyperlinkField':
        return t.docxRefHyperlinkField;
    }
  };

  const pendingDeleteStats = useMemo(() => {
    if (!pendingDeleteIds) return { protectedCount: 0, referencedCount: 0 };
    const rows = mergedRows.filter((r) => pendingDeleteIds.includes(r.draft.id));
    return {
      protectedCount: rows.filter((r) => r.categories.includes('protected')).length,
      referencedCount: rows.filter((r) => r.original.references.length > 0).length,
    };
  }, [pendingDeleteIds, mergedRows]);

  const filterTabs: Array<{ key: DocFilterKey; label: string; dotVar?: string }> = [
    { key: 'all', label: t.filterAll },
    { key: 'junk', label: t.docxFilterJunk, dotVar: 'var(--status-danger-dot)' },
    { key: 'protected', label: t.docxFilterProtected, dotVar: 'var(--status-info-dot)' },
    { key: 'hidden', label: t.filterHidden, dotVar: 'var(--status-purple-dot)' },
    { key: 'empty', label: t.docxFilterEmpty, dotVar: 'var(--status-warn-dot)' },
    { key: 'unused', label: t.filterUnused, dotVar: 'var(--text-faint)' },
    { key: 'crossStructure', label: t.docxFilterCrossStructure, dotVar: 'var(--status-info-dot)' },
  ];

  const toggleSelectAllVisible = () => {
    const visibleIds = filteredRows.map((r) => r.draft.id);
    const allSelected = visibleIds.length > 0 && visibleIds.every((id) => selectedIds.has(id));
    setSelectedIds((prev) => {
      const next = new Set(prev);
      for (const id of visibleIds) {
        if (allSelected) next.delete(id);
        else next.add(id);
      }
      return next;
    });
  };

  return (
    <div className="flex flex-col h-full min-h-0 bg-canvas">
      {/* Compact File Summary & Action Bar */}
      <div className="shrink-0 bg-surface border-b border-hairline px-4 py-2 flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex items-center gap-2.5 min-w-0">
          <div className="h-8 w-8 rounded-md bg-subtle border border-hairline flex items-center justify-center shrink-0">
            <FileText className="h-4 w-4" style={{ color: 'var(--doc-icon)' }} />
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
                {analysis.scannedParts.length} {t.docxPartsCount}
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

          <button type="button" onClick={() => setShowSmartClean(true)} className="aw-btn">
            <Sparkles className="h-3.5 w-3.5 text-accent-text" />
            {t.smartClean}
          </button>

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
                commitDrafts(() => bookmarkEntriesToDrafts(analysis.bookmarks));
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

      {/* Open-in-App Warning */}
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
            <span>{t.docxOpenInAppWarning}</span>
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

      {/* Filters & Search */}
      <div className="shrink-0 bg-subtle/70 border-b border-hairline px-4 py-1.5 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-1 flex-wrap">
          {filterTabs.map((tab) => {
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
                <span className="text-[11px] tabular-nums text-ink-muted">
                  {filterCounts[tab.key]}
                </span>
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
              placeholder={t.docxSearchPlaceholder}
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

          <button type="button" onClick={() => setShowBatchFill(true)} className="aw-btn">
            <Upload className="h-3.5 w-3.5 text-accent-text" />
            {t.docxBatchFillBtn}
          </button>

          <ExportMenu
            label={t.exportMenuBtn}
            items={[
              {
                label: t.exportCsv,
                onClick: () =>
                  void handleExportText(
                    exportBookmarksToCsv(
                      mergedRows.map((r) => ({
                        name: r.draft.name,
                        partLabel: r.original.partLabel,
                        text: r.draft.text,
                        isTextEditable: r.draft.isTextEditable,
                        isHidden: r.categories.includes('hidden'),
                        isProtected: r.categories.includes('protected'),
                        referenceCount: r.original.references.length,
                        categories: r.categories,
                      })),
                    ),
                    `${analysis.fileName.replace(/\.[^.]+$/, '')}_bookmarks.csv`,
                    'CSV',
                    'csv',
                  ),
              },
              {
                label: t.exportJson,
                onClick: () =>
                  void handleExportText(
                    exportBookmarksToJson(
                      analysis.fileName,
                      mergedRows.map((r) => ({
                        name: r.draft.name,
                        partLabel: r.original.partLabel,
                        text: r.draft.text,
                        isTextEditable: r.draft.isTextEditable,
                        isHidden: r.categories.includes('hidden'),
                        isProtected: r.categories.includes('protected'),
                        referenceCount: r.original.references.length,
                        categories: r.categories,
                      })),
                      analysis.summary,
                    ),
                    `${analysis.fileName.replace(/\.[^.]+$/, '')}_bookmarks.json`,
                    'JSON',
                    'json',
                  ),
              },
            ]}
          />
        </div>
      </div>

      {/* Bulk Action Bar */}
      {selectedIds.size > 0 && (
        <div className="shrink-0 bg-accent-soft border-b border-accent-border text-ink px-4 py-1.5 flex items-center justify-between gap-3 text-xs">
          <span className="font-semibold text-accent-text tabular-nums">
            {fmt(t.selectedCount, { n: selectedIds.size })}
          </span>
          <div className="flex items-center gap-1.5">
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

      {/* Split Pane */}
      <div className="flex-1 min-h-0 flex overflow-hidden">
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
                  label={t.docxColBookmark}
                  sortKey="name"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2"
                />
                <SortableTh
                  label={t.docxColLocation}
                  sortKey="location"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2 w-28"
                />
                <th className="px-3 py-2">{t.docxColPreview}</th>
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
                <th className="px-3 py-2 w-20 text-right">{t.colActions}</th>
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
                    const isActive = row.draft.id === activeId;
                    const isChecked = selectedIds.has(row.draft.id);
                    const preview = row.draft.text.replace(/\s+/g, ' ').trim();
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
                          onClick={(e) => e.stopPropagation()}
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
                          className="px-3 py-2 font-mono font-medium text-ink max-w-[190px] truncate"
                          title={row.draft.name}
                        >
                          <div className="flex items-center gap-1.5">
                            <Bookmark
                              className="h-3.5 w-3.5 shrink-0"
                              style={{ color: 'var(--doc-icon)' }}
                            />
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
                          className="px-3 py-2 text-ink-muted text-[11px] truncate max-w-[110px]"
                          title={row.original.partLabel}
                        >
                          {row.original.partLabel}
                        </td>
                        <td
                          className="px-3 py-2 text-ink-secondary max-w-[260px] truncate"
                          title={preview || t.docxEmptyAnchor}
                        >
                          {preview || (
                            <span className="text-ink-faint italic">{t.docxEmptyAnchor}</span>
                          )}
                        </td>
                        <td className="px-3 py-2 text-right tabular-nums">
                          <span
                            className={`inline-flex items-center justify-center rounded-full px-2 py-0.5 text-[11px] font-medium ${
                              row.original.references.length > 0
                                ? 'bg-accent-soft text-accent-text'
                                : 'text-ink-faint'
                            }`}
                          >
                            {row.original.references.length}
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
                              row.categories.map(renderBadge)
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
                              onClick={() => setEditingDraft(row.draft)}
                              title={t.docxEditTitle}
                              className="aw-icon-btn"
                            >
                              <Edit3 className="h-3.5 w-3.5" />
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

        {/* Collapsible & Draggable-Resizable Inspector */}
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
                onClick={() => setInspectorTab('dangling')}
                className={`px-2.5 py-2 text-xs font-medium border-b-2 transition inline-flex items-center gap-1 cursor-pointer ${
                  inspectorTab === 'dangling'
                    ? 'border-accent text-accent-text'
                    : 'border-transparent text-ink-muted hover:text-ink'
                }`}
              >
                <Link2Off className="h-3.5 w-3.5" />
                {fmt(t.docxDanglingTab, { n: analysis.danglingReferences.length })}
              </button>
            </div>
          }
        >
          {inspectorTab === 'dangling' ? (
            <div className="space-y-2.5">
              {analysis.danglingReferences.length === 0 ? (
                <div className="text-center py-10 text-xs text-ink-faint">
                  {t.docxDanglingEmpty}
                </div>
              ) : (
                <>
                  <div
                    className="rounded-lg border p-3 text-[11px]"
                    style={{
                      backgroundColor: 'var(--status-danger-bg)',
                      borderColor: 'var(--status-danger-border)',
                      color: 'var(--status-danger-text)',
                    }}
                  >
                    {t.docxDanglingWarn}
                  </div>
                  {analysis.danglingReferences.map((d, idx) => (
                    <div
                      key={`${d.partPath}_${d.missingBookmarkName}_${idx}`}
                      className="rounded-lg bg-surface border p-2.5 space-y-1"
                      style={{ borderColor: 'var(--status-danger-border)' }}
                    >
                      <div className="flex items-center justify-between text-[11px]">
                        <span
                          className="font-mono font-semibold"
                          style={{ color: 'var(--status-danger-text)' }}
                        >
                          {d.missingBookmarkName}
                        </span>
                        <span className="text-ink-muted">{d.partLabel}</span>
                      </div>
                      <div className="font-mono text-[11px] bg-subtle rounded px-2 py-1 text-ink-secondary break-all">
                        {d.instruction}
                      </div>
                    </div>
                  ))}
                </>
              )}
            </div>
          ) : !activeRow ? (
            <div className="h-full flex items-center justify-center text-center text-xs text-ink-faint px-6">
              {t.docxInspectorEmpty}
            </div>
          ) : (
            <>
              <div className="rounded-lg bg-surface border border-hairline p-3 space-y-2.5">
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="font-mono text-[13px] font-semibold text-ink break-all select-text">
                      {activeRow.draft.name}
                    </div>
                    <div className="text-[11px] text-ink-muted mt-0.5">
                      {t.docxColLocation}:{' '}
                      <strong className="text-ink-secondary">{activeRow.original.partLabel}</strong>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => setEditingDraft(activeRow.draft)}
                    className="aw-btn h-6 px-2 text-[11px] shrink-0"
                  >
                    {t.docxEditTitle}
                  </button>
                </div>

                {activeRow.categories.length > 0 && (
                  <div className="flex flex-wrap gap-1">
                    {activeRow.categories.map(renderBadge)}
                  </div>
                )}

                <div>
                  <div className="flex items-center justify-between mb-1">
                    <span className="text-[11px] font-medium text-ink-muted">
                      {t.docxColPreview}
                    </span>
                    {activeRow.draft.text && (
                      <CopyButton
                        text={activeRow.draft.text}
                        title={t.copyText}
                        onCopied={() => onToast(t.copiedToast, 'info')}
                      />
                    )}
                  </div>
                  <pre className="aw-code-block-doc p-2.5 whitespace-pre-wrap break-all max-h-40 overflow-auto select-text">
                    {activeRow.draft.text || t.docxEmptyAnchor}
                  </pre>
                </div>

                {!activeRow.draft.isTextEditable && (
                  <div
                    className="rounded-md border p-2.5 text-[11px] flex items-start gap-1.5"
                    style={{
                      backgroundColor: 'var(--status-warn-bg)',
                      borderColor: 'var(--status-warn-border)',
                      color: 'var(--status-warn-text)',
                    }}
                  >
                    <Lock className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                    <span>{t.docxCrossStructureReadonly}</span>
                  </div>
                )}
              </div>

              <div className="space-y-2">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-semibold text-ink">{t.docxReferencesTitle}</h4>
                  <span className="text-[11px] text-ink-muted tabular-nums">
                    {activeRow.original.references.length}
                  </span>
                </div>
                {activeRow.original.references.length === 0 ? (
                  <div className="rounded-lg border border-hairline bg-surface p-3.5 text-center text-[11px] text-ink-faint">
                    {t.docxNoReferences}
                  </div>
                ) : (
                  <div className="space-y-2">
                    {activeRow.original.references.map((ref, idx) => {
                      const before = ref.instruction.slice(0, ref.matchStart);
                      const hit = ref.instruction.slice(ref.matchStart, ref.matchEnd);
                      const after = ref.instruction.slice(ref.matchEnd);
                      return (
                        <div
                          key={`${ref.partPath}_${idx}`}
                          className="rounded-lg bg-surface border border-hairline p-2.5 space-y-1.5"
                        >
                          <div className="flex items-center justify-between text-[11px]">
                            <span className="font-medium text-ink">{ref.partLabel}</span>
                            <span className="aw-badge aw-badge-info">
                              {getRefLabel(ref.sourceType)}
                            </span>
                          </div>
                          <div className="font-mono text-[11px] text-ink-secondary bg-subtle rounded px-2 py-1 break-all">
                            <span>{before}</span>
                            <mark className="aw-mark">{hit}</mark>
                            <span>{after}</span>
                          </div>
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
              -{diffStats.removed} / ~{diffStats.renamed + diffStats.filled}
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

      {/* Edit & Value Fill Modal */}
      {editingDraft && (
        <BookmarkEditModal
          t={t}
          mode="edit"
          initialName={editingDraft.name}
          initialText={editingDraft.text}
          isTextEditable={editingDraft.isTextEditable}
          existingLowerNames={new Set(drafts.map((d) => d.name.toLowerCase()))}
          onClose={() => setEditingDraft(null)}
          onSubmit={({ name, text }) => {
            commitDrafts((prev) =>
              prev.map((d) => (d.id === editingDraft.id ? { ...d, name, text } : d)),
            );
            setEditingDraft(null);
          }}
        />
      )}

      {/* High-risk delete confirmation */}
      {pendingDeleteIds && (
        <ConfirmDialog
          t={t}
          title={t.dangerDeleteTitle}
          tone="danger"
          confirmLabel={t.dangerDeleteConfirm}
          onCancel={() => setPendingDeleteIds(null)}
          onConfirm={() => executeDelete(pendingDeleteIds)}
        >
          {pendingDeleteStats.protectedCount > 0 && (
            <div
              className="rounded-lg border p-3"
              style={{
                backgroundColor: 'var(--status-danger-bg)',
                borderColor: 'var(--status-danger-border)',
                color: 'var(--status-danger-text)',
              }}
            >
              {fmt(t.docxDangerDeleteProtected, { n: pendingDeleteStats.protectedCount })}
            </div>
          )}
          {pendingDeleteStats.referencedCount > 0 && (
            <div
              className="rounded-lg border p-3"
              style={{
                backgroundColor: 'var(--status-warn-bg)',
                borderColor: 'var(--status-warn-border)',
                color: 'var(--status-warn-text)',
              }}
            >
              {fmt(t.docxDangerDeleteReferenced, { n: pendingDeleteStats.referencedCount })}
            </div>
          )}
        </ConfirmDialog>
      )}

      {/* Smart Clean Modal */}
      {showSmartClean && (
        <DocSmartCleanModal
          t={t}
          items={mergedRows.map((row) => ({
            id: row.draft.id,
            name: row.draft.name,
            locationLabel: row.original.partLabel,
            previewText: row.draft.text,
            isProtected: row.categories.includes('protected'),
            isJunk: row.categories.includes('junk'),
            isHidden: row.categories.includes('hidden'),
            isEmpty: row.categories.includes('empty'),
            referenceCount: row.original.references.length,
          }))}
          onClose={() => setShowSmartClean(false)}
          onApply={(ids) => {
            executeDelete(ids);
            setShowSmartClean(false);
          }}
        />
      )}

      {/* Batch Fill Modal */}
      {showBatchFill && (
        <ModalShell
          onClose={() => setShowBatchFill(false)}
          ariaLabel={t.docxBatchFillTitle}
          maxWidthClass="max-w-xl"
        >
          <div className="flex items-center justify-between px-4 py-3 border-b border-hairline bg-subtle/60">
            <h3 className="text-[13px] font-semibold text-ink">{t.docxBatchFillTitle}</h3>
            <button
              type="button"
              onClick={() => setShowBatchFill(false)}
              className="aw-icon-btn"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
          <div className="p-4 space-y-4 text-xs overflow-y-auto">
            <p className="text-ink-secondary leading-relaxed">{t.docxBatchFillHint}</p>
            <label className="aw-btn aw-btn-soft h-8 px-3.5 cursor-pointer">
              <Upload className="h-3.5 w-3.5" />
              <span>{fillFileName || t.importPickFile}</span>
              <input
                type="file"
                accept=".csv,.json"
                className="hidden"
                onChange={async (e) => {
                  const f = e.target.files?.[0];
                  if (!f) return;
                  setFillFileName(f.name);
                  try {
                    const content = await f.text();
                    const format = f.name.toLowerCase().endsWith('.json') ? 'json' : 'csv';
                    setFillRows(parseImportedBookmarkFills(content, format));
                  } catch (err) {
                    onToast(err instanceof Error ? err.message : String(err), 'error');
                  }
                }}
              />
            </label>

            {fillRows.length > 0 && (
              <div className="space-y-2">
                <div className="font-medium text-ink">
                  {fmt(t.docxBatchFillMatched, {
                    matched: matchedFillCount,
                    total: fillRows.length,
                  })}
                </div>
                <VirtualPreviewList
                  items={fillRows}
                  estimateSize={36}
                  maxHeightClass="max-h-52"
                  className="border border-hairline rounded-lg bg-surface"
                  getKey={(row, idx) => `${row.name}_${idx}`}
                  renderItem={(row) => (
                    <div className="px-3 py-2 flex justify-between gap-2 border-b border-border-subtle">
                      <span className="font-mono font-medium text-ink shrink-0">
                        {row.name}
                        {row.newName ? ` → ${row.newName}` : ''}
                      </span>
                      <span className="text-ink-muted truncate">{row.text ?? ''}</span>
                    </div>
                  )}
                />
              </div>
            )}
          </div>
          <div className="flex items-center justify-end gap-2 px-4 py-2.5 border-t border-hairline bg-subtle/60">
            <button
              type="button"
              onClick={() => setShowBatchFill(false)}
              className="aw-btn"
            >
              {t.cancel}
            </button>
            <button
              type="button"
              disabled={matchedFillCount === 0}
              onClick={handleApplyBatchFill}
              className="aw-btn aw-btn-primary"
            >
              {t.docxBatchFillApply} ({matchedFillCount})
            </button>
          </div>
        </ModalShell>
      )}

      {/* Save Summary Confirmation */}
      {showSaveModal && (
        <ConfirmDialog
          t={t}
          title={t.saveSummaryTitle}
          tone="primary"
          confirmLabel={t.saveAsNew}
          onCancel={() => setShowSaveModal(false)}
          onConfirm={() => void handleSaveExport()}
        >
          <p className="text-ink-muted">{t.saveSummarySubtitle}</p>
          <div className="grid grid-cols-3 gap-2 tabular-nums">
            <div className="rounded-lg bg-subtle border border-hairline px-3 py-2 flex justify-between">
              <span>{t.saveSummaryRemoved}</span>
              <strong style={{ color: 'var(--status-danger-text)' }}>-{diffStats.removed}</strong>
            </div>
            <div className="rounded-lg bg-subtle border border-hairline px-3 py-2 flex justify-between">
              <span>{t.saveSummaryRenamed}</span>
              <strong style={{ color: 'var(--status-info-text)' }}>{diffStats.renamed}</strong>
            </div>
            <div className="rounded-lg bg-subtle border border-hairline px-3 py-2 flex justify-between">
              <span>{t.docxSaveSummaryFilled}</span>
              <strong className="text-accent-text">{diffStats.filled}</strong>
            </div>
          </div>
          {isTauriRuntime() && analysis.filePath && (
            <label className="flex items-start gap-2 pt-1 cursor-pointer select-none">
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
          {(diffStats.renamed > 0 || diffStats.filled > 0) && (
            <div className="text-[11px] text-accent-text bg-accent-soft border border-accent-border rounded-lg px-3 py-2">
              {t.docxSaveSummaryUpdateFields}
            </div>
          )}
        </ConfirmDialog>
      )}
    </div>
  );
};
