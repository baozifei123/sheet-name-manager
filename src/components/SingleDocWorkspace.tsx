import React, { useCallback, useEffect, useMemo, useState } from 'react';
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
  DEFAULT_DOCX_CLEANUP_RULE,
  bookmarkEntriesToDrafts,
  buildCleanedFileName,
  exportBookmarksToCsv,
  exportBookmarksToJson,
  isHiddenBookmarkName,
  isJunkBookmarkName,
  isProtectedBookmarkName,
  parseImportedBookmarkFills,
  validateBookmarkName,
  writeDocxChanges,
  type DocxAnalysis,
  type DocxBookmarkDraft,
  type DocxBookmarkEntry,
  type DocxBookmarkReference,
  type DocxCleanupRule,
  type DocxDiagnosticCategory,
  type ImportedBookmarkFillRow,
} from '../core';
import { fmt, type Translations } from '../i18n';
import {
  isTauriRuntime,
  openInSystemApp,
  saveOfficeBytes,
  saveTextFile,
} from '../platform/bridge';
import { BookmarkEditModal } from './BookmarkEditModal';
import { ConfirmDialog } from './ConfirmDialog';

interface SingleDocWorkspaceProps {
  t: Translations;
  analysis: DocxAnalysis;
  rawBytes: Uint8Array;
  isOpenInApp?: boolean;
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

function getHealthTone(score: number): string {
  if (score >= 85) return 'bg-emerald-50 text-emerald-700 border-emerald-200';
  if (score >= 60) return 'bg-amber-50 text-amber-700 border-amber-200';
  return 'bg-rose-50 text-rose-700 border-rose-200';
}

export const SingleDocWorkspace: React.FC<SingleDocWorkspaceProps> = ({
  t,
  analysis,
  rawBytes,
  isOpenInApp,
  onSwitchToLive,
  onOpenFile,
  onToast,
}) => {
  const [drafts, setDrafts] = useState<DocxBookmarkDraft[]>(() =>
    bookmarkEntriesToDrafts(analysis.bookmarks),
  );
  const [undoStack, setUndoStack] = useState<DocxBookmarkDraft[][]>([]);
  const [redoStack, setRedoStack] = useState<DocxBookmarkDraft[][]>([]);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [activeId, setActiveId] = useState<string | null>(() => analysis.bookmarks[0]?.id ?? null);
  const [filter, setFilter] = useState<DocFilterKey>('all');
  const [search, setSearch] = useState('');
  const [regexMode, setRegexMode] = useState(false);
  const [inspectorTab, setInspectorTab] = useState<'details' | 'dangling'>('details');

  const [editingDraft, setEditingDraft] = useState<DocxBookmarkDraft | null>(null);
  const [pendingDeleteIds, setPendingDeleteIds] = useState<string[] | null>(null);
  const [showSmartClean, setShowSmartClean] = useState(false);
  const [cleanRule, setCleanRule] = useState<DocxCleanupRule>(DEFAULT_DOCX_CLEANUP_RULE);
  const [showBatchFill, setShowBatchFill] = useState(false);
  const [fillRows, setFillRows] = useState<ImportedBookmarkFillRow[]>([]);
  const [fillFileName, setFillFileName] = useState('');
  const [showSaveModal, setShowSaveModal] = useState(false);

  const analysisKey = `${analysis.fileName}_${analysis.fileSize}_${analysis.bookmarks.length}`;
  const [prevKey, setPrevKey] = useState(analysisKey);
  if (analysisKey !== prevKey) {
    setPrevKey(analysisKey);
    setDrafts(bookmarkEntriesToDrafts(analysis.bookmarks));
    setUndoStack([]);
    setRedoStack([]);
    setSelectedIds(new Set());
    setActiveId(analysis.bookmarks[0]?.id ?? null);
    setFilter('all');
    setSearch('');
  }

  const commitDrafts = useCallback((updater: (prev: DocxBookmarkDraft[]) => DocxBookmarkDraft[]) => {
    setDrafts((prev) => {
      const next = updater(prev);
      setUndoStack((stack) => [...stack.slice(-39), prev]);
      setRedoStack([]);
      return next;
    });
  }, []);

  const handleUndo = useCallback(() => {
    setUndoStack((stack) => {
      if (stack.length === 0) return stack;
      const previous = stack[stack.length - 1];
      setDrafts((curr) => {
        setRedoStack((r) => [...r.slice(-39), curr]);
        return previous;
      });
      return stack.slice(0, -1);
    });
  }, []);

  const handleRedo = useCallback(() => {
    setRedoStack((stack) => {
      if (stack.length === 0) return stack;
      const next = stack[stack.length - 1];
      setDrafts((curr) => {
        setUndoStack((u) => [...u.slice(-39), curr]);
        return next;
      });
      return stack.slice(0, -1);
    });
  }, []);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (target && ['INPUT', 'TEXTAREA', 'SELECT'].includes(target.tagName)) return;
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) {
        e.preventDefault();
        handleUndo();
      } else if (
        (e.ctrlKey || e.metaKey) &&
        (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z'))
      ) {
        e.preventDefault();
        handleRedo();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleUndo, handleRedo]);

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
          list = list.filter((r) => re.test(r.draft.name) || re.test(r.draft.text));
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
    return list;
  }, [mergedRows, filter, search, regexMode]);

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

  const activeRow = useMemo(
    () => mergedRows.find((r) => r.draft.id === activeId) ?? null,
    [mergedRows, activeId],
  );

  const smartCleanMatches = useMemo(() => {
    return mergedRows.filter((row) => {
      if (cleanRule.protectSystemBookmarks && row.categories.includes('protected')) return false;
      if (cleanRule.protectReferenced && row.original.references.length > 0) return false;
      return (
        (cleanRule.removeJunk && row.categories.includes('junk')) ||
        (cleanRule.removeEmpty && row.categories.includes('empty')) ||
        (cleanRule.removeHidden && row.categories.includes('hidden')) ||
        (cleanRule.removeUnused && row.categories.includes('unused'))
      );
    });
  }, [mergedRows, cleanRule]);

  const requestDelete = (ids: string[]) => {
    if (ids.length === 0) return;
    const rows = mergedRows.filter((r) => ids.includes(r.draft.id));
    if (rows.some((r) => r.categories.includes('protected') || r.original.references.length > 0)) {
      setPendingDeleteIds(ids);
      return;
    }
    executeDelete(ids);
  };

  const executeDelete = (ids: string[]) => {
    const idSet = new Set(ids);
    commitDrafts((prev) => prev.filter((d) => !idSet.has(d.id)));
    setSelectedIds((prev) => {
      const next = new Set(prev);
      for (const id of ids) next.delete(id);
      return next;
    });
    if (activeId && idSet.has(activeId)) setActiveId(null);
    setPendingDeleteIds(null);
  };

  const handleSaveExport = async () => {
    try {
      const res = writeDocxChanges(rawBytes, { drafts });
      const suggested = buildCleanedFileName(analysis.fileName);
      const savedPath = await saveOfficeBytes(res.bytes, suggested, analysis.filePath, {
        document: true,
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
          <span
            key={cat}
            className="inline-flex items-center rounded px-1.5 py-0.5 text-[10px] font-medium bg-rose-100 text-rose-700"
          >
            {t.docxFilterJunk}
          </span>
        );
      case 'protected':
        return (
          <span
            key={cat}
            className="inline-flex items-center gap-0.5 rounded px-1.5 py-0.5 text-[10px] font-medium bg-sky-100 text-sky-700"
          >
            <Shield className="h-2.5 w-2.5" />
            {t.docxFilterProtected}
          </span>
        );
      case 'hidden':
        return (
          <span
            key={cat}
            className="inline-flex items-center rounded px-1.5 py-0.5 text-[10px] font-medium bg-purple-100 text-purple-700"
          >
            {t.filterHidden}
          </span>
        );
      case 'empty':
        return (
          <span
            key={cat}
            className="inline-flex items-center rounded px-1.5 py-0.5 text-[10px] font-medium bg-amber-100 text-amber-800"
          >
            {t.docxFilterEmpty}
          </span>
        );
      case 'crossStructure':
        return (
          <span
            key={cat}
            className="inline-flex items-center gap-0.5 rounded px-1.5 py-0.5 text-[10px] font-medium bg-indigo-100 text-indigo-700"
          >
            <Lock className="h-2.5 w-2.5" />
            {t.docxFilterCrossStructure}
          </span>
        );
      case 'unused':
        return (
          <span
            key={cat}
            className="inline-flex items-center rounded px-1.5 py-0.5 text-[10px] font-medium bg-slate-100 text-slate-600"
          >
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

  const filterTabs: Array<{ key: DocFilterKey; label: string; dotColor?: string }> = [
    { key: 'all', label: t.filterAll },
    { key: 'junk', label: t.docxFilterJunk, dotColor: 'bg-rose-500' },
    { key: 'protected', label: t.docxFilterProtected, dotColor: 'bg-sky-500' },
    { key: 'hidden', label: t.filterHidden, dotColor: 'bg-purple-500' },
    { key: 'empty', label: t.docxFilterEmpty, dotColor: 'bg-amber-500' },
    { key: 'unused', label: t.filterUnused, dotColor: 'bg-slate-400' },
    { key: 'crossStructure', label: t.docxFilterCrossStructure, dotColor: 'bg-indigo-500' },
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
    <div className="flex flex-col h-full min-h-0">
      {/* Top File Summary & Action Bar */}
      <div className="shrink-0 bg-white border-b border-slate-200 px-5 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="h-9 w-9 rounded-lg bg-blue-50 border border-blue-200 flex items-center justify-center shrink-0">
            <FileText className="h-5 w-5 text-blue-600" />
          </div>
          <div className="min-w-0">
            <div className="flex items-center gap-2 flex-wrap">
              <h2 className="text-sm font-semibold text-slate-900 truncate max-w-md">
                {analysis.fileName}
              </h2>
              <span
                className={`inline-flex items-center rounded-full border px-2 py-0.5 text-[11px] font-semibold ${getHealthTone(
                  analysis.healthScore,
                )}`}
              >
                {t.healthScore} {analysis.healthScore}
              </span>
              {analysis.hasMacros && (
                <span className="inline-flex items-center gap-1 rounded-full bg-indigo-50 border border-indigo-200 px-2 py-0.5 text-[11px] font-medium text-indigo-700">
                  <Shield className="h-3 w-3" />
                  {t.macrosProtected}
                </span>
              )}
              {diffStats.hasChanges && (
                <span className="inline-flex items-center rounded-full bg-amber-100 px-2 py-0.5 text-[11px] font-medium text-amber-800">
                  {t.unsavedChanges}
                </span>
              )}
            </div>
            <div className="text-[11px] text-slate-500 flex items-center gap-2.5 mt-0.5">
              <span>{formatBytes(analysis.fileSize)}</span>
              <span>·</span>
              <span>
                {analysis.scannedParts.length} {t.docxPartsCount}
              </span>
              {analysis.filePath && (
                <>
                  <span>·</span>
                  <span className="truncate max-w-sm font-mono">{analysis.filePath}</span>
                </>
              )}
            </div>
          </div>
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          <button
            type="button"
            onClick={onOpenFile}
            className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            {t.openFile}
          </button>

          {isTauriRuntime() && analysis.filePath && (
            <button
              type="button"
              onClick={() => openInSystemApp(analysis.filePath!)}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <ExternalLink className="h-3.5 w-3.5" />
              {t.openWithSystem}
            </button>
          )}

          <button
            type="button"
            onClick={() => setShowSmartClean(true)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100"
          >
            <Sparkles className="h-3.5 w-3.5" />
            {t.smartClean}
          </button>

          <div className="inline-flex items-center rounded-lg border border-slate-200 bg-white overflow-hidden">
            <button
              type="button"
              disabled={undoStack.length === 0}
              onClick={handleUndo}
              title={`${t.undo} (Ctrl+Z)`}
              className="p-1.5 text-slate-600 hover:bg-slate-50 disabled:opacity-35"
            >
              <Undo2 className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              disabled={redoStack.length === 0}
              onClick={handleRedo}
              title={`${t.redo} (Ctrl+Y)`}
              className="p-1.5 border-l border-slate-200 text-slate-600 hover:bg-slate-50 disabled:opacity-35"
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
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              {t.resetChanges}
            </button>
          )}

          <button
            type="button"
            onClick={() => setShowSaveModal(true)}
            className="inline-flex items-center gap-1.5 rounded-lg bg-blue-600 px-3.5 py-1.5 text-xs font-semibold text-white shadow-xs hover:bg-blue-700"
          >
            <Download className="h-3.5 w-3.5" />
            {t.saveAsNew}
          </button>
        </div>
      </div>

      {/* Open-in-App Warning */}
      {isOpenInApp && (
        <div className="shrink-0 bg-amber-50 border-b border-amber-200 px-5 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-900">
          <div className="flex items-center gap-2 min-w-0">
            <AlertTriangle className="h-4 w-4 shrink-0 text-amber-600" />
            <span>{t.openInAppWarning}</span>
          </div>
          {isTauriRuntime() && onSwitchToLive && (
            <button
              type="button"
              onClick={onSwitchToLive}
              className="shrink-0 rounded-md bg-amber-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-amber-700"
            >
              {t.switchToLiveBtn}
            </button>
          )}
        </div>
      )}

      {/* Filters & Search */}
      <div className="shrink-0 bg-slate-50/80 border-b border-slate-200 px-5 py-2.5 flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex items-center gap-1.5 flex-wrap">
          {filterTabs.map((tab) => {
            const active = filter === tab.key;
            return (
              <button
                key={tab.key}
                type="button"
                onClick={() => setFilter(tab.key)}
                className={`inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 text-xs font-medium transition border ${
                  active
                    ? 'bg-slate-900 text-white border-slate-900'
                    : 'bg-white text-slate-700 border-slate-200 hover:border-slate-300'
                }`}
              >
                {tab.dotColor && <span className={`h-1.5 w-1.5 rounded-full ${tab.dotColor}`} />}
                <span>{tab.label}</span>
                <span className={`text-[11px] tabular-nums ${active ? 'text-slate-300' : 'text-slate-400'}`}>
                  {filterCounts[tab.key]}
                </span>
              </button>
            );
          })}
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          <div className="relative">
            <Search className="h-3.5 w-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t.searchPlaceholder}
              className="w-52 rounded-lg border border-slate-200 bg-white pl-8 pr-12 py-1.5 text-xs focus:border-blue-500 focus:outline-none"
            />
            <button
              type="button"
              onClick={() => setRegexMode((v) => !v)}
              className={`absolute right-1.5 top-1/2 -translate-y-1/2 rounded px-1.5 py-0.5 text-[10px] font-mono font-semibold border ${
                regexMode
                  ? 'bg-blue-600 text-white border-blue-600'
                  : 'bg-slate-100 text-slate-500 border-slate-200'
              }`}
            >
              .*
            </button>
          </div>

          <button
            type="button"
            onClick={() => setShowBatchFill(true)}
            className="inline-flex items-center gap-1 rounded-lg border border-blue-300 bg-blue-50 px-2.5 py-1.5 text-xs font-medium text-blue-800 hover:bg-blue-100"
          >
            <Upload className="h-3.5 w-3.5" />
            {t.docxBatchFillBtn}
          </button>

          <button
            type="button"
            onClick={() =>
              saveTextFile(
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
              )
            }
            className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            {t.exportCsv}
          </button>

          <button
            type="button"
            onClick={() =>
              saveTextFile(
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
              )
            }
            className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            {t.exportJson}
          </button>
        </div>
      </div>

      {/* Bulk Action Bar */}
      {selectedIds.size > 0 && (
        <div className="shrink-0 bg-blue-950 text-white px-5 py-2 flex items-center justify-between gap-3 text-xs">
          <span className="font-medium">{fmt(t.selectedCount, { n: selectedIds.size })}</span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => requestDelete(Array.from(selectedIds))}
              className="inline-flex items-center gap-1 rounded-md bg-rose-600 hover:bg-rose-500 px-2.5 py-1 font-medium"
            >
              <Trash2 className="h-3.5 w-3.5" />
              {t.batchDelete}
            </button>
            <button
              type="button"
              onClick={() => setSelectedIds(new Set())}
              className="text-blue-200 hover:text-white px-2 py-1"
            >
              {t.clearSelection}
            </button>
          </div>
        </div>
      )}

      {/* Split Pane */}
      <div className="flex-1 min-h-0 flex overflow-hidden">
        <div className="flex-1 min-w-0 overflow-auto bg-white">
          <table className="w-full text-left border-collapse">
            <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600 uppercase tracking-wider">
              <tr>
                <th className="w-9 px-3 py-2.5">
                  <input
                    type="checkbox"
                    checked={
                      filteredRows.length > 0 &&
                      filteredRows.every((r) => selectedIds.has(r.draft.id))
                    }
                    onChange={toggleSelectAllVisible}
                    className="h-3.5 w-3.5 rounded border-slate-300 text-blue-600"
                  />
                </th>
                <th className="px-3 py-2.5">{t.docxColBookmark}</th>
                <th className="px-3 py-2.5 w-28">{t.docxColLocation}</th>
                <th className="px-3 py-2.5">{t.docxColPreview}</th>
                <th className="px-3 py-2.5 w-16 text-right">{t.colRefs}</th>
                <th className="px-3 py-2.5 w-40">{t.colStatus}</th>
                <th className="px-3 py-2.5 w-20 text-right">{t.colActions}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-16 text-center text-slate-400">
                    {t.noMatchingNames}
                  </td>
                </tr>
              ) : (
                filteredRows.map((row) => {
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
                          ? 'bg-blue-50/80'
                          : isChecked
                            ? 'bg-slate-50'
                            : 'hover:bg-slate-50/70'
                      }`}
                    >
                      <td
                        className="px-3 py-2.5"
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
                          className="h-3.5 w-3.5 rounded border-slate-300 text-blue-600"
                        />
                      </td>
                      <td className="px-3 py-2.5 font-mono font-medium text-slate-900 max-w-[190px] truncate">
                        <div className="flex items-center gap-1.5">
                          <Bookmark className="h-3.5 w-3.5 text-blue-500 shrink-0" />
                          <span className="truncate">{row.draft.name}</span>
                          {row.isModified && (
                            <span
                              className="h-1.5 w-1.5 rounded-full bg-amber-500 shrink-0"
                              title={t.unsavedChanges}
                            />
                          )}
                        </div>
                      </td>
                      <td className="px-3 py-2.5 text-slate-500 text-[11px] truncate max-w-[110px]">
                        {row.original.partLabel}
                      </td>
                      <td className="px-3 py-2.5 text-slate-600 max-w-[260px] truncate">
                        {preview || (
                          <span className="text-slate-400 italic">{t.docxEmptyAnchor}</span>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-right tabular-nums">
                        <span
                          className={`inline-flex items-center justify-center rounded-full px-2 py-0.5 text-[11px] font-medium ${
                            row.original.references.length > 0
                              ? 'bg-blue-50 text-blue-700'
                              : 'text-slate-400'
                          }`}
                        >
                          {row.original.references.length}
                        </span>
                      </td>
                      <td className="px-3 py-2.5">
                        <div className="flex flex-wrap gap-1">
                          {row.categories.length === 0 ? (
                            <span className="inline-flex items-center gap-0.5 text-[11px] text-emerald-600">
                              <CheckCircle2 className="h-3 w-3" />
                              OK
                            </span>
                          ) : (
                            row.categories.map(renderBadge)
                          )}
                        </div>
                      </td>
                      <td
                        className="px-3 py-2.5 text-right"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => setEditingDraft(row.draft)}
                            title={t.docxEditTitle}
                            className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
                          >
                            <Edit3 className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => requestDelete([row.draft.id])}
                            title={t.batchDelete}
                            className="rounded p-1 text-slate-400 hover:bg-rose-100 hover:text-rose-600"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {/* Right Inspector */}
        <aside className="w-[380px] shrink-0 border-l border-slate-200 bg-slate-50/60 flex flex-col min-h-0">
          <div className="shrink-0 flex border-b border-slate-200 bg-white px-2 pt-2 gap-1">
            <button
              type="button"
              onClick={() => setInspectorTab('details')}
              className={`px-3 py-2 text-xs font-medium border-b-2 transition ${
                inspectorTab === 'details'
                  ? 'border-blue-600 text-blue-700'
                  : 'border-transparent text-slate-500 hover:text-slate-800'
              }`}
            >
              {t.inspectorTabDetails}
            </button>
            <button
              type="button"
              onClick={() => setInspectorTab('dangling')}
              className={`px-3 py-2 text-xs font-medium border-b-2 transition inline-flex items-center gap-1.5 ${
                inspectorTab === 'dangling'
                  ? 'border-rose-600 text-rose-700'
                  : 'border-transparent text-slate-500 hover:text-slate-800'
              }`}
            >
              <Link2Off className="h-3.5 w-3.5" />
              {fmt(t.docxDanglingTab, { n: analysis.danglingReferences.length })}
            </button>
          </div>

          <div className="flex-1 overflow-y-auto p-4 space-y-4">
            {inspectorTab === 'dangling' ? (
              <div className="space-y-2.5">
                {analysis.danglingReferences.length === 0 ? (
                  <div className="text-center py-10 text-xs text-slate-400">
                    {t.docxDanglingEmpty}
                  </div>
                ) : (
                  <>
                    <div className="rounded-lg bg-rose-50 border border-rose-200 p-3 text-[11px] text-rose-800">
                      {t.docxDanglingWarn}
                    </div>
                    {analysis.danglingReferences.map((d, idx) => (
                      <div
                        key={`${d.partPath}_${d.missingBookmarkName}_${idx}`}
                        className="rounded-lg bg-white border border-rose-200 p-2.5 space-y-1"
                      >
                        <div className="flex items-center justify-between text-[11px]">
                          <span className="font-mono font-semibold text-rose-700">
                            {d.missingBookmarkName}
                          </span>
                          <span className="text-slate-500">{d.partLabel}</span>
                        </div>
                        <div className="font-mono text-[11px] bg-slate-50 rounded px-2 py-1 text-slate-700 break-all">
                          {d.instruction}
                        </div>
                      </div>
                    ))}
                  </>
                )}
              </div>
            ) : !activeRow ? (
              <div className="h-full flex items-center justify-center text-center text-xs text-slate-400 px-6">
                {t.inspectorEmpty}
              </div>
            ) : (
              <>
                <div className="rounded-xl bg-white border border-slate-200 p-3.5 space-y-2.5">
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <div className="font-mono text-sm font-semibold text-slate-900 break-all">
                        {activeRow.draft.name}
                      </div>
                      <div className="text-[11px] text-slate-500 mt-0.5">
                        {t.docxColLocation}:{' '}
                        <strong className="text-slate-700">{activeRow.original.partLabel}</strong>
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => setEditingDraft(activeRow.draft)}
                      className="shrink-0 rounded-md border border-slate-200 px-2 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50"
                    >
                      {t.docxEditTitle}
                    </button>
                  </div>

                  <div className="flex flex-wrap gap-1">
                    {activeRow.categories.map(renderBadge)}
                  </div>

                  <div>
                    <div className="text-[11px] font-medium text-slate-500 mb-1">
                      {t.docxColPreview}
                    </div>
                    <pre className="rounded-lg bg-slate-900 text-sky-200 p-2.5 text-[11px] whitespace-pre-wrap break-all max-h-40 overflow-auto">
                      {activeRow.draft.text || t.docxEmptyAnchor}
                    </pre>
                  </div>

                  {!activeRow.draft.isTextEditable && (
                    <div className="rounded-lg bg-amber-50 border border-amber-200 p-2.5 text-[11px] text-amber-900 flex items-start gap-1.5">
                      <Lock className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                      <span>{t.docxCrossStructureReadonly}</span>
                    </div>
                  )}
                </div>

                <div className="space-y-2">
                  <div className="flex items-center justify-between">
                    <h4 className="text-xs font-semibold text-slate-800">{t.referencesTitle}</h4>
                    <span className="text-[11px] text-slate-500 tabular-nums">
                      {activeRow.original.references.length}
                    </span>
                  </div>
                  {activeRow.original.references.length === 0 ? (
                    <div className="rounded-xl border border-dashed border-slate-200 bg-white p-4 text-center text-[11px] text-slate-400">
                      {t.noReferences}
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
                            className="rounded-lg bg-white border border-slate-200 p-2.5 space-y-1.5"
                          >
                            <div className="flex items-center justify-between text-[11px]">
                              <span className="font-medium text-slate-800">{ref.partLabel}</span>
                              <span className="rounded px-1.5 py-0.5 text-[10px] font-medium bg-blue-50 text-blue-700">
                                {getRefLabel(ref.sourceType)}
                              </span>
                            </div>
                            <div className="font-mono text-[11px] text-slate-700 bg-slate-50 rounded px-2 py-1 break-all">
                              <span>{before}</span>
                              <mark className="bg-amber-200 text-slate-950 rounded px-0.5 font-semibold">
                                {hit}
                              </mark>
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
          </div>
        </aside>
      </div>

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
            <div className="rounded-lg bg-rose-50 border border-rose-200 p-3 text-rose-800">
              {fmt(t.docxDangerDeleteProtected, { n: pendingDeleteStats.protectedCount })}
            </div>
          )}
          {pendingDeleteStats.referencedCount > 0 && (
            <div className="rounded-lg bg-amber-50 border border-amber-200 p-3 text-amber-900">
              {fmt(t.docxDangerDeleteReferenced, { n: pendingDeleteStats.referencedCount })}
            </div>
          )}
        </ConfirmDialog>
      )}

      {/* Smart Clean Modal */}
      {showSmartClean && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-4">
          <div className="w-full max-w-2xl rounded-xl bg-white shadow-2xl border border-slate-200 overflow-hidden flex flex-col max-h-[85vh]">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
              <div className="flex items-center gap-2">
                <Sparkles className="h-4 w-4 text-amber-600" />
                <h3 className="text-sm font-semibold text-slate-900">{t.docxSmartCleanTitle}</h3>
              </div>
              <button
                type="button"
                onClick={() => setShowSmartClean(false)}
                className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="p-5 space-y-4 overflow-y-auto">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                <div className="rounded-xl border border-slate-200 p-3 space-y-2 bg-slate-50/50">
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
                        checked={cleanRule[key]}
                        onChange={(e) => setCleanRule((r) => ({ ...r, [key]: e.target.checked }))}
                        className="h-4 w-4 mt-0.5 rounded border-slate-300 text-blue-600"
                      />
                      <span className="text-slate-700">{label}</span>
                    </label>
                  ))}
                </div>
                <div className="rounded-xl border border-blue-200 p-3 space-y-2 bg-blue-50/30">
                  {(
                    [
                      ['protectSystemBookmarks', t.docxRuleProtectSystem],
                      ['protectReferenced', t.ruleProtectReferenced],
                    ] as const
                  ).map(([key, label]) => (
                    <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={cleanRule[key]}
                        onChange={(e) => setCleanRule((r) => ({ ...r, [key]: e.target.checked }))}
                        className="h-4 w-4 mt-0.5 rounded border-slate-300 text-blue-600"
                      />
                      <span className="text-slate-700">{label}</span>
                    </label>
                  ))}
                </div>
              </div>
              <div>
                <div className="text-xs font-semibold text-slate-800 mb-2">
                  {fmt(t.smartCleanMatchesCount, { n: smartCleanMatches.length })}
                </div>
                <div className="border border-slate-200 rounded-lg divide-y divide-slate-100 max-h-52 overflow-y-auto">
                  {smartCleanMatches.length === 0 ? (
                    <div className="py-8 text-center text-xs text-slate-400">
                      {t.noMatchingNames}
                    </div>
                  ) : (
                    smartCleanMatches.map((m) => (
                      <div key={m.draft.id} className="flex items-center justify-between px-3 py-2 text-xs">
                        <span className="font-mono font-medium text-slate-900">{m.draft.name}</span>
                        <span className="text-slate-500 truncate max-w-xs">
                          {m.draft.text || t.docxEmptyAnchor}
                        </span>
                      </div>
                    ))
                  )}
                </div>
              </div>
            </div>
            <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-slate-200 bg-slate-50/70">
              <button
                type="button"
                onClick={() => setShowSmartClean(false)}
                className="rounded-lg border border-slate-200 bg-white px-4 py-1.5 text-xs font-medium text-slate-700"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                disabled={smartCleanMatches.length === 0}
                onClick={() => {
                  executeDelete(smartCleanMatches.map((m) => m.draft.id));
                  setShowSmartClean(false);
                }}
                className="rounded-lg bg-amber-600 px-4 py-1.5 text-xs font-semibold text-white hover:bg-amber-700 disabled:opacity-40"
              >
                {t.smartCleanApply} ({smartCleanMatches.length})
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Batch Fill Modal */}
      {showBatchFill && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-4">
          <div className="w-full max-w-xl rounded-xl bg-white shadow-2xl border border-slate-200 overflow-hidden">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
              <h3 className="text-sm font-semibold text-slate-900">{t.docxBatchFillTitle}</h3>
              <button
                type="button"
                onClick={() => setShowBatchFill(false)}
                className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="p-5 space-y-4 text-xs">
              <p className="text-slate-600 leading-relaxed">{t.docxBatchFillHint}</p>
              <label className="inline-flex items-center gap-2 rounded-lg border border-dashed border-blue-400 bg-blue-50/60 px-4 py-2 font-medium text-blue-800 cursor-pointer hover:bg-blue-50">
                <Upload className="h-4 w-4" />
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
                  <div className="font-medium text-slate-800">
                    {fmt(t.docxBatchFillMatched, {
                      matched: matchedFillCount,
                      total: fillRows.length,
                    })}
                  </div>
                  <div className="border border-slate-200 rounded-lg divide-y divide-slate-100 max-h-52 overflow-y-auto">
                    {fillRows.map((row, idx) => (
                      <div key={`${row.name}_${idx}`} className="px-3 py-2 flex justify-between gap-2">
                        <span className="font-mono font-medium text-slate-900 shrink-0">
                          {row.name}
                          {row.newName ? ` → ${row.newName}` : ''}
                        </span>
                        <span className="text-slate-600 truncate">{row.text ?? ''}</span>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
            <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-slate-200 bg-slate-50/70">
              <button
                type="button"
                onClick={() => setShowBatchFill(false)}
                className="rounded-lg border border-slate-200 bg-white px-4 py-1.5 text-xs font-medium text-slate-700"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                disabled={matchedFillCount === 0}
                onClick={handleApplyBatchFill}
                className="rounded-lg bg-blue-600 px-4 py-1.5 text-xs font-semibold text-white hover:bg-blue-700 disabled:opacity-40"
              >
                {t.docxBatchFillApply} ({matchedFillCount})
              </button>
            </div>
          </div>
        </div>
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
          <p className="text-slate-500">{t.saveSummarySubtitle}</p>
          <div className="grid grid-cols-3 gap-2">
            <div className="rounded-lg bg-slate-50 border border-slate-200 px-3 py-2 flex justify-between">
              <span>{t.saveSummaryRemoved}</span>
              <strong className="text-rose-700">-{diffStats.removed}</strong>
            </div>
            <div className="rounded-lg bg-slate-50 border border-slate-200 px-3 py-2 flex justify-between">
              <span>{t.saveSummaryRenamed}</span>
              <strong className="text-indigo-700">{diffStats.renamed}</strong>
            </div>
            <div className="rounded-lg bg-slate-50 border border-slate-200 px-3 py-2 flex justify-between">
              <span>{t.docxSaveSummaryFilled}</span>
              <strong className="text-blue-700">{diffStats.filled}</strong>
            </div>
          </div>
          {(diffStats.renamed > 0 || diffStats.filled > 0) && (
            <div className="text-[11px] text-blue-700 bg-blue-50 border border-blue-200 rounded-lg px-3 py-2">
              {t.docxSaveSummaryUpdateFields}
            </div>
          )}
        </ConfirmDialog>
      )}
    </div>
  );
};
