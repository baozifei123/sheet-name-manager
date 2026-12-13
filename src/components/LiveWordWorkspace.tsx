import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Bookmark,
  CheckCircle2,
  Crosshair,
  Edit3,
  FileSearch,
  Info,
  Link2Off,
  Plus,
  Radio,
  RefreshCw,
  Save,
  Search,
  Shield,
  Sparkles,
  Trash2,
} from 'lucide-react';
import {
  exportBookmarksToCsv,
  exportBookmarksToJson,
  type DocxDiagnosticCategory,
} from '../core';
import { fmt, type Translations } from '../i18n';
import {
  isTauriRuntime,
  saveTextFile,
  wordAddBookmarkAtSelection,
  wordDeleteBookmarks,
  wordEditBookmark,
  wordGetSelection,
  wordGetSnapshot,
  wordGotoBookmark,
  wordGotoReference,
  wordListDocuments,
  wordSaveDocument,
  type LiveWordBookmarkItem,
  type LiveWordDocInfo,
  type LiveWordRefItem,
  type LiveWordSnapshot,
} from '../platform/bridge';
import { BookmarkEditModal } from './BookmarkEditModal';
import { ConfirmDialog } from './ConfirmDialog';
import { DocSmartCleanModal } from './DocSmartCleanModal';
import { CopyButton } from './shared/CopyButton';
import {
  SortableTh,
  nextSortState,
  useTableVirtualizer,
  type SortState,
} from './shared/VirtualTableSupport';

interface LiveWordWorkspaceProps {
  t: Translations;
  isActiveView?: boolean;
  onOpenOfflinePath: (filePath: string) => void;
  onToast: (message: string, tone?: 'success' | 'info' | 'error') => void;
}

type LiveWordFilterKey = 'all' | 'junk' | 'protected' | 'hidden' | 'empty' | 'unused';

export const LiveWordWorkspace: React.FC<LiveWordWorkspaceProps> = ({
  t,
  isActiveView = true,
  onOpenOfflinePath,
  onToast,
}) => {
  const [docs, setDocs] = useState<LiveWordDocInfo[]>([]);
  const [selectedKey, setSelectedKey] = useState('');
  const [snapshot, setSnapshot] = useState<LiveWordSnapshot | null>(null);
  const [loading, setLoading] = useState(false);

  const [filter, setFilter] = useState<LiveWordFilterKey>('all');
  const [search, setSearch] = useState('');
  const [regexMode, setRegexMode] = useState(false);
  const [selectedNames, setSelectedNames] = useState<Set<string>>(new Set());
  const [activeName, setActiveName] = useState<string | null>(null);
  const [inspectorTab, setInspectorTab] = useState<'details' | 'dangling'>('details');

  const [modalState, setModalState] = useState<{
    mode: 'add' | 'edit';
    bookmark?: LiveWordBookmarkItem;
    selectionPreview?: string;
  } | null>(null);
  const [pendingDeleteNames, setPendingDeleteNames] = useState<string[] | null>(null);
  const [showSmartClean, setShowSmartClean] = useState(false);
  const searchInputRef = useRef<HTMLInputElement>(null);

  const makeKey = (d: LiveWordDocInfo) => `${d.hostProgId}::${d.name}`;

  const loadSnapshotFor = useCallback(
    async (doc: LiveWordDocInfo) => {
      setLoading(true);
      try {
        const snap = await wordGetSnapshot(doc.hostProgId, doc.name);
        setSnapshot(snap);
        setSelectedNames(new Set());
        setActiveName((prev) =>
          prev && snap.bookmarks.some((b) => b.name === prev)
            ? prev
            : (snap.bookmarks[0]?.name ?? null),
        );
      } catch (err) {
        onToast(err instanceof Error ? err.message : String(err), 'error');
      } finally {
        setLoading(false);
      }
    },
    [onToast],
  );

  const refreshAll = useCallback(
    async (preferKey?: string) => {
      if (!isTauriRuntime()) return;
      setLoading(true);
      try {
        const list = await wordListDocuments();
        setDocs(list);
        if (list.length === 0) {
          setSelectedKey('');
          setSnapshot(null);
          setActiveName(null);
          return;
        }
        const targetKey = preferKey ?? selectedKey;
        const found = list.find((d) => makeKey(d) === targetKey) ?? list[0];
        setSelectedKey(makeKey(found));
        const snap = await wordGetSnapshot(found.hostProgId, found.name);
        setSnapshot(snap);
        setSelectedNames(new Set());
        setActiveName(snap.bookmarks[0]?.name ?? null);
      } catch (err) {
        onToast(err instanceof Error ? err.message : String(err), 'error');
      } finally {
        setLoading(false);
      }
    },
    [selectedKey, onToast],
  );

  useEffect(() => {
    void refreshAll();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const enriched = useMemo(() => {
    if (!snapshot) return [];
    return snapshot.bookmarks.map((bm) => {
      const refs = snapshot.referencesByName[bm.name] ?? [];
      const categories: DocxDiagnosticCategory[] = [];
      if (bm.isProtected) categories.push('protected');
      if (bm.isJunk) categories.push('junk');
      if (bm.isHidden) categories.push('hidden');
      if (bm.isEmpty) categories.push('empty');
      if (!bm.isProtected && !bm.isJunk && refs.length === 0) categories.push('unused');
      return { bm, refs, categories };
    });
  }, [snapshot]);

  const filterCounts = useMemo(() => {
    const counts: Record<LiveWordFilterKey, number> = {
      all: enriched.length,
      junk: 0,
      protected: 0,
      hidden: 0,
      empty: 0,
      unused: 0,
    };
    for (const r of enriched) {
      for (const c of r.categories) {
        if (c in counts) counts[c as LiveWordFilterKey]++;
      }
    }
    return counts;
  }, [enriched]);

  const [sort, setSort] = useState<SortState<'name' | 'page' | 'refs' | 'status'> | null>(null);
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

  const filtered = useMemo(() => {
    let list = enriched;
    if (filter !== 'all') {
      list = list.filter((r) => r.categories.includes(filter));
    }
    if (search.trim()) {
      const q = search.trim();
      if (regexMode) {
        try {
          const re = new RegExp(q, 'i');
          list = list.filter((r) => re.test(r.bm.name) || re.test(r.bm.fullText));
        } catch {
          return [];
        }
      } else {
        const lower = q.toLowerCase();
        list = list.filter(
          (r) =>
            r.bm.name.toLowerCase().includes(lower) ||
            r.bm.fullText.toLowerCase().includes(lower),
        );
      }
    }
    if (sort) {
      const dir = sort.dir === 'asc' ? 1 : -1;
      list = [...list].sort((a, b) => {
        switch (sort.key) {
          case 'name':
            return a.bm.name.localeCompare(b.bm.name) * dir;
          case 'page':
            return ((a.bm.pageNumber ?? 0) - (b.bm.pageNumber ?? 0)) * dir;
          case 'refs':
            return (a.refs.length - b.refs.length) * dir;
          case 'status':
            return (a.categories.length - b.categories.length) * dir;
        }
      });
    }
    return list;
  }, [enriched, filter, search, regexMode, sort]);

  const { virtualizer, virtualItems, paddingTop, paddingBottom } = useTableVirtualizer(
    filtered.length,
    tableScrollRef,
    42,
  );

  const activeRow = useMemo(
    () => enriched.find((r) => r.bm.name === activeName) ?? null,
    [enriched, activeName],
  );

  const handleOpenAddAtSelection = async () => {
    if (!snapshot) return;
    try {
      const sel = await wordGetSelection(snapshot.document.hostProgId, snapshot.document.name);
      setModalState({ mode: 'add', selectionPreview: sel?.textPreview ?? '' });
    } catch {
      setModalState({ mode: 'add', selectionPreview: '' });
    }
  };

  const handleGotoBookmark = useCallback(
    async (name: string) => {
      if (!snapshot) return;
      try {
        await wordGotoBookmark(snapshot.document.hostProgId, snapshot.document.name, name);
        onToast(fmt(t.liveWordGotoSuccess, { name }), 'success');
      } catch (err) {
        onToast(err instanceof Error ? err.message : String(err), 'error');
      }
    },
    [snapshot, onToast, t.liveWordGotoSuccess],
  );

  const handleGotoRef = async (ref: LiveWordRefItem) => {
    if (!snapshot) return;
    try {
      await wordGotoReference(
        snapshot.document.hostProgId,
        snapshot.document.name,
        ref.sourceType,
        ref.collectionIndex,
      );
      onToast(t.liveWordGotoRefSuccess, 'success');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const executeDelete = useCallback(
    async (names: string[]) => {
      if (!snapshot) return;
      try {
        const n = await wordDeleteBookmarks(
          snapshot.document.hostProgId,
          snapshot.document.name,
          names,
        );
        setPendingDeleteNames(null);
        setShowSmartClean(false);
        onToast(fmt(t.liveWordDeleteSuccess, { n }), 'success');
        await loadSnapshotFor(snapshot.document);
      } catch (err) {
        onToast(err instanceof Error ? err.message : String(err), 'error');
      }
    },
    [snapshot, onToast, t.liveWordDeleteSuccess, loadSnapshotFor],
  );

  const requestDelete = useCallback(
    (names: string[]) => {
      if (names.length === 0) return;
      const rows = enriched.filter((r) => names.includes(r.bm.name));
      if (rows.some((r) => r.bm.isProtected || r.refs.length > 0)) {
        setPendingDeleteNames(names);
        return;
      }
      void executeDelete(names);
    },
    [enriched, executeDelete],
  );

  useEffect(() => {
    if (!isActiveView || !snapshot) return;
    const anyModalOpen = Boolean(modalState || pendingDeleteNames || showSmartClean);
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        searchInputRef.current?.focus();
        searchInputRef.current?.select();
        return;
      }
      if (e.key === 'F5' && !anyModalOpen) {
        e.preventDefault();
        void refreshAll(selectedKey);
        return;
      }
      const target = e.target as HTMLElement | null;
      if (target && ['INPUT', 'TEXTAREA', 'SELECT'].includes(target.tagName)) return;
      if (anyModalOpen) return;
      if (e.key === 'Delete') {
        const targets =
          selectedNames.size > 0 ? Array.from(selectedNames) : activeName ? [activeName] : [];
        if (targets.length > 0) {
          e.preventDefault();
          requestDelete(targets);
        }
      } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        if (filtered.length === 0) return;
        e.preventDefault();
        const curIdx = filtered.findIndex((r) => r.bm.name === activeName);
        const nextIdx =
          e.key === 'ArrowDown'
            ? Math.min(filtered.length - 1, curIdx < 0 ? 0 : curIdx + 1)
            : Math.max(0, curIdx < 0 ? 0 : curIdx - 1);
        setActiveName(filtered[nextIdx].bm.name);
        virtualizer.scrollToIndex(nextIdx, { align: 'auto' });
      } else if (e.key === 'Enter' && activeName) {
        e.preventDefault();
        void handleGotoBookmark(activeName);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    isActiveView,
    snapshot,
    modalState,
    pendingDeleteNames,
    showSmartClean,
    refreshAll,
    selectedKey,
    selectedNames,
    activeName,
    requestDelete,
    filtered,
    virtualizer,
    handleGotoBookmark,
  ]);

  const handleSave = async () => {
    if (!snapshot) return;
    try {
      await wordSaveDocument(snapshot.document.hostProgId, snapshot.document.name);
      onToast(t.liveWordSavedToast, 'success');
      await loadSnapshotFor(snapshot.document);
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleDeepOffline = () => {
    if (!snapshot) return;
    const full = snapshot.document.fullName;
    if (!full || (!full.includes('\\') && !full.includes('/'))) {
      onToast(t.liveNoDiskFileHint, 'info');
      return;
    }
    onOpenOfflinePath(full);
  };

  const renderBadge = (cat: DocxDiagnosticCategory) => {
    switch (cat) {
      case 'junk':
        return (
          <span key={cat} className="rounded px-1.5 py-0.5 text-[10px] font-medium bg-rose-100 text-rose-700">
            {t.docxFilterJunk}
          </span>
        );
      case 'protected':
        return (
          <span key={cat} className="inline-flex items-center gap-0.5 rounded px-1.5 py-0.5 text-[10px] font-medium bg-sky-100 text-sky-700">
            <Shield className="h-2.5 w-2.5" />
            {t.docxFilterProtected}
          </span>
        );
      case 'hidden':
        return (
          <span key={cat} className="rounded px-1.5 py-0.5 text-[10px] font-medium bg-purple-100 text-purple-700">
            {t.filterHidden}
          </span>
        );
      case 'empty':
        return (
          <span key={cat} className="rounded px-1.5 py-0.5 text-[10px] font-medium bg-amber-100 text-amber-800">
            {t.docxFilterEmpty}
          </span>
        );
      case 'unused':
        return (
          <span key={cat} className="rounded px-1.5 py-0.5 text-[10px] font-medium bg-slate-100 text-slate-600">
            {t.filterUnused}
          </span>
        );
      default:
        return null;
    }
  };

  const getRefLabel = (st: LiveWordRefItem['sourceType']) => {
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

  if (!isTauriRuntime()) {
    return (
      <div className="h-full flex items-center justify-center p-8">
        <div className="max-w-md rounded-2xl border border-slate-200 bg-white p-8 text-center shadow-xs">
          <Radio className="h-10 w-10 text-blue-600 mx-auto mb-3" />
          <h3 className="text-sm font-semibold text-slate-900">{t.liveDesktopOnlyTitle}</h3>
          <p className="text-xs text-slate-500 mt-2 leading-relaxed">{t.liveDesktopOnlyDesc}</p>
        </div>
      </div>
    );
  }

  if (!snapshot) {
    return (
      <div className="h-full flex items-center justify-center p-8">
        <div className="max-w-lg rounded-2xl border-2 border-dashed border-slate-300 bg-white p-10 text-center shadow-xs">
          <div className="mx-auto h-14 w-14 rounded-2xl bg-blue-50 border border-blue-200 flex items-center justify-center mb-4">
            <Bookmark className="h-7 w-7 text-blue-600" />
          </div>
          <h3 className="text-base font-semibold text-slate-900">{t.liveWordEmptyTitle}</h3>
          <p className="text-xs text-slate-500 mt-2 leading-relaxed">{t.liveWordEmptyDesc}</p>
          <button
            type="button"
            disabled={loading}
            onClick={() => void refreshAll()}
            className="mt-6 inline-flex items-center gap-2 rounded-lg bg-blue-600 px-4 py-2 text-xs font-semibold text-white shadow-xs hover:bg-blue-700 disabled:opacity-50"
          >
            <RefreshCw className={`h-4 w-4 ${loading ? 'animate-spin' : ''}`} />
            {t.liveRefresh}
          </button>
        </div>
      </div>
    );
  }

  const pendingStats = {
    protectedCount: pendingDeleteNames
      ? enriched.filter((r) => pendingDeleteNames.includes(r.bm.name) && r.bm.isProtected).length
      : 0,
    referencedCount: pendingDeleteNames
      ? enriched.filter((r) => pendingDeleteNames.includes(r.bm.name) && r.refs.length > 0).length
      : 0,
  };

  const filterTabs: Array<{ key: LiveWordFilterKey; label: string; dotColor?: string }> = [
    { key: 'all', label: t.filterAll },
    { key: 'junk', label: t.docxFilterJunk, dotColor: 'bg-rose-500' },
    { key: 'protected', label: t.docxFilterProtected, dotColor: 'bg-sky-500' },
    { key: 'hidden', label: t.filterHidden, dotColor: 'bg-purple-500' },
    { key: 'empty', label: t.docxFilterEmpty, dotColor: 'bg-amber-500' },
    { key: 'unused', label: t.filterUnused, dotColor: 'bg-slate-400' },
  ];

  return (
    <div className="flex flex-col h-full min-h-0">
      {/* Top Connected Doc Bar */}
      <div className="shrink-0 bg-white border-b border-slate-200 px-5 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5 flex-wrap min-w-0">
          <span className="inline-flex items-center gap-1.5 rounded-full bg-blue-50 border border-blue-200 px-2.5 py-1 text-[11px] font-semibold text-blue-700 shrink-0">
            <span className="h-2 w-2 rounded-full bg-blue-500 animate-pulse" />
            {snapshot.document.hostLabel}
          </span>

          <select
            value={selectedKey}
            onChange={(e) => {
              const nextKey = e.target.value;
              setSelectedKey(nextKey);
              const target = docs.find((d) => makeKey(d) === nextKey);
              if (target) void loadSnapshotFor(target);
            }}
            aria-label={t.liveWordDocSelect}
            className="max-w-sm rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-900 focus:border-blue-500 focus:outline-none"
          >
            {docs.map((d) => (
              <option key={makeKey(d)} value={makeKey(d)}>
                {d.name} {d.isActive ? `(${t.liveActiveBadge})` : ''}
              </option>
            ))}
          </select>

          {!snapshot.document.saved && (
            <span className="rounded-full bg-amber-100 text-amber-800 px-2 py-0.5 text-[11px] font-medium">
              {t.liveUnsavedBadge}
            </span>
          )}

          <button
            type="button"
            disabled={loading}
            onClick={() => void refreshAll(selectedKey)}
            className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            <RefreshCw className={`h-3.5 w-3.5 ${loading ? 'animate-spin' : ''}`} />
            {t.liveRefresh}
          </button>
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          <button
            type="button"
            onClick={() => setShowSmartClean(true)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100"
          >
            <Sparkles className="h-3.5 w-3.5" />
            {t.smartClean}
          </button>

          <button
            type="button"
            onClick={handleDeepOffline}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            <FileSearch className="h-3.5 w-3.5" />
            {t.liveOpenOfflineAudit}
          </button>

          <button
            type="button"
            onClick={() => void handleSave()}
            className="inline-flex items-center gap-1.5 rounded-lg bg-blue-600 px-3.5 py-1.5 text-xs font-semibold text-white shadow-xs hover:bg-blue-700"
          >
            <Save className="h-3.5 w-3.5" />
            {t.liveWordSaveInApp}
          </button>
        </div>
      </div>

      {/* Safety Banner */}
      <div className="shrink-0 bg-blue-50/70 border-b border-blue-200/70 px-5 py-1.5 flex items-center gap-2 text-[11px] text-blue-900">
        <Info className="h-3.5 w-3.5 shrink-0 text-blue-700" />
        <span>{t.liveWordSafetyHint}</span>
      </div>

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

        <div className="flex items-center gap-2">
          <div className="relative">
            <Search className="h-3.5 w-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              ref={searchInputRef}
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t.docxSearchPlaceholder}
              title={regexInvalid ? t.invalidRegexHint : undefined}
              className={`w-52 rounded-lg border bg-white pl-8 pr-12 py-1.5 text-xs focus:outline-none focus:ring-2 ${
                regexInvalid
                  ? 'border-rose-400 text-rose-700 focus:border-rose-500 focus:ring-rose-500/20'
                  : 'border-slate-200 focus:border-blue-500 focus:ring-blue-500/20'
              }`}
            />
            <button
              type="button"
              onClick={() => setRegexMode((v) => !v)}
              title="Regex"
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
            onClick={() => void handleOpenAddAtSelection()}
            className="inline-flex items-center gap-1 rounded-lg border border-blue-300 bg-blue-50 px-2.5 py-1.5 text-xs font-medium text-blue-800 hover:bg-blue-100"
          >
            <Plus className="h-3.5 w-3.5" />
            {t.liveWordNewFromSelection}
          </button>

          <button
            type="button"
            onClick={async () => {
              try {
                const csv = exportBookmarksToCsv(
                  enriched.map((r) => ({
                    name: r.bm.name,
                    partLabel: r.bm.pageNumber ? `P.${r.bm.pageNumber}` : '-',
                    text: r.bm.fullText,
                    isTextEditable: true,
                    isHidden: r.bm.isHidden,
                    isProtected: r.bm.isProtected,
                    referenceCount: r.refs.length,
                    categories: r.categories,
                  })),
                );
                const saved = await saveTextFile(
                  csv,
                  `${snapshot.document.name.replace(/\.[^.]+$/, '')}_live_bookmarks.csv`,
                  'CSV',
                  'csv',
                );
                if (saved) onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
              } catch (err) {
                onToast(err instanceof Error ? err.message : String(err), 'error');
              }
            }}
            className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            {t.exportCsv}
          </button>

          <button
            type="button"
            onClick={async () => {
              try {
                const json = exportBookmarksToJson(
                  snapshot.document.name,
                  enriched.map((r) => ({
                    name: r.bm.name,
                    partLabel: r.bm.pageNumber ? `P.${r.bm.pageNumber}` : '-',
                    text: r.bm.fullText,
                    isTextEditable: true,
                    isHidden: r.bm.isHidden,
                    isProtected: r.bm.isProtected,
                    referenceCount: r.refs.length,
                    categories: r.categories,
                  })),
                );
                const saved = await saveTextFile(
                  json,
                  `${snapshot.document.name.replace(/\.[^.]+$/, '')}_live_bookmarks.json`,
                  'JSON',
                  'json',
                );
                if (saved) onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
              } catch (err) {
                onToast(err instanceof Error ? err.message : String(err), 'error');
              }
            }}
            className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            {t.exportJson}
          </button>
        </div>
      </div>

      {/* Bulk Bar */}
      {selectedNames.size > 0 && (
        <div className="shrink-0 bg-blue-950 text-white px-5 py-2 flex items-center justify-between gap-3 text-xs">
          <span className="font-medium">{fmt(t.selectedCount, { n: selectedNames.size })}</span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => requestDelete(Array.from(selectedNames))}
              className="inline-flex items-center gap-1 rounded-md bg-rose-600 hover:bg-rose-500 px-2.5 py-1 font-medium"
            >
              <Trash2 className="h-3.5 w-3.5" />
              {t.batchDelete}
            </button>
            <button
              type="button"
              onClick={() => setSelectedNames(new Set())}
              className="text-blue-200 hover:text-white px-2 py-1"
            >
              {t.clearSelection}
            </button>
          </div>
        </div>
      )}

      {/* Split Pane */}
      <div className="flex-1 min-h-0 flex overflow-hidden">
        <div ref={tableScrollRef} className="flex-1 min-w-0 overflow-auto bg-white">
          <table className="w-full text-left border-collapse">
            <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600 uppercase tracking-wider">
              <tr>
                <th className="w-9 px-3 py-2.5">
                  <input
                    type="checkbox"
                    checked={
                      filtered.length > 0 && filtered.every((r) => selectedNames.has(r.bm.name))
                    }
                    onChange={() => {
                      const vis = filtered.map((r) => r.bm.name);
                      const all = vis.length > 0 && vis.every((n) => selectedNames.has(n));
                      setSelectedNames((prev) => {
                        const next = new Set(prev);
                        for (const n of vis) {
                          if (all) next.delete(n);
                          else next.add(n);
                        }
                        return next;
                      });
                    }}
                    className="h-3.5 w-3.5 rounded border-slate-300 text-blue-600"
                  />
                </th>
                <SortableTh
                  label={t.docxColBookmark}
                  sortKey="name"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2.5"
                />
                <SortableTh
                  label={t.docxColPage}
                  sortKey="page"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  align="center"
                  className="px-3 py-2.5 w-16 text-center"
                />
                <th className="px-3 py-2.5">{t.docxColPreview}</th>
                <SortableTh
                  label={t.colRefs}
                  sortKey="refs"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  align="right"
                  className="px-3 py-2.5 w-16 text-right"
                />
                <SortableTh
                  label={t.colStatus}
                  sortKey="status"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2.5 w-36"
                />
                <th className="px-3 py-2.5 w-36 text-right">{t.colActions}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {filtered.length === 0 ? (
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
                    const row = filtered[vItem.index];
                    const isActive = row.bm.name === activeName;
                    const isChecked = selectedNames.has(row.bm.name);
                    return (
                    <tr
                      key={row.bm.name}
                      onClick={() => {
                        setActiveName(row.bm.name);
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
                      <td className="px-3 py-2.5" onClick={(e) => e.stopPropagation()}>
                        <input
                          type="checkbox"
                          checked={isChecked}
                          onChange={() => {
                            setSelectedNames((prev) => {
                              const next = new Set(prev);
                              if (next.has(row.bm.name)) next.delete(row.bm.name);
                              else next.add(row.bm.name);
                              return next;
                            });
                          }}
                          className="h-3.5 w-3.5 rounded border-slate-300 text-blue-600"
                        />
                      </td>
                      <td className="px-3 py-2.5 font-mono font-medium text-slate-900 max-w-[180px] truncate">
                        {row.bm.name}
                      </td>
                      <td className="px-3 py-2.5 text-center tabular-nums text-slate-500">
                        {row.bm.pageNumber ? `P.${row.bm.pageNumber}` : '-'}
                      </td>
                      <td className="px-3 py-2.5 text-slate-600 max-w-[240px] truncate">
                        {row.bm.textPreview || (
                          <span className="text-slate-400 italic">{t.docxEmptyAnchor}</span>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-right tabular-nums">
                        <span
                          className={`inline-flex items-center justify-center rounded-full px-2 py-0.5 text-[11px] font-medium ${
                            row.refs.length > 0 ? 'bg-blue-50 text-blue-700' : 'text-slate-400'
                          }`}
                        >
                          {row.refs.length}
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
                      <td className="px-3 py-2.5 text-right" onClick={(e) => e.stopPropagation()}>
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => void handleGotoBookmark(row.bm.name)}
                            className="inline-flex items-center gap-1 rounded-md border border-blue-200 bg-blue-50 px-2 py-1 text-[11px] font-medium text-blue-800 hover:bg-blue-100"
                          >
                            <Crosshair className="h-3 w-3" />
                            {t.liveGotoBtn}
                          </button>
                          <button
                            type="button"
                            onClick={() => setModalState({ mode: 'edit', bookmark: row.bm })}
                            title={t.docxEditTitle}
                            className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
                          >
                            <Edit3 className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => requestDelete([row.bm.name])}
                            title={t.batchDelete}
                            className="rounded p-1 text-slate-400 hover:bg-rose-100 hover:text-rose-600"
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

        {/* Right Inspector */}
        <aside className="w-[370px] shrink-0 border-l border-slate-200 bg-slate-50/60 flex flex-col min-h-0">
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
              {fmt(t.docxDanglingTab, { n: snapshot.danglingReferences.length })}
            </button>
          </div>

          <div className="flex-1 overflow-y-auto p-4 space-y-4">
            {inspectorTab === 'dangling' ? (
              snapshot.danglingReferences.length === 0 ? (
                <div className="text-center py-10 text-xs text-slate-400">{t.docxDanglingEmpty}</div>
              ) : (
                <div className="space-y-2">
                  <div className="rounded-lg bg-rose-50 border border-rose-200 p-3 text-[11px] text-rose-800">
                    {t.docxDanglingWarn}
                  </div>
                  {snapshot.danglingReferences.map((ref, idx) => (
                    <div
                      key={`${ref.sourceType}_${ref.collectionIndex}_${idx}`}
                      onClick={() => void handleGotoRef(ref)}
                      title={t.liveWordGotoRefTip}
                      className="cursor-pointer rounded-lg bg-white border border-rose-200 p-2.5 space-y-1 hover:bg-rose-50/40"
                    >
                      <div className="flex items-center justify-between text-[11px]">
                        <span className="font-mono font-semibold text-rose-700 inline-flex items-center gap-1">
                          <Crosshair className="h-3 w-3" />
                          {ref.targetName}
                        </span>
                        <span className="text-slate-500">
                          {ref.pageNumber ? `P.${ref.pageNumber}` : getRefLabel(ref.sourceType)}
                        </span>
                      </div>
                      <div className="font-mono text-[11px] bg-slate-50 rounded px-2 py-1 text-slate-700 break-all">
                        {ref.instruction}
                      </div>
                    </div>
                  ))}
                </div>
              )
            ) : !activeRow ? (
              <div className="h-full flex items-center justify-center text-center text-xs text-slate-400 px-6">
                {t.docxInspectorEmpty}
              </div>
            ) : (
              <>
                <div className="rounded-xl bg-white border border-slate-200 p-3.5 space-y-2.5">
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <div className="font-mono text-sm font-semibold text-slate-900 break-all select-text">
                        {activeRow.bm.name}
                      </div>
                      <div className="text-[11px] text-slate-500 mt-0.5">
                        {activeRow.bm.pageNumber ? `${t.docxColPage}: P.${activeRow.bm.pageNumber}` : ''}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => void handleGotoBookmark(activeRow.bm.name)}
                      className="shrink-0 inline-flex items-center gap-1 rounded-md bg-blue-600 px-2.5 py-1 text-[11px] font-medium text-white hover:bg-blue-700"
                    >
                      <Crosshair className="h-3 w-3" />
                      {t.liveGotoBtn}
                    </button>
                  </div>
                  <div className="flex flex-wrap gap-1">{activeRow.categories.map(renderBadge)}</div>
                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <span className="text-[11px] font-medium text-slate-500">
                        {t.docxColPreview}
                      </span>
                      {activeRow.bm.fullText && (
                        <CopyButton
                          text={activeRow.bm.fullText}
                          title={t.copyText}
                          onCopied={() => onToast(t.copiedToast, 'info')}
                        />
                      )}
                    </div>
                    <pre className="rounded-lg bg-slate-900 text-sky-200 p-2.5 text-[11px] whitespace-pre-wrap break-all max-h-40 overflow-auto select-text">
                      {activeRow.bm.fullText || t.docxEmptyAnchor}
                    </pre>
                  </div>
                </div>

                <div className="space-y-2">
                  <div className="flex items-center justify-between">
                    <h4 className="text-xs font-semibold text-slate-800">{t.docxReferencesTitle}</h4>
                    <span className="text-[11px] text-slate-500 tabular-nums">
                      {activeRow.refs.length}
                    </span>
                  </div>
                  {activeRow.refs.length === 0 ? (
                    <div className="rounded-xl border border-dashed border-slate-200 bg-white p-4 text-center text-[11px] text-slate-400">
                      {t.docxNoReferences}
                    </div>
                  ) : (
                    activeRow.refs.map((ref, idx) => {
                      const before = ref.instruction.slice(0, ref.matchStart);
                      const hit = ref.instruction.slice(ref.matchStart, ref.matchEnd);
                      const after = ref.instruction.slice(ref.matchEnd);
                      return (
                        <div
                          key={`${ref.sourceType}_${ref.collectionIndex}_${idx}`}
                          onClick={() => void handleGotoRef(ref)}
                          title={t.liveWordGotoRefTip}
                          className="cursor-pointer rounded-lg bg-white border border-slate-200 p-2.5 space-y-1.5 hover:border-blue-400 hover:bg-blue-50/30 transition"
                        >
                          <div className="flex items-center justify-between text-[11px]">
                            <span className="font-medium text-slate-800 inline-flex items-center gap-1">
                              <Crosshair className="h-3 w-3 text-blue-600" />
                              {ref.pageNumber ? `P.${ref.pageNumber}` : `#${ref.collectionIndex}`}
                            </span>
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
                    })
                  )}
                </div>
              </>
            )}
          </div>
        </aside>
      </div>

      {/* Add / Edit Modal */}
      {modalState && (
        <BookmarkEditModal
          t={t}
          mode={modalState.mode}
          initialName={modalState.bookmark?.name}
          initialText={modalState.bookmark?.fullText}
          isTextEditable={true}
          selectionPreview={modalState.selectionPreview}
          existingLowerNames={new Set(snapshot.bookmarks.map((b) => b.name.toLowerCase()))}
          onClose={() => setModalState(null)}
          onSubmit={async ({ name, text, textChanged }) => {
            try {
              if (modalState.mode === 'add') {
                await wordAddBookmarkAtSelection(
                  snapshot.document.hostProgId,
                  snapshot.document.name,
                  name,
                );
                onToast(fmt(t.liveWordAddSuccess, { name }), 'success');
              } else if (modalState.bookmark) {
                const res = await wordEditBookmark({
                  hostProgId: snapshot.document.hostProgId,
                  docName: snapshot.document.name,
                  oldName: modalState.bookmark.name,
                  newName: name,
                  newText: textChanged ? text : null,
                  syncRefs: name !== modalState.bookmark.name,
                });
                onToast(fmt(t.liveWordEditSuccess, { name, refs: res.updatedRefs }), 'success');
              }
              setModalState(null);
              await loadSnapshotFor(snapshot.document);
            } catch (err) {
              onToast(err instanceof Error ? err.message : String(err), 'error');
            }
          }}
        />
      )}

      {/* High-risk delete confirmation */}
      {pendingDeleteNames && (
        <ConfirmDialog
          t={t}
          title={t.dangerDeleteTitle}
          tone="danger"
          confirmLabel={t.dangerDeleteConfirm}
          onCancel={() => setPendingDeleteNames(null)}
          onConfirm={() => void executeDelete(pendingDeleteNames)}
        >
          {pendingStats.protectedCount > 0 && (
            <div className="rounded-lg bg-rose-50 border border-rose-200 p-3 text-rose-800">
              {fmt(t.docxDangerDeleteProtected, { n: pendingStats.protectedCount })}
            </div>
          )}
          {pendingStats.referencedCount > 0 && (
            <div className="rounded-lg bg-amber-50 border border-amber-200 p-3 text-amber-900">
              {fmt(t.docxDangerDeleteReferenced, { n: pendingStats.referencedCount })}
            </div>
          )}
        </ConfirmDialog>
      )}

      {/* Smart Clean Modal (full customizable Word rules) */}
      {showSmartClean && (
        <DocSmartCleanModal
          t={t}
          items={enriched.map((r) => ({
            id: r.bm.name,
            name: r.bm.name,
            locationLabel: r.bm.pageNumber ? `P.${r.bm.pageNumber}` : '-',
            previewText: r.bm.textPreview,
            isProtected: r.bm.isProtected,
            isJunk: r.bm.isJunk,
            isHidden: r.bm.isHidden,
            isEmpty: r.bm.isEmpty,
            referenceCount: r.refs.length,
          }))}
          onClose={() => setShowSmartClean(false)}
          onApply={(names) => void executeDelete(names)}
        />
      )}
    </div>
  );
};
