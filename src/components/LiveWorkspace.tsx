import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  Crosshair,
  Edit3,
  Eye,
  EyeOff,
  FileSearch,
  Info,
  Plus,
  Radar,
  Radio,
  RefreshCw,
  Save,
  Search,
  Shield,
  Sparkles,
  Trash2,
  Wand2,
} from 'lucide-react';
import {
  exportRowsToCsv,
  exportRowsToJson,
  extractErrorTokens,
  extractExternalRefs,
  type DefinedNameDraft,
  type DiagnosticCategory,
  type SheetInfo,
} from '../core';
import { fmt, type Translations } from '../i18n';
import {
  isTauriRuntime,
  liveAddName,
  liveDeleteNames,
  liveEditName,
  liveGetSelection,
  liveGetSnapshot,
  liveGotoCell,
  liveGotoName,
  liveInlineDeleteNames,
  liveListWorkbooks,
  liveSaveWorkbook,
  liveScanReferences,
  liveSetNamesVisible,
  saveTextFile,
  type LiveNameItem,
  type LiveReferenceItem,
  type LiveWorkbookInfo,
  type LiveWorkbookSnapshot,
} from '../platform/bridge';
import { BatchRenameModal } from './BatchRenameModal';
import { ConfirmDialog } from './ConfirmDialog';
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

interface LiveWorkspaceProps {
  t: Translations;
  isActiveView?: boolean;
  onOpenOfflinePath: (filePath: string) => void;
  onToast: (message: string, tone?: 'success' | 'info' | 'error') => void;
}

type LiveFilterKey =
  | 'all'
  | 'error'
  | 'external'
  | 'hidden'
  | 'dynamicRef'
  | 'unused'
  | 'conflict'
  | 'builtin';

interface EnrichedLiveRow {
  item: LiveNameItem;
  categories: DiagnosticCategory[];
  scopeLabel: string;
  references: LiveReferenceItem[] | null;
}

export const LiveWorkspace: React.FC<LiveWorkspaceProps> = ({
  t,
  isActiveView = true,
  onOpenOfflinePath,
  onToast,
}) => {
  const [workbooks, setWorkbooks] = useState<LiveWorkbookInfo[]>([]);
  const [selectedKey, setSelectedKey] = useState<string>('');
  const [snapshot, setSnapshot] = useState<LiveWorkbookSnapshot | null>(null);
  const [refsByName, setRefsByName] = useState<Record<string, LiveReferenceItem[]> | null>(null);
  const [refsState, setRefsState] = useState<'unscanned' | 'fresh' | 'stale'>('unscanned');
  const [loading, setLoading] = useState(false);
  const [scanningRefs, setScanningRefs] = useState(false);

  const [filter, setFilter] = useState<LiveFilterKey>('all');
  const [search, setSearch] = useState('');
  const [regexMode, setRegexMode] = useState(false);
  const [selectedFullNames, setSelectedFullNames] = useState<Set<string>>(new Set());
  const [activeFullName, setActiveFullName] = useState<string | null>(null);
  const [inspectorOpen, setInspectorOpen] = useState(true);

  const [editModal, setEditModal] = useState<{
    mode: 'add' | 'edit';
    liveItem?: LiveNameItem;
    prefillRefersTo?: string;
  } | null>(null);
  const [showBatchRename, setShowBatchRename] = useState(false);
  const [pendingDeleteNames, setPendingDeleteNames] = useState<string[] | null>(null);
  const [unscannedDeleteNames, setUnscannedDeleteNames] = useState<string[] | null>(null);
  const [showSmartCleanModal, setShowSmartCleanModal] = useState(false);
  const searchInputRef = useRef<HTMLInputElement>(null);

  const makeWbKey = (wb: LiveWorkbookInfo) => `${wb.hostProgId}::${wb.name}`;

  const loadSnapshotFor = useCallback(
    async (wb: LiveWorkbookInfo, refAction: 'keep' | 'stale' | 'reset' = 'reset') => {
      setLoading(true);
      try {
        const snap = await liveGetSnapshot(wb.hostProgId, wb.name);
        setSnapshot(snap);
        setSelectedFullNames(new Set());
        if (refAction === 'reset') {
          setRefsByName(null);
          setRefsState('unscanned');
        } else if (refAction === 'stale') {
          setRefsState((prev) => (prev === 'fresh' ? 'stale' : prev));
        }
        setActiveFullName((prev) =>
          prev && snap.names.some((n) => n.fullName === prev)
            ? prev
            : (snap.names[0]?.fullName ?? null),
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
        const list = await liveListWorkbooks();
        setWorkbooks(list);
        if (list.length === 0) {
          setSelectedKey('');
          setSnapshot(null);
          setRefsByName(null);
          setRefsState('unscanned');
          setActiveFullName(null);
          return;
        }
        const targetKey = preferKey ?? selectedKey;
        const found = list.find((w) => makeWbKey(w) === targetKey) ?? list[0];
        const nextKey = makeWbKey(found);
        setSelectedKey(nextKey);
        const snap = await liveGetSnapshot(found.hostProgId, found.name);
        setSnapshot(snap);
        setRefsByName(null);
        setRefsState('unscanned');
        setSelectedFullNames(new Set());
        setActiveFullName(snap.names[0]?.fullName ?? null);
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

  const runLiveScan = useCallback(async (): Promise<Record<string, LiveReferenceItem[]> | null> => {
    if (!snapshot) return null;
    setScanningRefs(true);
    try {
      const res = await liveScanReferences(snapshot.workbook.hostProgId, snapshot.workbook.name);
      setRefsByName(res.referencesByName);
      setRefsState('fresh');
      onToast(fmt(t.liveScanRefsDone, { cells: res.scannedFormulaCells }), 'success');
      return res.referencesByName;
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
      return null;
    } finally {
      setScanningRefs(false);
    }
  }, [snapshot, onToast, t.liveScanRefsDone]);

  const handleScanRefs = async () => {
    await runLiveScan();
  };

  const enrichedRows: EnrichedLiveRow[] = useMemo(() => {
    if (!snapshot) return [];
    const nameCounts = new Map<string, number>();
    for (const n of snapshot.names) {
      const k = n.shortName.toLowerCase();
      nameCounts.set(k, (nameCounts.get(k) ?? 0) + 1);
    }

    return snapshot.names.map((item) => {
      const references = refsByName ? (refsByName[item.fullName] ?? []) : null;
      const hasDynamicRef = references !== null && references.some((r) => r.sourceType === 'indirect');
      const categories: DiagnosticCategory[] = [];
      if (item.isBuiltIn) categories.push('builtin');
      if (extractErrorTokens(item.refersTo).length > 0) categories.push('error');
      if (extractExternalRefs(item.refersTo).rawRefs.length > 0) categories.push('external');
      if (item.hidden) categories.push('hidden');
      if (hasDynamicRef) categories.push('dynamicRef');
      if (!item.isBuiltIn && references !== null && references.length === 0) {
        categories.push('unused');
      }
      if (!item.isBuiltIn && (nameCounts.get(item.shortName.toLowerCase()) ?? 0) > 1) {
        categories.push('conflict');
      }
      return {
        item,
        categories,
        scopeLabel: item.scopeSheet ?? t.scopeWorkbook,
        references,
      };
    });
  }, [snapshot, refsByName, t.scopeWorkbook]);

  const filterCounts = useMemo(() => {
    const counts: Record<LiveFilterKey, number> = {
      all: enrichedRows.length,
      error: 0,
      external: 0,
      hidden: 0,
      dynamicRef: 0,
      unused: 0,
      conflict: 0,
      builtin: 0,
    };
    for (const row of enrichedRows) {
      for (const c of row.categories) {
        if (c in counts) counts[c as LiveFilterKey]++;
      }
    }
    return counts;
  }, [enrichedRows]);

  const [sort, setSort] = useState<SortState<'name' | 'scope' | 'refs' | 'status'> | null>(null);
  const tableScrollRef = useRef<HTMLDivElement>(null);

  const filteredRows = useMemo(() => {
    let list = enrichedRows;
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
              re.test(r.item.shortName) ||
              re.test(r.item.refersTo) ||
              re.test(r.item.comment) ||
              re.test(r.scopeLabel),
          );
        } catch {
          return [];
        }
      } else {
        const lower = q.toLowerCase();
        list = list.filter(
          (r) =>
            r.item.shortName.toLowerCase().includes(lower) ||
            r.item.refersTo.toLowerCase().includes(lower) ||
            r.item.comment.toLowerCase().includes(lower) ||
            r.scopeLabel.toLowerCase().includes(lower),
        );
      }
    }
    if (sort) {
      const dir = sort.dir === 'asc' ? 1 : -1;
      list = [...list].sort((a, b) => {
        switch (sort.key) {
          case 'name':
            return a.item.shortName.localeCompare(b.item.shortName) * dir;
          case 'scope':
            return a.scopeLabel.localeCompare(b.scopeLabel) * dir;
          case 'refs':
            return ((a.references?.length ?? -1) - (b.references?.length ?? -1)) * dir;
          case 'status':
            return (a.categories.length - b.categories.length) * dir;
        }
      });
    }
    return list;
  }, [enrichedRows, filter, search, regexMode, sort]);

  const regexInvalid = useMemo(() => {
    if (!regexMode || !search.trim()) return false;
    try {
      new RegExp(search.trim(), 'i');
      return false;
    } catch {
      return true;
    }
  }, [regexMode, search]);

  const { virtualItems, paddingTop, paddingBottom } = useTableVirtualizer(
    filteredRows.length,
    tableScrollRef,
    42,
  );

  const activeRow = useMemo(
    () => enrichedRows.find((r) => r.item.fullName === activeFullName) ?? null,
    [enrichedRows, activeFullName],
  );

  // Build synthetic SheetInfo[] and DefinedNameDraft[] to reuse NameEditModal & BatchRenameModal
  const modalSheets: SheetInfo[] = useMemo(
    () =>
      (snapshot?.sheets ?? []).map((name, idx) => ({
        index: idx,
        sheetId: String(idx + 1),
        name,
        rId: '',
        path: '',
        state: 'visible',
      })),
    [snapshot],
  );

  const modalDrafts: DefinedNameDraft[] = useMemo(() => {
    if (!snapshot) return [];
    const sheetIdxByName = new Map(snapshot.sheets.map((s, i) => [s.toLowerCase(), i]));
    return snapshot.names.map((n) => ({
      id: n.fullName,
      originalName: n.shortName,
      name: n.shortName,
      refersTo: n.refersTo,
      localSheetId: n.scopeSheet ? (sheetIdxByName.get(n.scopeSheet.toLowerCase()) ?? null) : null,
      hidden: n.hidden,
      comment: n.comment,
      extraAttributes: {},
    }));
  }, [snapshot]);

  const handleGoto = async (item: LiveNameItem) => {
    if (!snapshot) return;
    try {
      await liveGotoName(snapshot.workbook.hostProgId, snapshot.workbook.name, item.fullName);
      onToast(fmt(t.liveGotoSuccess, { name: item.shortName }), 'success');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleGotoCell = async (sheetName: string, address: string) => {
    if (!snapshot) return;
    try {
      await liveGotoCell(snapshot.workbook.hostProgId, snapshot.workbook.name, sheetName, address);
      onToast(fmt(t.liveGotoCellSuccess, { sheet: sheetName, addr: address }), 'success');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleToggleVisible = async (fullNames: string[], visible: boolean) => {
    if (!snapshot || fullNames.length === 0) return;
    try {
      await liveSetNamesVisible(
        snapshot.workbook.hostProgId,
        snapshot.workbook.name,
        fullNames,
        visible,
      );
      await loadSnapshotFor(snapshot.workbook, 'keep');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const evaluateDeleteWithRefs = (
    fullNames: string[],
    freshRefs?: Record<string, LiveReferenceItem[]> | null,
  ) => {
    if (!snapshot || fullNames.length === 0) return;
    const rows = enrichedRows.filter((r) => fullNames.includes(r.item.fullName));
    const hasBuiltIn = rows.some((r) => r.item.isBuiltIn);
    const hasReferenced = rows.some((r) => {
      const refs = freshRefs ? (freshRefs[r.item.fullName] ?? []) : r.references;
      return (refs?.length ?? 0) > 0;
    });
    if (hasBuiltIn || hasReferenced) {
      setPendingDeleteNames(fullNames);
      return;
    }
    void executeDelete(fullNames);
  };

  const requestDelete = (fullNames: string[]) => {
    if (!snapshot || fullNames.length === 0) return;
    // Safety gate: never silently treat unscanned/stale references as 0 before deleting!
    if (refsState !== 'fresh') {
      setUnscannedDeleteNames(fullNames);
      return;
    }
    evaluateDeleteWithRefs(fullNames);
  };

  const handleScanBeforeDelete = async () => {
    if (!unscannedDeleteNames) return;
    const targets = unscannedDeleteNames;
    setUnscannedDeleteNames(null);
    onToast(t.liveAutoScanningNotice, 'info');
    const freshRefs = await runLiveScan();
    if (!freshRefs) return;
    evaluateDeleteWithRefs(targets, freshRefs);
  };

  const executeDelete = async (fullNames: string[], inlineBeforeDelete = false) => {
    if (!snapshot) return;
    try {
      if (inlineBeforeDelete) {
        const res = await liveInlineDeleteNames(
          snapshot.workbook.hostProgId,
          snapshot.workbook.name,
          fullNames,
        );
        setPendingDeleteNames(null);
        setUnscannedDeleteNames(null);
        setShowSmartCleanModal(false);
        const arrayNote =
          res.skippedArrayFormulas > 0
            ? fmt(t.liveSkippedArrayNotice, { n: res.skippedArrayFormulas })
            : '';
        const protNote =
          (res.skippedProtectedCells ?? 0) > 0
            ? fmt(t.liveProtectedSkippedNotice, { n: res.skippedProtectedCells ?? 0 })
            : '';
        const retained = res.retainedNames ?? [];
        const retainedNote =
          retained.length > 0
            ? fmt(t.liveInlineRetainedNotice, {
                n: retained.length,
                names: retained.slice(0, 3).join(', ') + (retained.length > 3 ? '…' : ''),
              })
            : '';
        onToast(
          `${fmt(t.liveInlineDeleteSuccess, {
            formulas: res.updatedFormulas,
            n: res.deletedCount,
          })}${arrayNote}${protNote}${retainedNote}`,
          retained.length > 0 ? 'info' : 'success',
        );
      } else {
        const deleted = await liveDeleteNames(
          snapshot.workbook.hostProgId,
          snapshot.workbook.name,
          fullNames,
        );
        setPendingDeleteNames(null);
        setUnscannedDeleteNames(null);
        setShowSmartCleanModal(false);
        onToast(fmt(t.liveDeleteSuccess, { n: deleted }), 'success');
      }
      await loadSnapshotFor(snapshot.workbook, 'stale');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleOpenAddFromSelection = async () => {
    if (!snapshot) return;
    try {
      const sel = await liveGetSelection(snapshot.workbook.hostProgId, snapshot.workbook.name);
      setEditModal({ mode: 'add', prefillRefersTo: sel?.refersTo });
    } catch {
      setEditModal({ mode: 'add' });
    }
  };

  const handleSmartClean = async () => {
    if (!snapshot) return;
    // Safety gate: ensure fresh reference counts before Smart Clean so "Protect referenced names" works!
    if (refsState !== 'fresh') {
      onToast(t.liveAutoScanningNotice, 'info');
      await runLiveScan();
    }
    setShowSmartCleanModal(true);
  };

  // Keyboard shortcuts scoped to active view
  useEffect(() => {
    if (!isActiveView || !snapshot) return;
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const inInput =
        target?.tagName === 'INPUT' ||
        target?.tagName === 'TEXTAREA' ||
        target?.tagName === 'SELECT';
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        searchInputRef.current?.focus();
        searchInputRef.current?.select();
        return;
      }
      if (e.key === 'F5') {
        e.preventDefault();
        void refreshAll();
        return;
      }
      if (
        inInput ||
        editModal ||
        showBatchRename ||
        pendingDeleteNames ||
        unscannedDeleteNames ||
        showSmartCleanModal
      ) {
        return;
      }
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        if (filteredRows.length === 0) return;
        e.preventDefault();
        const curIdx = filteredRows.findIndex((r) => r.item.fullName === activeFullName);
        const nextIdx =
          e.key === 'ArrowDown'
            ? Math.min(filteredRows.length - 1, curIdx + 1)
            : Math.max(0, curIdx <= 0 ? 0 : curIdx - 1);
        setActiveFullName(filteredRows[nextIdx].item.fullName);
      } else if (e.key === 'Enter' && activeRow) {
        e.preventDefault();
        void handleGoto(activeRow.item);
      } else if (e.key === 'Delete') {
        const targets =
          selectedFullNames.size > 0
            ? Array.from(selectedFullNames)
            : activeFullName
              ? [activeFullName]
              : [];
        if (targets.length > 0) {
          e.preventDefault();
          requestDelete(targets);
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  });

  const handleSaveInApp = async () => {
    if (!snapshot) return;
    try {
      await liveSaveWorkbook(snapshot.workbook.hostProgId, snapshot.workbook.name);
      onToast(t.liveSavedToast, 'success');
      await loadSnapshotFor(snapshot.workbook, 'keep');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const handleDeepOfflineAudit = () => {
    if (!snapshot) return;
    const full = snapshot.workbook.fullName;
    if (!full || (!full.includes('\\') && !full.includes('/'))) {
      onToast(t.liveNoDiskFileHint, 'info');
      return;
    }
    onOpenOfflinePath(full);
  };

  const handleBatchRenameApply = async (renames: Map<string, string>) => {
    if (!snapshot) return;
    let totalFormulas = 0;
    let totalSkippedArrays = 0;
    let renamedCount = 0;
    try {
      for (const [fullName, newShortName] of renames.entries()) {
        const orig = snapshot.names.find((n) => n.fullName === fullName);
        if (!orig || orig.shortName === newShortName) continue;
        const res = await liveEditName({
          hostProgId: snapshot.workbook.hostProgId,
          workbookName: snapshot.workbook.name,
          oldFullName: orig.fullName,
          newShortName,
          newRefersTo: orig.refersTo,
          newScopeSheet: orig.scopeSheet,
          hidden: orig.hidden,
          comment: orig.comment,
          syncFormulas: true,
        });
        totalFormulas += res.updatedFormulas;
        totalSkippedArrays += res.skippedArrayFormulas;
        renamedCount++;
      }
      setShowBatchRename(false);
      const extra =
        totalSkippedArrays > 0
          ? fmt(t.liveSkippedArrayNotice, { n: totalSkippedArrays })
          : '';
      onToast(
        `${fmt(t.liveEditRenamedSuccess, { name: `${renamedCount} items`, count: totalFormulas })}${extra}`,
        'success',
      );
      await loadSnapshotFor(snapshot.workbook, 'stale');
    } catch (err) {
      onToast(err instanceof Error ? err.message : String(err), 'error');
    }
  };

  const renderBadge = (cat: DiagnosticCategory) => {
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
            {t.filterDynamicRef}
          </span>
        );
    }
  };

  const getSourceLabel = (sourceType: LiveReferenceItem['sourceType']) => {
    switch (sourceType) {
      case 'cell':
        return t.sourceCell;
      case 'definedName':
        return t.sourceDefinedName;
      case 'dataValidation':
        return t.sourceDataValidation;
      case 'indirect':
        return t.sourceIndirect;
    }
  };

  const pendingDeleteStats = useMemo(() => {
    if (!pendingDeleteNames) return { builtInCount: 0, referencedCount: 0, dynamicRefCount: 0 };
    const rows = enrichedRows.filter((r) => pendingDeleteNames.includes(r.item.fullName));
    return {
      builtInCount: rows.filter((r) => r.item.isBuiltIn).length,
      referencedCount: rows.filter((r) => (r.references?.length ?? 0) > 0).length,
      dynamicRefCount: rows.filter((r) => r.categories.includes('dynamicRef')).length,
    };
  }, [pendingDeleteNames, enrichedRows]);

  if (!isTauriRuntime()) {
    return (
      <div className="h-full flex items-center justify-center p-6 bg-canvas">
        <div className="max-w-md rounded-lg border border-hairline bg-surface p-6 text-center shadow-xs">
          <div className="mx-auto h-10 w-10 rounded-lg bg-accent-soft border border-accent-border flex items-center justify-center mb-3">
            <Radio className="h-5 w-5 text-accent-text" />
          </div>
          <h3 className="text-sm font-semibold text-ink">{t.liveDesktopOnlyTitle}</h3>
          <p className="text-xs text-ink-muted mt-1.5 leading-relaxed">{t.liveDesktopOnlyDesc}</p>
        </div>
      </div>
    );
  }

  if (!snapshot) {
    return (
      <div className="h-full flex items-center justify-center p-6 bg-canvas">
        <div className="max-w-md w-full rounded-lg border border-hairline bg-surface p-6 text-center shadow-xs">
          <div className="mx-auto h-10 w-10 rounded-lg bg-accent-soft border border-accent-border flex items-center justify-center mb-3">
            <Radio className="h-5 w-5 text-accent-text" />
          </div>
          <h3 className="text-sm font-semibold text-ink">{t.liveEmptyTitle}</h3>
          <p className="text-xs text-ink-muted mt-1.5 leading-relaxed">{t.liveEmptyDesc}</p>
          <div className="mt-5 flex items-center justify-center gap-2">
            <button
              type="button"
              disabled={loading}
              onClick={() => void refreshAll()}
              className="aw-btn aw-btn-primary h-8 px-4"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${loading ? 'animate-spin' : ''}`} />
              {t.liveRefresh}
            </button>
          </div>
          <div className="mt-4 pt-3 border-t border-hairline flex items-center justify-center gap-2 text-[11px] text-ink-muted">
            <kbd className="aw-kbd">F5</kbd>
            <span>{t.liveRefresh}</span>
          </div>
        </div>
      </div>
    );
  }

  const filterTabs: Array<{ key: LiveFilterKey; label: string; dotVar?: string }> = [
    { key: 'all', label: t.filterAll },
    { key: 'error', label: t.filterError, dotVar: 'var(--status-danger-dot)' },
    { key: 'external', label: t.filterExternal, dotVar: 'var(--status-orange-dot)' },
    { key: 'hidden', label: t.filterHidden, dotVar: 'var(--status-purple-dot)' },
    ...(refsByName !== null
      ? [
          {
            key: 'dynamicRef' as const,
            label: t.filterDynamicRef,
            dotVar: 'var(--status-warn-dot)',
          },
          { key: 'unused' as const, label: t.filterUnused, dotVar: 'var(--text-faint)' },
        ]
      : []),
    { key: 'conflict', label: t.filterConflict, dotVar: 'var(--status-warn-dot)' },
    { key: 'builtin', label: t.filterBuiltin, dotVar: 'var(--status-info-dot)' },
  ];

  const toggleSelectAllVisible = () => {
    const visibleIds = filteredRows.map((r) => r.item.fullName);
    const allSelected =
      visibleIds.length > 0 && visibleIds.every((id) => selectedFullNames.has(id));
    if (allSelected) {
      setSelectedFullNames((prev) => {
        const next = new Set(prev);
        for (const id of visibleIds) next.delete(id);
        return next;
      });
    } else {
      setSelectedFullNames((prev) => {
        const next = new Set(prev);
        for (const id of visibleIds) next.add(id);
        return next;
      });
    }
  };

  return (
    <div className="flex flex-col h-full min-h-0 bg-canvas">
      {/* Compact Connected Workbook Bar */}
      <div className="shrink-0 bg-surface border-b border-hairline px-4 py-2 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2 flex-wrap min-w-0">
          <span className="inline-flex items-center gap-1.5 rounded-md bg-accent-soft border border-accent-border px-2 py-0.5 text-[11px] font-semibold text-accent-text shrink-0">
            <span className="h-1.5 w-1.5 rounded-full bg-accent animate-pulse" />
            {snapshot.workbook.hostLabel}
          </span>

          <select
            value={selectedKey}
            onChange={(e) => {
              const nextKey = e.target.value;
              setSelectedKey(nextKey);
              const target = workbooks.find((w) => makeWbKey(w) === nextKey);
              if (target) void loadSnapshotFor(target, 'reset');
            }}
            aria-label={t.liveWorkbookSelect}
            className="aw-select h-[28px] max-w-sm px-2.5 font-medium"
          >
            {workbooks.map((wb) => (
              <option key={makeWbKey(wb)} value={makeWbKey(wb)}>
                {wb.name} {wb.isActive ? `(${t.liveActiveBadge})` : ''}
              </option>
            ))}
          </select>

          {!snapshot.workbook.saved && (
            <span className="aw-badge aw-badge-warn">{t.liveUnsavedBadge}</span>
          )}
          {snapshot.workbook.readOnly && (
            <span className="aw-badge aw-badge-danger">{t.liveReadOnlyBadge}</span>
          )}

          <button
            type="button"
            disabled={loading}
            onClick={() => void refreshAll(selectedKey)}
            className="aw-btn"
          >
            <RefreshCw className={`h-3.5 w-3.5 text-ink-muted ${loading ? 'animate-spin' : ''}`} />
            {t.liveRefresh}
          </button>
        </div>

        <div className="flex items-center gap-1.5 flex-wrap">
          <button
            type="button"
            disabled={scanningRefs}
            onClick={() => void handleScanRefs()}
            className="aw-btn"
          >
            <Radar className={`h-3.5 w-3.5 text-accent-text ${scanningRefs ? 'animate-spin' : ''}`} />
            {scanningRefs ? t.liveScanningRefs : t.liveScanRefs}
          </button>

          {filterCounts.hidden > 0 && (
            <button
              type="button"
              onClick={() =>
                void handleToggleVisible(
                  enrichedRows.filter((r) => r.item.hidden).map((r) => r.item.fullName),
                  true,
                )
              }
              className="aw-btn"
            >
              <Eye className="h-3.5 w-3.5 text-ink-muted" />
              {t.unhideAll}
            </button>
          )}

          <button
            type="button"
            disabled={scanningRefs}
            onClick={() => void handleSmartClean()}
            className="aw-btn"
          >
            <Sparkles className="h-3.5 w-3.5 text-accent-text" />
            {t.smartClean}
          </button>

          <button type="button" onClick={handleDeepOfflineAudit} className="aw-btn">
            <FileSearch className="h-3.5 w-3.5 text-ink-muted" />
            {t.liveOpenOfflineAudit}
          </button>

          <button
            type="button"
            onClick={() => void handleSaveInApp()}
            className="aw-btn aw-btn-primary"
          >
            <Save className="h-3.5 w-3.5" />
            {t.liveSaveInApp}
          </button>
        </div>
      </div>

      {/* Only render dynamic stale-refs banner when stale */}
      {refsState === 'stale' && (
        <div
          className="shrink-0 border-b px-4 py-1.5 flex items-center justify-between gap-2 text-[11px]"
          style={{
            backgroundColor: 'var(--status-warn-bg)',
            borderColor: 'var(--status-warn-border)',
            color: 'var(--status-warn-text)',
          }}
        >
          <div className="flex items-center gap-1.5">
            <Info className="h-3.5 w-3.5 shrink-0" />
            <span>{t.liveRefsStaleBanner}</span>
          </div>
          <button
            type="button"
            disabled={scanningRefs}
            onClick={() => void handleScanRefs()}
            className="aw-btn h-6 text-[11px]"
          >
            <RefreshCw className={`h-3 w-3 ${scanningRefs ? 'animate-spin' : ''}`} />
            {t.liveScanRefs}
          </button>
        </div>
      )}

      {/* Compact Filters & Search Strip */}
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
              placeholder={t.searchPlaceholder}
              className={`aw-input h-[28px] w-52 pl-8 pr-11 ${
                regexInvalid ? 'aw-input-danger' : ''
              }`}
            />
            <button
              type="button"
              onClick={() => setRegexMode((v) => !v)}
              className={`absolute right-1 top-1/2 -translate-y-1/2 rounded px-1.5 py-0.5 text-[10px] font-mono font-semibold border cursor-pointer transition ${
                regexMode
                  ? 'bg-accent text-accent-fg border-accent'
                  : 'bg-subtle text-ink-muted border-hairline hover:text-ink'
              }`}
            >
              .*
            </button>
            {regexInvalid && (
              <div
                className="absolute left-0 top-full mt-1 z-20 rounded px-2 py-0.5 text-[10px] text-white shadow"
                style={{ backgroundColor: 'var(--status-danger-dot)' }}
              >
                {t.invalidRegexHint}
              </div>
            )}
          </div>

          <button
            type="button"
            onClick={() => void handleOpenAddFromSelection()}
            className="aw-btn"
          >
            <Plus className="h-3.5 w-3.5 text-accent-text" />
            {t.liveNewFromSelection}
          </button>

          <ExportMenu
            label={t.exportMenuBtn}
            items={[
              {
                label: t.exportCsv,
                onClick: async () => {
                  try {
                    const csv = exportRowsToCsv(
                      enrichedRows.map((r) => ({
                        name: r.item.shortName,
                        scopeName: r.scopeLabel,
                        refersTo: r.item.refersTo,
                        hidden: r.item.hidden,
                        isBuiltIn: r.item.isBuiltIn,
                        referenceCount: r.references?.length ?? 0,
                        categories: r.categories,
                        comment: r.item.comment,
                      })),
                    );
                    const saved = await saveTextFile(
                      csv,
                      `${snapshot.workbook.name.replace(/\.[^.]+$/, '')}_live_names.csv`,
                      'CSV',
                      'csv',
                    );
                    if (saved) onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
                  } catch (err) {
                    onToast(err instanceof Error ? err.message : String(err), 'error');
                  }
                },
              },
              {
                label: t.exportJson,
                onClick: async () => {
                  try {
                    const json = exportRowsToJson(
                      snapshot.workbook.name,
                      enrichedRows.map((r) => ({
                        name: r.item.shortName,
                        scopeName: r.scopeLabel,
                        refersTo: r.item.refersTo,
                        hidden: r.item.hidden,
                        isBuiltIn: r.item.isBuiltIn,
                        referenceCount: r.references?.length ?? 0,
                        categories: r.categories,
                        comment: r.item.comment,
                      })),
                    );
                    const saved = await saveTextFile(
                      json,
                      `${snapshot.workbook.name.replace(/\.[^.]+$/, '')}_live_names.json`,
                      'JSON',
                      'json',
                    );
                    if (saved) onToast(fmt(t.exportSavedToast, { file: saved }), 'success');
                  } catch (err) {
                    onToast(err instanceof Error ? err.message : String(err), 'error');
                  }
                },
              },
            ]}
          />
        </div>
      </div>

      {/* Bulk Bar */}
      {selectedFullNames.size > 0 && (
        <div className="shrink-0 bg-accent-soft border-b border-accent-border text-ink px-4 py-1.5 flex items-center justify-between gap-3 text-xs">
          <span className="font-semibold text-accent-text tabular-nums">
            {fmt(t.selectedCount, { n: selectedFullNames.size })}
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
              onClick={() => void handleToggleVisible(Array.from(selectedFullNames), true)}
              className="aw-btn h-7"
            >
              <Eye className="h-3.5 w-3.5 text-ink-muted" />
              {t.batchShow}
            </button>
            <button
              type="button"
              onClick={() => void handleToggleVisible(Array.from(selectedFullNames), false)}
              className="aw-btn h-7"
            >
              <EyeOff className="h-3.5 w-3.5 text-ink-muted" />
              {t.batchHide}
            </button>
            <button
              type="button"
              onClick={() => requestDelete(Array.from(selectedFullNames))}
              className="aw-btn aw-btn-danger h-7"
            >
              <Trash2 className="h-3.5 w-3.5" />
              {t.batchDelete}
            </button>
            <button
              type="button"
              onClick={() => setSelectedFullNames(new Set())}
              className="aw-btn aw-btn-ghost h-7"
            >
              {t.clearSelection}
            </button>
          </div>
        </div>
      )}

      {/* Split Pane: Left Live Table + Collapsible & Resizable Live Reference Inspector */}
      <div className="flex-1 min-h-0 flex overflow-hidden">
        <div ref={tableScrollRef} className="flex-1 min-w-0 overflow-auto bg-surface">
          <table className="w-full text-left border-collapse">
            <thead className="sticky top-0 z-10 bg-subtle border-b border-hairline text-[11px] font-semibold text-ink-muted uppercase tracking-wider">
              <tr>
                <th className="w-9 px-3 py-2">
                  <input
                    type="checkbox"
                    checked={
                      filteredRows.length > 0 &&
                      filteredRows.every((r) => selectedFullNames.has(r.item.fullName))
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
                  className="px-3 py-2 w-16 text-right"
                />
                <SortableTh
                  label={t.colStatus}
                  sortKey="status"
                  sort={sort}
                  onToggle={(k) => setSort((prev) => nextSortState(prev, k))}
                  className="px-3 py-2 w-36"
                />
                <th className="px-3 py-2 w-36 text-right">{t.colActions}</th>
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
                    const isChecked = selectedFullNames.has(row.item.fullName);
                    const isActive = row.item.fullName === activeFullName;
                    return (
                      <tr
                        key={row.item.fullName}
                        onClick={() => setActiveFullName(row.item.fullName)}
                        className={`cursor-pointer transition-colors ${
                          isActive
                            ? 'bg-active'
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
                              setSelectedFullNames((prev) => {
                                const next = new Set(prev);
                                if (next.has(row.item.fullName)) next.delete(row.item.fullName);
                                else next.add(row.item.fullName);
                                return next;
                              });
                            }}
                            className="h-3.5 w-3.5 rounded"
                          />
                        </td>
                        <td className="px-3 py-2 font-mono font-medium text-ink max-w-[190px] truncate">
                          {row.item.shortName}
                        </td>
                        <td className="px-3 py-2 text-ink-secondary truncate max-w-[110px]">
                          {row.scopeLabel}
                        </td>
                        <td className="px-3 py-2 font-mono text-[11px] text-ink-muted max-w-[260px] truncate">
                          ={row.item.refersTo}
                        </td>
                        <td className="px-3 py-2 text-right tabular-nums">
                          {row.references === null ? (
                            <span className="text-ink-faint">-</span>
                          ) : (
                            <span
                              className={`inline-flex items-center justify-center rounded-full px-2 py-0.5 text-[11px] font-medium ${
                                row.references.length > 0
                                  ? 'bg-accent-soft text-accent-text'
                                  : 'text-ink-faint'
                              }`}
                            >
                              {row.references.length}
                            </span>
                          )}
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
                              onClick={() => void handleGoto(row.item)}
                              title={t.liveGotoBtn}
                              className="aw-btn aw-btn-soft h-6 px-2 text-[11px]"
                            >
                              <Crosshair className="h-3 w-3" />
                              {t.liveGotoBtn}
                            </button>
                            <button
                              type="button"
                              onClick={() => setEditModal({ mode: 'edit', liveItem: row.item })}
                              title={t.editNameTitle}
                              className="aw-icon-btn"
                            >
                              <Edit3 className="h-3.5 w-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                void handleToggleVisible([row.item.fullName], row.item.hidden)
                              }
                              title={row.item.hidden ? t.batchShow : t.batchHide}
                              className="aw-icon-btn"
                            >
                              {row.item.hidden ? (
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
                              onClick={() => requestDelete([row.item.fullName])}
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

        {/* Collapsible & Resizable Live Reference Inspector */}
        <ResizableInspector
          open={inspectorOpen}
          onToggle={() => setInspectorOpen((v) => !v)}
          collapseTitle={t.toggleInspectorHide}
          expandTitle={t.toggleInspectorShow}
          header={
            <span className="text-xs font-semibold text-ink px-1 truncate">
              {t.inspectorTabDetails}
            </span>
          }
        >
          {!activeRow ? (
            <div className="h-full flex items-center justify-center text-center text-xs text-ink-faint px-6">
              {t.inspectorEmpty}
            </div>
          ) : (
            <>
              <div className="rounded-lg bg-surface border border-hairline p-3 space-y-2.5">
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="font-mono text-[13px] font-semibold text-ink break-all">
                      {activeRow.item.shortName}
                    </div>
                    <div className="text-[11px] text-ink-muted mt-0.5">
                      {t.colScope}:{' '}
                      <strong className="text-ink-secondary">{activeRow.scopeLabel}</strong> ·{' '}
                      {activeRow.item.hidden ? t.hiddenLabel : t.visibleLabel}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => void handleGoto(activeRow.item)}
                    className="aw-btn aw-btn-primary h-6 px-2 text-[11px] shrink-0"
                  >
                    <Crosshair className="h-3 w-3" />
                    {t.liveGotoBtn}
                  </button>
                </div>

                {activeRow.categories.length > 0 && (
                  <div className="flex flex-wrap gap-1">{activeRow.categories.map(renderBadge)}</div>
                )}

                <div>
                  <div className="flex items-center justify-between mb-1">
                    <div className="text-[11px] font-medium text-ink-muted">{t.colRefersTo}</div>
                    <CopyButton
                      text={`=${activeRow.item.refersTo}`}
                      title={t.copyText}
                      onCopied={() => onToast(t.copiedToast, 'info')}
                    />
                  </div>
                  <pre className="rounded-md bg-code text-teal-300 p-2.5 text-[11px] font-mono whitespace-pre-wrap break-all select-text">
                    ={activeRow.item.refersTo}
                  </pre>
                </div>

                {activeRow.item.comment && (
                  <div className="text-[11px] text-ink-secondary bg-subtle rounded-md px-2.5 py-1.5 border border-hairline">
                    {activeRow.item.comment}
                  </div>
                )}
              </div>

              {/* Live Reference Reverse Lookup */}
              <div className="space-y-2">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-semibold text-ink">{t.referencesTitle}</h4>
                  {activeRow.references !== null && (
                    <span className="text-[11px] text-ink-muted tabular-nums">
                      {activeRow.references.length}
                    </span>
                  )}
                </div>

                {activeRow.references === null ? (
                  <div className="rounded-lg border border-hairline bg-surface p-3.5 text-center space-y-2.5">
                    <p className="text-[11px] text-ink-muted leading-relaxed">
                      {t.liveScanRefsPrompt}
                    </p>
                    <button
                      type="button"
                      disabled={scanningRefs}
                      onClick={() => void handleScanRefs()}
                      className="aw-btn aw-btn-soft"
                    >
                      <Radar className={`h-3.5 w-3.5 ${scanningRefs ? 'animate-spin' : ''}`} />
                      {scanningRefs ? t.liveScanningRefs : t.liveScanRefs}
                    </button>
                  </div>
                ) : activeRow.references.length === 0 ? (
                  <div className="rounded-lg border border-hairline bg-surface p-3.5 text-center text-[11px] text-ink-faint">
                    {t.noReferences}
                  </div>
                ) : (
                  <div className="space-y-2">
                    {activeRow.references.map((ref, idx) => {
                      const before = ref.formula.slice(0, ref.matchStart);
                      const hit = ref.formula.slice(ref.matchStart, ref.matchEnd);
                      const after = ref.formula.slice(ref.matchEnd);
                      const canJumpCell =
                        Boolean(ref.sheetName) &&
                        (ref.sourceType === 'cell' ||
                          ref.sourceType === 'dataValidation' ||
                          (ref.sourceType === 'indirect' && /^[A-Z]+\d+$/i.test(ref.location)));
                      return (
                        <div
                          key={`${ref.sourceType}_${ref.sheetName ?? ''}_${ref.location}_${idx}`}
                          onClick={() => {
                            if (canJumpCell) {
                              void handleGotoCell(ref.sheetName!, ref.location);
                            }
                          }}
                          title={canJumpCell ? t.liveGotoCellTip : undefined}
                          className={`rounded-lg bg-surface border border-hairline p-2.5 space-y-1.5 ${
                            canJumpCell
                              ? 'cursor-pointer hover:border-accent-border hover:bg-accent-soft/40 transition'
                              : ''
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2 text-[11px]">
                            <span className="font-medium text-ink truncate inline-flex items-center gap-1">
                              {canJumpCell && (
                                <Crosshair className="h-3 w-3 text-accent-text shrink-0" />
                              )}
                              <span>
                                {ref.sheetName ? `${ref.sheetName} · ` : ''}
                                {ref.location}
                              </span>
                            </span>
                            <span className="aw-badge aw-badge-neutral shrink-0">
                              {getSourceLabel(ref.sourceType)}
                            </span>
                          </div>
                          <div className="font-mono text-[11px] text-ink-secondary bg-subtle rounded px-2 py-1 break-all">
                            <span>{before}</span>
                            <mark
                              className="rounded px-0.5 font-semibold"
                              style={{
                                backgroundColor: 'var(--status-warn-border)',
                                color: '#101828',
                              }}
                            >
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
        </ResizableInspector>
      </div>

      {/* Slim Desktop Status Bar (houses safety hint cleanly without top-toolbar bloat) */}
      <footer className="shrink-0 h-[26px] bg-subtle border-t border-hairline px-4 flex items-center justify-between gap-3 text-[11px] text-ink-muted select-none">
        <div className="flex items-center gap-1.5 min-w-0 truncate">
          <Info className="h-3 w-3 shrink-0 text-accent-text" />
          <span className="truncate">{t.liveSafetyHint}</span>
        </div>
        <div className="flex items-center gap-2 shrink-0 tabular-nums">
          <span>
            {filteredRows.length} / {enrichedRows.length}
          </span>
        </div>
      </footer>

      {/* Add / Edit Modal (supports live scope switching!) */}
      {editModal && (
        <NameEditModal
          t={t}
          mode={editModal.mode}
          initial={
            editModal.liveItem
              ? modalDrafts.find((d) => d.id === editModal.liveItem!.fullName)
              : editModal.prefillRefersTo
                ? {
                    id: '',
                    name: '',
                    refersTo: editModal.prefillRefersTo,
                    localSheetId: null,
                    hidden: false,
                    comment: '',
                    extraAttributes: {},
                  }
                : undefined
          }
          sheets={modalSheets}
          existingDrafts={modalDrafts}
          onClose={() => setEditModal(null)}
          onSubmit={async (draft) => {
            try {
              const newScopeSheet =
                draft.localSheetId !== null ? (snapshot.sheets[draft.localSheetId] ?? null) : null;
              if (editModal.mode === 'add') {
                await liveAddName({
                  hostProgId: snapshot.workbook.hostProgId,
                  workbookName: snapshot.workbook.name,
                  name: draft.name,
                  refersTo: draft.refersTo,
                  scopeSheet: newScopeSheet,
                  hidden: draft.hidden,
                  comment: draft.comment,
                });
                onToast(fmt(t.liveAddSuccess, { name: draft.name }), 'success');
              } else if (editModal.liveItem) {
                const isRenaming = draft.name !== editModal.liveItem.shortName;
                const scopeChanged = (editModal.liveItem.scopeSheet ?? null) !== newScopeSheet;
                const res = await liveEditName({
                  hostProgId: snapshot.workbook.hostProgId,
                  workbookName: snapshot.workbook.name,
                  oldFullName: editModal.liveItem.fullName,
                  newShortName: draft.name,
                  newRefersTo: draft.refersTo,
                  newScopeSheet,
                  hidden: draft.hidden,
                  comment: draft.comment,
                  syncFormulas: isRenaming || scopeChanged,
                });
                const arrayNotice =
                  res.skippedArrayFormulas > 0
                    ? fmt(t.liveSkippedArrayNotice, { n: res.skippedArrayFormulas })
                    : '';
                onToast(
                  isRenaming || scopeChanged
                    ? `${fmt(t.liveEditRenamedSuccess, {
                        name: draft.name,
                        count: res.updatedFormulas,
                      })}${arrayNotice}`
                    : fmt(t.liveEditSuccess, { name: draft.name }),
                  'success',
                );
              }
              setEditModal(null);
              await loadSnapshotFor(snapshot.workbook, 'stale');
            } catch (err) {
              onToast(err instanceof Error ? err.message : String(err), 'error');
            }
          }}
        />
      )}

      {/* Batch Rename Modal */}
      {showBatchRename && (
        <BatchRenameModal
          t={t}
          selectedDrafts={modalDrafts.filter((d) => selectedFullNames.has(d.id))}
          allDrafts={modalDrafts}
          onClose={() => setShowBatchRename(false)}
          onApply={(renames) => void handleBatchRenameApply(renames)}
        />
      )}

      {/* Unscanned/stale delete safety gate */}
      {unscannedDeleteNames && (
        <ConfirmDialog
          t={t}
          title={t.liveRefsUnscannedDeleteTitle}
          tone="danger"
          confirmLabel={t.liveSkipScanForceDelete}
          secondaryAction={{
            label: t.liveScanAndContinue,
            onClick: () => void handleScanBeforeDelete(),
          }}
          onCancel={() => setUnscannedDeleteNames(null)}
          onConfirm={() => void executeDelete(unscannedDeleteNames, false)}
        >
          <p className="leading-relaxed text-ink-secondary">{t.liveRefsUnscannedDeleteBody}</p>
        </ConfirmDialog>
      )}

      {/* High-risk delete confirmation (with Inline Replacement option!) */}
      {pendingDeleteNames && (
        <ConfirmDialog
          t={t}
          title={t.dangerDeleteTitle}
          tone="danger"
          confirmLabel={t.dangerDeleteConfirm}
          secondaryAction={
            pendingDeleteStats.referencedCount > 0 && pendingDeleteStats.builtInCount === 0
              ? {
                  label: t.inlineDeleteBtn,
                  onClick: () => void executeDelete(pendingDeleteNames, true),
                }
              : undefined
          }
          onCancel={() => setPendingDeleteNames(null)}
          onConfirm={() => void executeDelete(pendingDeleteNames, false)}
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
              {pendingDeleteStats.builtInCount === 0 && (
                <div className="text-[11px] text-accent-text bg-accent-soft border border-accent-border rounded p-2">
                  {t.inlineDeleteHint}
                </div>
              )}
            </div>
          )}
        </ConfirmDialog>
      )}

      {/* Smart Clean rules & preview modal */}
      {showSmartCleanModal && (
        <SmartCleanModal
          t={t}
          items={enrichedRows.map((r) => ({
            id: r.item.fullName,
            name: r.item.shortName,
            scopeName: r.scopeLabel,
            refersTo: r.item.refersTo,
            isBuiltIn: r.item.isBuiltIn,
            referenceCount: r.references?.length ?? 0,
            categories: r.categories,
          }))}
          onClose={() => setShowSmartCleanModal(false)}
          onApply={(ids) => void executeDelete(ids)}
        />
      )}
    </div>
  );
};
