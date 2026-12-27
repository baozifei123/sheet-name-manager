import React, { useMemo, useState } from 'react';
import { X, ArrowRight, AlertTriangle, Wand2 } from 'lucide-react';
import {
  makeScopeKey,
  validateDefinedName,
  type DefinedNameDraft,
} from '../core';
import { fmt, type Translations } from '../i18n';
import { ModalShell } from './shared/ModalShell';
import { VirtualPreviewList } from './shared/VirtualTableSupport';

interface BatchRenameModalProps {
  t: Translations;
  selectedDrafts: DefinedNameDraft[];
  allDrafts: DefinedNameDraft[];
  onClose: () => void;
  onApply: (renames: Map<string, string>) => void;
}

type RenameMode = 'prefix' | 'suffix' | 'replace';

export const BatchRenameModal: React.FC<BatchRenameModalProps> = ({
  t,
  selectedDrafts,
  allDrafts,
  onClose,
  onApply,
}) => {
  const [mode, setMode] = useState<RenameMode>('prefix');
  const [findText, setFindText] = useState('');
  const [valueText, setValueText] = useState('');
  const [useRegex, setUseRegex] = useState(false);

  const { previewRows, regexError } = useMemo(() => {
    const selectedIds = new Set(selectedDrafts.map((d) => d.id));
    const fixedKeys = new Set(
      allDrafts
        .filter((d) => !selectedIds.has(d.id))
        .map((d) => makeScopeKey(d.name, d.localSheetId)),
    );

    let regex: RegExp | null = null;
    let hasRegexError = false;
    if (mode === 'replace' && useRegex && findText) {
      try {
        regex = new RegExp(findText, 'g');
      } catch {
        hasRegexError = true;
      }
    }

    const plannedKeys = new Set<string>(fixedKeys);
    const rows = selectedDrafts.map((d) => {
      let nextName = d.name;
      if (mode === 'prefix') {
        nextName = `${valueText}${d.name}`;
      } else if (mode === 'suffix') {
        nextName = `${d.name}${valueText}`;
      } else if (mode === 'replace' && findText && !hasRegexError) {
        nextName = regex ? d.name.replace(regex, valueText) : d.name.split(findText).join(valueText);
      }

      const validation = validateDefinedName(nextName, plannedKeys, d.localSheetId);
      if (validation.valid) {
        plannedKeys.add(makeScopeKey(nextName, d.localSheetId));
      }

      return {
        id: d.id,
        oldName: d.name,
        newName: nextName,
        changed: nextName !== d.name,
        valid: validation.valid && !hasRegexError,
      };
    });

    return { previewRows: rows, regexError: hasRegexError };
  }, [selectedDrafts, allDrafts, mode, findText, valueText, useRegex]);

  const invalidCount = previewRows.filter((r) => !r.valid).length;
  const hasInvalid = invalidCount > 0;
  const changedCount = previewRows.filter((r) => r.changed).length;

  const handleApply = () => {
    if (hasInvalid || changedCount === 0) return;
    const map = new Map<string, string>();
    for (const r of previewRows) {
      if (r.changed) map.set(r.id, r.newName);
    }
    onApply(map);
  };

  return (
    <ModalShell
      onClose={onClose}
      ariaLabel={fmt(t.batchRenameTitle, { n: selectedDrafts.length })}
      maxWidthClass="max-w-2xl"
    >
      <div className="shrink-0 flex items-center justify-between gap-2 px-4 py-3 border-b border-hairline bg-subtle/60">
        <div className="flex items-center gap-2 min-w-0">
          <Wand2 className="h-4 w-4 text-accent-text shrink-0" />
          <h3 className="text-[13px] font-semibold text-ink truncate">
            {fmt(t.batchRenameTitle, { n: selectedDrafts.length })}
          </h3>
        </div>
        <button type="button" onClick={onClose} className="aw-icon-btn shrink-0" aria-label={t.close}>
          <X className="h-4 w-4" />
        </button>
      </div>

      <div className="flex-1 min-h-0 p-4 space-y-3.5 overflow-y-auto">
        <div className="inline-flex rounded-lg border border-hairline p-0.5 bg-subtle">
          {(
            [
              ['prefix', t.batchRenameModePrefix],
              ['suffix', t.batchRenameModeSuffix],
              ['replace', t.batchRenameModeReplace],
            ] as const
          ).map(([m, label]) => (
            <button
              key={m}
              type="button"
              onClick={() => setMode(m)}
              className={`px-3 py-1 text-xs font-medium rounded-md transition cursor-pointer whitespace-nowrap ${
                mode === m
                  ? 'bg-surface text-ink shadow-2xs border border-hairline'
                  : 'text-ink-muted hover:text-ink border border-transparent'
              }`}
            >
              {label}
            </button>
          ))}
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          {mode === 'replace' && (
            <div>
              <label className="block text-xs font-medium text-ink-secondary mb-1">
                {t.batchRenameFind}
              </label>
              <input
                type="text"
                value={findText}
                onChange={(e) => setFindText(e.target.value)}
                className={`aw-input w-full px-3 py-1.5 text-xs font-mono ${
                  regexError ? 'aw-input-danger' : ''
                }`}
              />
              {regexError && (
                <p className="mt-1 text-[11px]" style={{ color: 'var(--status-danger-text)' }}>
                  {t.invalidRegexHint}
                </p>
              )}
            </div>
          )}
          <div className={mode === 'replace' ? '' : 'sm:col-span-2'}>
            <label className="block text-xs font-medium text-ink-secondary mb-1">
              {t.batchRenameReplaceWith}
            </label>
            <input
              type="text"
              value={valueText}
              onChange={(e) => setValueText(e.target.value)}
              className="aw-input w-full px-3 py-1.5 text-xs font-mono"
            />
          </div>
        </div>

        {mode === 'replace' && (
          <label className="inline-flex items-center gap-2 text-xs text-ink-secondary cursor-pointer select-none">
            <input
              type="checkbox"
              checked={useRegex}
              onChange={(e) => setUseRegex(e.target.checked)}
              className="h-3.5 w-3.5 rounded"
            />
            <span>{t.batchRenameUseRegex}</span>
          </label>
        )}

        <div>
          <div className="flex items-center justify-between gap-2 mb-2">
            <span className="text-xs font-semibold text-ink">{t.batchRenamePreview}</span>
            <div className="flex items-center gap-1.5 tabular-nums">
              {changedCount > 0 && (
                <span className="aw-badge aw-badge-ok">
                  {fmt(t.batchRenameChangedCount, { n: changedCount })}
                </span>
              )}
              {invalidCount > 0 && (
                <span className="aw-badge aw-badge-danger">
                  <AlertTriangle className="h-2.5 w-2.5" />
                  {fmt(t.batchRenameInvalidCount, { n: invalidCount })}
                </span>
              )}
            </div>
          </div>
          <VirtualPreviewList
            items={previewRows}
            estimateSize={36}
            maxHeightClass="max-h-60"
            className="border border-hairline rounded-lg bg-surface"
            getKey={(row) => row.id}
            renderItem={(row, idx) => (
              <div
                className={`grid grid-cols-[minmax(0,1fr)_auto_minmax(0,1fr)_auto] items-center gap-2.5 px-3 py-2 text-xs font-mono ${
                  idx < previewRows.length - 1 ? 'border-b border-border-subtle' : ''
                }`}
              >
                <span className="text-ink-muted truncate" title={row.oldName}>
                  {row.oldName}
                </span>
                <ArrowRight className="h-3.5 w-3.5 text-ink-faint shrink-0" />
                <span
                  className="truncate font-medium"
                  title={row.newName}
                  style={{
                    color: !row.valid
                      ? 'var(--status-danger-text)'
                      : row.changed
                        ? 'var(--status-ok-text)'
                        : 'var(--text-faint)',
                  }}
                >
                  {row.newName}
                </span>
                {!row.valid ? (
                  <span className="aw-badge aw-badge-danger font-sans shrink-0">
                    <AlertTriangle className="h-2.5 w-2.5" />
                    {t.batchRenameInvalid}
                  </span>
                ) : (
                  <span className="w-0" />
                )}
              </div>
            )}
          />
        </div>
      </div>

      <div className="shrink-0 flex items-center justify-end gap-2 px-4 py-2.5 border-t border-hairline bg-subtle/60">
        <button type="button" onClick={onClose} className="aw-btn">
          {t.cancel}
        </button>
        <button
          type="button"
          onClick={handleApply}
          disabled={hasInvalid || changedCount === 0}
          className="aw-btn aw-btn-primary"
        >
          {t.save} ({changedCount})
        </button>
      </div>
    </ModalShell>
  );
};
