import React, { useMemo, useState } from 'react';
import { X, ArrowRight, AlertTriangle } from 'lucide-react';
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

  const previewRows = useMemo(() => {
    const selectedIds = new Set(selectedDrafts.map((d) => d.id));
    const fixedKeys = new Set(
      allDrafts
        .filter((d) => !selectedIds.has(d.id))
        .map((d) => makeScopeKey(d.name, d.localSheetId)),
    );

    let regex: RegExp | null = null;
    let regexError = false;
    if (mode === 'replace' && useRegex && findText) {
      try {
        regex = new RegExp(findText, 'g');
      } catch {
        regexError = true;
      }
    }

    const plannedKeys = new Set<string>(fixedKeys);
    return selectedDrafts.map((d) => {
      let nextName = d.name;
      if (mode === 'prefix') {
        nextName = `${valueText}${d.name}`;
      } else if (mode === 'suffix') {
        nextName = `${d.name}${valueText}`;
      } else if (mode === 'replace' && findText && !regexError) {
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
        valid: validation.valid && !regexError,
      };
    });
  }, [selectedDrafts, allDrafts, mode, findText, valueText, useRegex]);

  const hasInvalid = previewRows.some((r) => !r.valid);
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
      <div className="flex items-center justify-between px-4 py-3 border-b border-hairline bg-subtle/60">
        <h3 className="text-[13px] font-semibold text-ink">
          {fmt(t.batchRenameTitle, { n: selectedDrafts.length })}
        </h3>
        <button type="button" onClick={onClose} className="aw-icon-btn" aria-label={t.close}>
          <X className="h-4 w-4" />
        </button>
      </div>

      <div className="p-4 space-y-4 overflow-y-auto">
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
              className={`px-3 py-1 text-xs font-medium rounded-md transition cursor-pointer ${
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
                className="aw-input w-full px-3 py-1.5 text-xs font-mono"
              />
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
          <label className="inline-flex items-center gap-2 text-xs text-ink-secondary cursor-pointer">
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
          <div className="text-xs font-medium text-ink-secondary mb-2">{t.batchRenamePreview}</div>
          <VirtualPreviewList
            items={previewRows}
            estimateSize={36}
            maxHeightClass="max-h-60"
            className="border border-hairline rounded-lg bg-surface"
            getKey={(row) => row.id}
            renderItem={(row) => (
              <div className="flex items-center justify-between gap-2 px-3 py-2 text-xs font-mono border-b border-border-subtle">
                <span className="text-ink-muted truncate">{row.oldName}</span>
                <ArrowRight className="h-3.5 w-3.5 text-ink-faint shrink-0" />
                <span
                  className="truncate font-medium"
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
                {!row.valid && (
                  <span
                    className="inline-flex items-center gap-1 text-[11px] font-sans shrink-0"
                    style={{ color: 'var(--status-danger-text)' }}
                  >
                    <AlertTriangle className="h-3 w-3" />
                    {t.batchRenameInvalid}
                  </span>
                )}
              </div>
            )}
          />
        </div>
      </div>

      <div className="flex items-center justify-end gap-2 px-4 py-2.5 border-t border-hairline bg-subtle/60">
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
