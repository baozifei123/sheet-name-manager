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
      <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
          <h3 className="text-sm font-semibold text-slate-900">
            {fmt(t.batchRenameTitle, { n: selectedDrafts.length })}
          </h3>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto">
          <div className="inline-flex rounded-lg border border-slate-200 p-0.5 bg-slate-100/70">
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
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition ${
                  mode === m
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            {mode === 'replace' && (
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  {t.batchRenameFind}
                </label>
                <input
                  type="text"
                  value={findText}
                  onChange={(e) => setFindText(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-mono focus:border-emerald-500 focus:outline-none"
                />
              </div>
            )}
            <div className={mode === 'replace' ? '' : 'sm:col-span-2'}>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                {t.batchRenameReplaceWith}
              </label>
              <input
                type="text"
                value={valueText}
                onChange={(e) => setValueText(e.target.value)}
                className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-mono focus:border-emerald-500 focus:outline-none"
              />
            </div>
          </div>

          {mode === 'replace' && (
            <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={useRegex}
                onChange={(e) => setUseRegex(e.target.checked)}
                className="h-3.5 w-3.5 rounded border-slate-300 text-emerald-600"
              />
              <span>{t.batchRenameUseRegex}</span>
            </label>
          )}

          <div>
            <div className="text-xs font-medium text-slate-700 mb-2">{t.batchRenamePreview}</div>
            <VirtualPreviewList
              items={previewRows}
              estimateSize={36}
              maxHeightClass="max-h-60"
              className="border border-slate-200 rounded-lg"
              getKey={(row) => row.id}
              renderItem={(row) => (
                <div className="flex items-center justify-between gap-2 px-3 py-2 text-xs font-mono border-b border-slate-100">
                  <span className="text-slate-600 truncate">{row.oldName}</span>
                  <ArrowRight className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                  <span
                    className={`truncate font-medium ${
                      !row.valid
                        ? 'text-rose-600'
                        : row.changed
                          ? 'text-emerald-700'
                          : 'text-slate-400'
                    }`}
                  >
                    {row.newName}
                  </span>
                  {!row.valid && (
                    <span className="inline-flex items-center gap-1 text-[11px] font-sans text-rose-600 shrink-0">
                      <AlertTriangle className="h-3 w-3" />
                      {t.batchRenameInvalid}
                    </span>
                  )}
                </div>
              )}
            />
          </div>
        </div>

        <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-slate-200 bg-slate-50/70">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-200 bg-white px-4 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            {t.cancel}
          </button>
          <button
            type="button"
            onClick={handleApply}
            disabled={hasInvalid || changedCount === 0}
            className="rounded-lg bg-emerald-600 px-4 py-1.5 text-xs font-medium text-white hover:bg-emerald-700 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            {t.save} ({changedCount})
          </button>
        </div>
      </ModalShell>
  );
};
