import React, { useMemo, useState } from 'react';
import { X, AlertCircle, Info } from 'lucide-react';
import {
  makeScopeKey,
  validateDefinedName,
  type DefinedNameDraft,
  type SheetInfo,
} from '../core';
import type { Translations } from '../i18n';

interface NameEditModalProps {
  t: Translations;
  mode: 'add' | 'edit';
  initial?: DefinedNameDraft;
  sheets: SheetInfo[];
  existingDrafts: DefinedNameDraft[];
  onClose: () => void;
  onSubmit: (draft: DefinedNameDraft) => void;
}

export const NameEditModal: React.FC<NameEditModalProps> = ({
  t,
  mode,
  initial,
  sheets,
  existingDrafts,
  onClose,
  onSubmit,
}) => {
  const [name, setName] = useState(initial?.name ?? '');
  const [localSheetId, setLocalSheetId] = useState<number | null>(initial?.localSheetId ?? null);
  const [refersTo, setRefersTo] = useState(initial?.refersTo ?? '');
  const [comment, setComment] = useState(initial?.comment ?? '');
  const [hidden, setHidden] = useState(initial?.hidden ?? false);

  const existingKeys = useMemo(() => {
    const set = new Set<string>();
    for (const d of existingDrafts) {
      if (mode === 'edit' && initial && d.id === initial.id) continue;
      set.add(makeScopeKey(d.name, d.localSheetId));
    }
    return set;
  }, [existingDrafts, mode, initial]);

  const validation = useMemo(
    () => validateDefinedName(name, existingKeys, localSheetId),
    [name, existingKeys, localSheetId],
  );

  const errorMessage = useMemo(() => {
    if (validation.valid) return null;
    switch (validation.errorCode) {
      case 'empty':
        return t.validationEmpty;
      case 'tooLong':
        return t.validationTooLong;
      case 'invalidStart':
        return t.validationInvalidStart;
      case 'invalidChars':
        return t.validationInvalidChars;
      case 'reservedWord':
        return t.validationReservedWord;
      case 'cellAddress':
        return t.validationCellAddress;
      case 'duplicate':
        return t.validationDuplicate;
      default:
        return null;
    }
  }, [validation, t]);

  const isRenaming = mode === 'edit' && initial && name.trim() !== initial.name;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!validation.valid) return;
    const cleanedRef = refersTo.trim().startsWith('=')
      ? refersTo.trim().slice(1)
      : refersTo.trim();

    onSubmit({
      id: initial?.id ?? `new_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
      originalName: initial?.originalName,
      originalLocalSheetId: initial?.originalLocalSheetId,
      name: name.trim(),
      refersTo: cleanedRef,
      localSheetId,
      hidden,
      comment: comment.trim(),
      extraAttributes: initial?.extraAttributes ?? {},
    });
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-4">
      <div className="w-full max-w-lg rounded-xl bg-white shadow-2xl border border-slate-200 overflow-hidden">
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
          <h3 className="text-sm font-semibold text-slate-900">
            {mode === 'add' ? t.addNameTitle : t.editNameTitle}
          </h3>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-5 space-y-4">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              {t.fieldName}
            </label>
            <input
              type="text"
              value={name}
              onChange={(e) => setName(e.target.value)}
              autoFocus
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm font-mono focus:border-emerald-500 focus:outline-none focus:ring-2 focus:ring-emerald-500/20"
              placeholder="e.g. SalesTotal_2026"
            />
            {errorMessage && (
              <p className="mt-1.5 flex items-center gap-1.5 text-xs text-rose-600">
                <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                <span>{errorMessage}</span>
              </p>
            )}
            {isRenaming && validation.valid && (
              <p className="mt-1.5 flex items-start gap-1.5 rounded-md bg-amber-50 border border-amber-200 px-2.5 py-1.5 text-xs text-amber-800">
                <Info className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                <span>{t.renameSyncNotice}</span>
              </p>
            )}
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              {t.fieldScope}
            </label>
            <select
              value={localSheetId === null ? 'workbook' : String(localSheetId)}
              onChange={(e) =>
                setLocalSheetId(e.target.value === 'workbook' ? null : Number(e.target.value))
              }
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm bg-white focus:border-emerald-500 focus:outline-none focus:ring-2 focus:ring-emerald-500/20"
            >
              <option value="workbook">{t.scopeWorkbook}</option>
              {sheets.map((s) => (
                <option key={s.index} value={String(s.index)}>
                  {s.name}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              {t.fieldRefersTo}
            </label>
            <textarea
              rows={3}
              value={refersTo}
              onChange={(e) => setRefersTo(e.target.value)}
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs font-mono focus:border-emerald-500 focus:outline-none focus:ring-2 focus:ring-emerald-500/20"
              placeholder="'Sheet1'!$A$1:$D$20"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              {t.fieldComment}
            </label>
            <input
              type="text"
              value={comment}
              onChange={(e) => setComment(e.target.value)}
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none focus:ring-2 focus:ring-emerald-500/20"
            />
          </div>

          <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={hidden}
              onChange={(e) => setHidden(e.target.checked)}
              className="h-4 w-4 rounded border-slate-300 text-emerald-600 focus:ring-emerald-500"
            />
            <span>{t.fieldHidden}</span>
          </label>

          <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-200 bg-white px-4 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              {t.cancel}
            </button>
            <button
              type="submit"
              disabled={!validation.valid}
              className="rounded-lg bg-emerald-600 px-4 py-1.5 text-xs font-medium text-white hover:bg-emerald-700 disabled:opacity-40 disabled:cursor-not-allowed"
            >
              {t.save}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
