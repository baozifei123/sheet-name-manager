import React, { useMemo, useState } from 'react';
import { X, AlertCircle, FileSpreadsheet, Info } from 'lucide-react';
import {
  makeScopeKey,
  validateDefinedName,
  type DefinedNameDraft,
  type SheetInfo,
} from '../core';
import type { Translations } from '../i18n';
import { ModalShell } from './shared/ModalShell';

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
    <ModalShell
      onClose={onClose}
      ariaLabel={mode === 'add' ? t.addNameTitle : t.editNameTitle}
      maxWidthClass="max-w-lg"
    >
      <div className="shrink-0 flex items-center justify-between gap-2 px-4 py-3 border-b border-hairline bg-subtle/60">
        <div className="flex items-center gap-2 min-w-0">
          <FileSpreadsheet className="h-4 w-4 text-accent-text shrink-0" />
          <h3 className="text-[13px] font-semibold text-ink truncate">
            {mode === 'add' ? t.addNameTitle : t.editNameTitle}
          </h3>
        </div>
        <button type="button" onClick={onClose} className="aw-icon-btn shrink-0" aria-label={t.close}>
          <X className="h-4 w-4" />
        </button>
      </div>

      <form onSubmit={handleSubmit} className="flex flex-col min-h-0 flex-1">
        <div className="flex-1 min-h-0 p-4 space-y-3.5 overflow-y-auto">
          <div>
            <label className="block text-xs font-medium text-ink-secondary mb-1.5">
              {t.fieldName}
            </label>
            <input
              type="text"
              value={name}
              onChange={(e) => setName(e.target.value)}
              autoFocus
              className={`aw-input w-full px-3 py-1.5 text-[13px] font-mono ${
                errorMessage && name.length > 0 ? 'aw-input-danger' : ''
              }`}
              placeholder="e.g. SalesTotal_2026"
            />
            {errorMessage && (
              <p
                className="mt-1.5 flex items-center gap-1.5 text-xs"
                style={{ color: 'var(--status-danger-text)' }}
              >
                <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                <span>{errorMessage}</span>
              </p>
            )}
            {isRenaming && validation.valid && (
              <p
                className="mt-1.5 flex items-start gap-1.5 rounded-md border px-2.5 py-1.5 text-xs"
                style={{
                  backgroundColor: 'var(--status-warn-bg)',
                  borderColor: 'var(--status-warn-border)',
                  color: 'var(--status-warn-text)',
                }}
              >
                <Info className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                <span>{t.renameSyncNotice}</span>
              </p>
            )}
          </div>

          <div>
            <label className="block text-xs font-medium text-ink-secondary mb-1.5">
              {t.fieldScope}
            </label>
            <select
              value={localSheetId === null ? 'workbook' : String(localSheetId)}
              onChange={(e) =>
                setLocalSheetId(e.target.value === 'workbook' ? null : Number(e.target.value))
              }
              className="aw-select w-full px-3 py-1.5 text-xs"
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
            <label className="block text-xs font-medium text-ink-secondary mb-1.5">
              {t.fieldRefersTo}
            </label>
            <textarea
              rows={3}
              value={refersTo}
              onChange={(e) => setRefersTo(e.target.value)}
              className="aw-input w-full px-3 py-2 text-xs font-mono"
              placeholder="'Sheet1'!$A$1:$D$20"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-ink-secondary mb-1.5">
              {t.fieldComment}
            </label>
            <input
              type="text"
              value={comment}
              onChange={(e) => setComment(e.target.value)}
              className="aw-input w-full px-3 py-1.5 text-xs"
            />
          </div>

          <label className="flex items-center gap-2 text-xs text-ink-secondary cursor-pointer select-none">
            <input
              type="checkbox"
              checked={hidden}
              onChange={(e) => setHidden(e.target.checked)}
              className="h-3.5 w-3.5 rounded"
            />
            <span>{t.fieldHidden}</span>
          </label>
        </div>

        <div className="shrink-0 flex items-center justify-end gap-2 px-4 py-2.5 border-t border-hairline bg-subtle/60">
          <button type="button" onClick={onClose} className="aw-btn">
            {t.cancel}
          </button>
          <button type="submit" disabled={!validation.valid} className="aw-btn aw-btn-primary">
            {t.save}
          </button>
        </div>
      </form>
    </ModalShell>
  );
};
