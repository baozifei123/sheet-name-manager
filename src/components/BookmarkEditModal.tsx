import React, { useMemo, useState } from 'react';
import { AlertCircle, Bookmark, Info, Lock, X } from 'lucide-react';
import { validateBookmarkName } from '../core';
import type { Translations } from '../i18n';
import { ModalShell } from './shared/ModalShell';

interface BookmarkEditModalProps {
  t: Translations;
  mode: 'add' | 'edit';
  initialName?: string;
  initialText?: string;
  isTextEditable?: boolean;
  selectionPreview?: string;
  existingLowerNames: Set<string>;
  onClose: () => void;
  onSubmit: (payload: { name: string; text: string; textChanged: boolean }) => void;
}

export const BookmarkEditModal: React.FC<BookmarkEditModalProps> = ({
  t,
  mode,
  initialName = '',
  initialText = '',
  isTextEditable = true,
  selectionPreview,
  existingLowerNames,
  onClose,
  onSubmit,
}) => {
  const [name, setName] = useState(initialName);
  const [text, setText] = useState(initialText);

  const validation = useMemo(
    () =>
      validateBookmarkName(
        name,
        existingLowerNames,
        mode === 'edit' ? initialName.toLowerCase() : undefined,
      ),
    [name, existingLowerNames, mode, initialName],
  );

  const errorMessage = useMemo(() => {
    if (validation.valid) return null;
    switch (validation.errorCode) {
      case 'empty':
        return t.validationEmpty;
      case 'tooLong':
        return t.docxValidationTooLong40;
      case 'invalidStart':
        return t.validationInvalidStart;
      case 'invalidChars':
        return t.docxValidationInvalidChars;
      case 'duplicate':
        return t.validationDuplicate;
      default:
        return null;
    }
  }, [validation, t]);

  const isRenaming = mode === 'edit' && name.trim() !== initialName;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!validation.valid) return;
    onSubmit({
      name: name.trim(),
      text,
      textChanged: mode === 'edit' && isTextEditable && text !== initialText,
    });
  };

  const trimmedLen = name.trim().length;

  return (
    <ModalShell
      onClose={onClose}
      ariaLabel={mode === 'add' ? t.liveWordAddTitle : t.docxEditTitle}
      maxWidthClass="max-w-lg"
    >
      <div className="shrink-0 flex items-center justify-between gap-2 px-4 py-3 border-b border-hairline bg-subtle/60">
        <div className="flex items-center gap-2 min-w-0">
          <Bookmark className="h-4 w-4 shrink-0" style={{ color: 'var(--doc-icon)' }} />
          <h3 className="text-[13px] font-semibold text-ink truncate">
            {mode === 'add' ? t.liveWordAddTitle : t.docxEditTitle}
          </h3>
        </div>
        <button type="button" onClick={onClose} className="aw-icon-btn shrink-0" aria-label={t.close}>
          <X className="h-4 w-4" />
        </button>
      </div>

      <form onSubmit={handleSubmit} className="flex flex-col min-h-0 flex-1">
        <div className="flex-1 min-h-0 p-4 space-y-3.5 overflow-y-auto">
          {mode === 'add' && selectionPreview !== undefined && (
            <div className="rounded-lg bg-subtle border border-hairline p-3 space-y-1">
              <div className="text-[11px] font-medium text-ink-muted">
                {t.liveWordSelectionPreview}
              </div>
              <div className="text-xs text-ink break-words max-h-24 overflow-y-auto">
                {selectionPreview || t.docxEmptyAnchor}
              </div>
            </div>
          )}

          <div>
            <div className="flex items-center justify-between gap-2 mb-1.5">
              <label className="text-xs font-medium text-ink-secondary">
                {t.docxFieldBookmarkName}
              </label>
              <span
                className="text-[11px] font-mono tabular-nums"
                style={{
                  color:
                    trimmedLen > 40 ? 'var(--status-danger-text)' : 'var(--text-faint)',
                }}
              >
                {trimmedLen}/40
              </span>
            </div>
            <input
              type="text"
              value={name}
              onChange={(e) => setName(e.target.value)}
              autoFocus
              className={`aw-input w-full px-3 py-1.5 text-[13px] font-mono ${
                errorMessage && name.length > 0 ? 'aw-input-danger' : ''
              }`}
              placeholder="e.g. ClientName_2026"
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
                <span>{t.docxRenameSyncNotice}</span>
              </p>
            )}
          </div>

          {mode === 'edit' && (
            <div>
              <label className="block text-xs font-medium text-ink-secondary mb-1.5">
                {t.docxFieldBookmarkText}
              </label>
              {isTextEditable ? (
                <>
                  <textarea
                    rows={4}
                    value={text}
                    onChange={(e) => setText(e.target.value)}
                    className="aw-input w-full px-3 py-2 text-xs leading-relaxed"
                  />
                  <p className="mt-1 text-[11px] text-ink-muted">{t.docxTextFillHint}</p>
                </>
              ) : (
                <div
                  className="rounded-lg border p-3 text-xs space-y-2"
                  style={{
                    backgroundColor: 'var(--status-warn-bg)',
                    borderColor: 'var(--status-warn-border)',
                    color: 'var(--status-warn-text)',
                  }}
                >
                  <div className="flex items-start gap-1.5 font-medium">
                    <Lock className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                    <span>{t.docxCrossStructureReadonly}</span>
                  </div>
                  <pre className="aw-code-block-doc p-2.5 whitespace-pre-wrap break-words max-h-28 overflow-auto">
                    {initialText || t.docxEmptyAnchor}
                  </pre>
                </div>
              )}
            </div>
          )}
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
