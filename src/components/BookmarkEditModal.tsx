import React, { useMemo, useState } from 'react';
import { AlertCircle, Info, Lock, X } from 'lucide-react';
import { validateBookmarkName } from '../core';
import type { Translations } from '../i18n';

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

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-4">
      <div className="w-full max-w-lg rounded-xl bg-white shadow-2xl border border-slate-200 overflow-hidden">
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
          <h3 className="text-sm font-semibold text-slate-900">
            {mode === 'add' ? t.liveWordAddTitle : t.docxEditTitle}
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
          {mode === 'add' && selectionPreview !== undefined && (
            <div className="rounded-lg bg-slate-50 border border-slate-200 p-3 space-y-1">
              <div className="text-[11px] font-medium text-slate-500">
                {t.liveWordSelectionPreview}
              </div>
              <div className="text-xs text-slate-800 break-all">
                {selectionPreview || t.docxEmptyAnchor}
              </div>
            </div>
          )}

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              {t.docxFieldBookmarkName}
            </label>
            <input
              type="text"
              value={name}
              onChange={(e) => setName(e.target.value)}
              autoFocus
              className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm font-mono focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
              placeholder="e.g. ClientName_2026"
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
                <span>{t.docxRenameSyncNotice}</span>
              </p>
            )}
          </div>

          {mode === 'edit' && (
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                {t.docxFieldBookmarkText}
              </label>
              {isTextEditable ? (
                <>
                  <textarea
                    rows={4}
                    value={text}
                    onChange={(e) => setText(e.target.value)}
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
                  />
                  <p className="mt-1 text-[11px] text-slate-500">{t.docxTextFillHint}</p>
                </>
              ) : (
                <div className="rounded-lg border border-amber-200 bg-amber-50 p-3 text-xs text-amber-900 space-y-2">
                  <div className="flex items-start gap-1.5 font-medium">
                    <Lock className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                    <span>{t.docxCrossStructureReadonly}</span>
                  </div>
                  <pre className="rounded bg-white/80 p-2 text-[11px] text-slate-700 whitespace-pre-wrap max-h-28 overflow-auto border border-amber-200/70">
                    {initialText || t.docxEmptyAnchor}
                  </pre>
                </div>
              )}
            </div>
          )}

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
              className="rounded-lg bg-blue-600 px-4 py-1.5 text-xs font-medium text-white hover:bg-blue-700 disabled:opacity-40 disabled:cursor-not-allowed"
            >
              {t.save}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
