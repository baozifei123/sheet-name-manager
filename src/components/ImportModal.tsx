import React, { useMemo, useState } from 'react';
import { X, Upload, CheckCircle2, AlertCircle } from 'lucide-react';
import {
  makeScopeKey,
  parseImportedNames,
  validateDefinedName,
  type DefinedNameDraft,
  type ImportedNameRow,
  type SheetInfo,
} from '../core';
import { fmt, type Translations } from '../i18n';
import { ModalShell } from './shared/ModalShell';
import { VirtualPreviewList } from './shared/VirtualTableSupport';

interface ImportModalProps {
  t: Translations;
  sheets: SheetInfo[];
  existingDrafts: DefinedNameDraft[];
  onClose: () => void;
  onImport: (rows: ImportedNameRow[], strategy: 'skip' | 'overwrite') => void;
}

export const ImportModal: React.FC<ImportModalProps> = ({
  t,
  sheets,
  existingDrafts,
  onClose,
  onImport,
}) => {
  const [strategy, setStrategy] = useState<'skip' | 'overwrite'>('skip');
  const [rows, setRows] = useState<ImportedNameRow[]>([]);
  const [fileName, setFileName] = useState('');
  const [parseError, setParseError] = useState('');

  const sheetNameToIdx = useMemo(
    () => new Map(sheets.map((s) => [s.name.toLowerCase(), s.index])),
    [sheets],
  );

  const validated = useMemo(() => {
    const existingKeys = new Set(existingDrafts.map((d) => makeScopeKey(d.name, d.localSheetId)));
    return rows.map((row) => {
      const scopeLower = row.scope.toLowerCase();
      const localSheetId =
        scopeLower === 'workbook' || scopeLower === '工作簿'
          ? null
          : (sheetNameToIdx.get(scopeLower) ?? null);
      const res = validateDefinedName(
        row.name,
        strategy === 'overwrite' ? new Set() : existingKeys,
        localSheetId,
      );
      return { row, valid: res.valid, errorCode: res.errorCode };
    });
  }, [rows, existingDrafts, sheetNameToIdx, strategy]);

  const validCount = validated.filter((v) => v.valid).length;

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    if (!f) return;
    setFileName(f.name);
    setParseError('');
    try {
      const text = await f.text();
      const format = f.name.toLowerCase().endsWith('.json') ? 'json' : 'csv';
      const parsed = parseImportedNames(text, format);
      setRows(parsed);
    } catch (err) {
      setParseError(err instanceof Error ? err.message : String(err));
      setRows([]);
    }
  };

  return (
    <ModalShell onClose={onClose} ariaLabel={t.importTitle} maxWidthClass="max-w-2xl">
      <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
          <h3 className="text-sm font-semibold text-slate-900">{t.importTitle}</h3>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <label className="inline-flex items-center gap-2 rounded-lg border border-dashed border-emerald-400 bg-emerald-50/60 px-4 py-2 text-xs font-medium text-emerald-800 cursor-pointer hover:bg-emerald-50">
              <Upload className="h-4 w-4" />
              <span>{fileName || t.importPickFile}</span>
              <input
                type="file"
                accept=".csv,.json"
                onChange={handleFileChange}
                className="hidden"
              />
            </label>

            <div className="inline-flex rounded-lg border border-slate-200 p-0.5 bg-slate-100/70">
              <button
                type="button"
                onClick={() => setStrategy('skip')}
                className={`px-3 py-1 text-xs font-medium rounded-md ${
                  strategy === 'skip' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
                }`}
              >
                {t.importStrategySkip}
              </button>
              <button
                type="button"
                onClick={() => setStrategy('overwrite')}
                className={`px-3 py-1 text-xs font-medium rounded-md ${
                  strategy === 'overwrite' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
                }`}
              >
                {t.importStrategyOverwrite}
              </button>
            </div>
          </div>

          {parseError && (
            <div className="rounded-lg bg-rose-50 border border-rose-200 px-3 py-2 text-xs text-rose-700">
              {parseError}
            </div>
          )}

          {rows.length > 0 && (
            <div>
              <div className="text-xs font-medium text-slate-700 mb-2">
                {fmt(t.importPreviewCount, { n: rows.length, valid: validCount })}
              </div>
              <VirtualPreviewList
                items={validated}
                estimateSize={48}
                maxHeightClass="max-h-64"
                className="border border-slate-200 rounded-lg"
                getKey={(item, idx) => `${item.row.name}_${idx}`}
                renderItem={(item) => (
                  <div className="flex items-center justify-between gap-3 px-3 py-2 text-xs border-b border-slate-100">
                    <div className="min-w-0 flex-1">
                      <div className="font-mono font-medium text-slate-900 truncate">
                        {item.row.name}
                      </div>
                      <div className="font-mono text-[11px] text-slate-500 truncate">
                        ={item.row.refersTo}
                      </div>
                    </div>
                    <span className="text-[11px] text-slate-500 shrink-0">{item.row.scope}</span>
                    {item.valid ? (
                      <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />
                    ) : (
                      <AlertCircle className="h-4 w-4 text-rose-500 shrink-0" />
                    )}
                  </div>
                )}
              />
            </div>
          )}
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
            disabled={validCount === 0}
            onClick={() =>
              onImport(
                validated.filter((v) => v.valid).map((v) => v.row),
                strategy,
              )
            }
            className="rounded-lg bg-emerald-600 px-4 py-1.5 text-xs font-medium text-white hover:bg-emerald-700 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            {t.importApply} ({validCount})
          </button>
        </div>
      </ModalShell>
  );
};
