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
      <div className="shrink-0 flex items-center justify-between gap-2 px-4 py-3 border-b border-hairline bg-subtle/60">
        <div className="flex items-center gap-2 min-w-0">
          <Upload className="h-4 w-4 text-accent-text shrink-0" />
          <h3 className="text-[13px] font-semibold text-ink truncate">{t.importTitle}</h3>
        </div>
        <button type="button" onClick={onClose} className="aw-icon-btn shrink-0" aria-label={t.close}>
          <X className="h-4 w-4" />
        </button>
      </div>

      <div className="flex-1 min-h-0 p-4 space-y-4 overflow-y-auto">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <label className="aw-btn aw-btn-soft h-8 px-3.5 cursor-pointer">
            <Upload className="h-3.5 w-3.5" />
            <span>{fileName || t.importPickFile}</span>
            <input
              type="file"
              accept=".csv,.json"
              onChange={handleFileChange}
              className="hidden"
            />
          </label>

          <div className="inline-flex rounded-lg border border-hairline p-0.5 bg-subtle">
            <button
              type="button"
              onClick={() => setStrategy('skip')}
              className={`px-3 py-1 text-xs font-medium rounded-md cursor-pointer transition ${
                strategy === 'skip'
                  ? 'bg-surface text-ink shadow-2xs border border-hairline'
                  : 'text-ink-muted hover:text-ink border border-transparent'
              }`}
            >
              {t.importStrategySkip}
            </button>
            <button
              type="button"
              onClick={() => setStrategy('overwrite')}
              className={`px-3 py-1 text-xs font-medium rounded-md cursor-pointer transition ${
                strategy === 'overwrite'
                  ? 'bg-surface text-ink shadow-2xs border border-hairline'
                  : 'text-ink-muted hover:text-ink border border-transparent'
              }`}
            >
              {t.importStrategyOverwrite}
            </button>
          </div>
        </div>

        {parseError && (
          <div
            className="rounded-lg border px-3 py-2 text-xs"
            style={{
              backgroundColor: 'var(--status-danger-bg)',
              borderColor: 'var(--status-danger-border)',
              color: 'var(--status-danger-text)',
            }}
          >
            {parseError}
          </div>
        )}

        {rows.length > 0 && (
          <div>
            <div className="text-xs font-medium text-ink-secondary mb-2">
              {fmt(t.importPreviewCount, { n: rows.length, valid: validCount })}
            </div>
            <VirtualPreviewList
              items={validated}
              estimateSize={48}
              maxHeightClass="max-h-64"
              className="border border-hairline rounded-lg bg-surface"
              getKey={(item, idx) => `${item.row.name}_${idx}`}
              renderItem={(item, idx) => (
                <div
                  className={`flex items-center justify-between gap-3 px-3 py-2 text-xs ${
                    idx < validated.length - 1 ? 'border-b border-border-subtle' : ''
                  }`}
                >
                  <div className="min-w-0 flex-1">
                    <div className="font-mono font-medium text-ink truncate" title={item.row.name}>
                      {item.row.name}
                    </div>
                    <div
                      className="font-mono text-[11px] text-ink-muted truncate"
                      title={`=${item.row.refersTo}`}
                    >
                      ={item.row.refersTo}
                    </div>
                  </div>
                  <span
                    className="aw-badge aw-badge-neutral shrink-0 max-w-[120px] truncate"
                    title={item.row.scope}
                  >
                    {item.row.scope}
                  </span>
                  {item.valid ? (
                    <CheckCircle2
                      className="h-4 w-4 shrink-0"
                      style={{ color: 'var(--status-ok-dot)' }}
                    />
                  ) : (
                    <AlertCircle
                      className="h-4 w-4 shrink-0"
                      style={{ color: 'var(--status-danger-dot)' }}
                    />
                  )}
                </div>
              )}
            />
          </div>
        )}
      </div>

      <div className="flex items-center justify-end gap-2 px-4 py-2.5 border-t border-hairline bg-subtle/60">
        <button type="button" onClick={onClose} className="aw-btn">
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
          className="aw-btn aw-btn-primary"
        >
          {t.importApply} ({validCount})
        </button>
      </div>
      </ModalShell>
  );
};
