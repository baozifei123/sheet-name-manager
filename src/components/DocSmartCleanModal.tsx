import React, { useMemo, useState } from 'react';
import { Sparkles, X } from 'lucide-react';
import type { DocxCleanupRule } from '../core';
import { fmt, type Translations } from '../i18n';
import { loadPreferences, savePreferences } from '../platform/preferences';
import { ModalShell } from './shared/ModalShell';
import { VirtualPreviewList } from './shared/VirtualTableSupport';

export interface DocSmartCleanItem {
  id: string;
  name: string;
  locationLabel: string;
  previewText: string;
  isProtected: boolean;
  isJunk: boolean;
  isHidden: boolean;
  isEmpty: boolean;
  referenceCount: number;
}

interface DocSmartCleanModalProps {
  t: Translations;
  items: DocSmartCleanItem[];
  onClose: () => void;
  onApply: (idsToRemove: string[]) => void;
}

export const DocSmartCleanModal: React.FC<DocSmartCleanModalProps> = ({
  t,
  items,
  onClose,
  onApply,
}) => {
  const [rule, setRule] = useState<DocxCleanupRule>(() => loadPreferences().docCleanRule);

  const updateRule = (patch: Partial<DocxCleanupRule>) => {
    setRule((prev) => {
      const next = { ...prev, ...patch };
      savePreferences({ docCleanRule: next });
      return next;
    });
  };

  const matched = useMemo(() => {
    return items.filter((item) => {
      if (rule.protectSystemBookmarks && item.isProtected) return false;
      if (rule.protectReferenced && item.referenceCount > 0) return false;
      const hitJunk = rule.removeJunk && item.isJunk;
      const hitEmpty = rule.removeEmpty && item.isEmpty;
      const hitHidden = rule.removeHidden && item.isHidden;
      const hitUnused = rule.removeUnused && !item.isProtected && item.referenceCount === 0;
      return hitJunk || hitEmpty || hitHidden || hitUnused;
    });
  }, [items, rule]);

  return (
    <ModalShell onClose={onClose} ariaLabel={t.docxSmartCleanTitle} maxWidthClass="max-w-2xl">
      <div className="flex items-center justify-between px-4 py-3 border-b border-hairline bg-subtle/60">
        <div className="flex items-center gap-2">
          <Sparkles className="h-4 w-4 text-accent-text" />
          <h3 className="text-[13px] font-semibold text-ink">{t.docxSmartCleanTitle}</h3>
        </div>
        <button type="button" onClick={onClose} className="aw-icon-btn" aria-label={t.close}>
          <X className="h-4 w-4" />
        </button>
      </div>

      <div className="p-4 space-y-4 overflow-y-auto">
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
          <div className="rounded-lg border border-hairline p-3 space-y-2 bg-subtle/40">
            {(
              [
                ['removeJunk', t.docxRuleJunk],
                ['removeEmpty', t.docxRuleEmpty],
                ['removeHidden', t.docxRuleHidden],
                ['removeUnused', t.docxRuleUnused],
              ] as const
            ).map(([key, label]) => (
              <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={rule[key]}
                  onChange={(e) => updateRule({ [key]: e.target.checked })}
                  className="h-3.5 w-3.5 mt-0.5 rounded"
                />
                <span className="text-ink-secondary">{label}</span>
              </label>
            ))}
          </div>

          <div className="rounded-lg border border-accent-border p-3 space-y-2 bg-accent-soft/40">
            {(
              [
                ['protectSystemBookmarks', t.docxRuleProtectSystem],
                ['protectReferenced', t.ruleProtectReferenced],
              ] as const
            ).map(([key, label]) => (
              <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={rule[key]}
                  onChange={(e) => updateRule({ [key]: e.target.checked })}
                  className="h-3.5 w-3.5 mt-0.5 rounded"
                />
                <span className="text-ink-secondary">{label}</span>
              </label>
            ))}
          </div>
        </div>

        <div>
          <div className="text-xs font-semibold text-ink mb-2">
            {fmt(t.docxSmartCleanMatchesCount, { n: matched.length })}
          </div>
          {matched.length === 0 ? (
            <div className="rounded-lg border border-hairline bg-subtle/40 py-8 text-center text-xs text-ink-faint">
              {t.smartCleanEmpty}
            </div>
          ) : (
            <VirtualPreviewList
              items={matched}
              estimateSize={46}
              maxHeightClass="max-h-56"
              className="border border-hairline rounded-lg bg-surface"
              getKey={(item) => item.id}
              renderItem={(item) => (
                <div className="flex items-center justify-between gap-3 px-3 py-2 text-xs border-b border-border-subtle">
                  <div className="min-w-0 flex-1">
                    <div className="font-mono font-medium text-ink truncate select-text">
                      {item.name}
                    </div>
                    <div className="text-[11px] text-ink-muted truncate select-text">
                      {item.previewText || t.docxEmptyAnchor}
                    </div>
                  </div>
                  <span className="text-[11px] text-ink-muted shrink-0">{item.locationLabel}</span>
                </div>
              )}
            />
          )}
        </div>
      </div>

      <div className="flex items-center justify-end gap-2 px-4 py-2.5 border-t border-hairline bg-subtle/60">
        <button type="button" onClick={onClose} className="aw-btn">
          {t.cancel}
        </button>
        <button
          type="button"
          disabled={matched.length === 0}
          onClick={() => onApply(matched.map((m) => m.id))}
          className="aw-btn aw-btn-primary"
        >
          {t.smartCleanApply} ({matched.length})
        </button>
      </div>
    </ModalShell>
  );
};
