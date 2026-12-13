import React, { useMemo, useState } from 'react';
import { Sparkles, X } from 'lucide-react';
import type { CleanupRule, DiagnosticCategory } from '../core';
import { fmt, type Translations } from '../i18n';
import { loadPreferences, savePreferences } from '../platform/preferences';
import { ModalShell } from './shared/ModalShell';
import { VirtualPreviewList } from './shared/VirtualTableSupport';

export interface SmartCleanItem {
  id: string;
  name: string;
  scopeName: string;
  refersTo: string;
  isBuiltIn: boolean;
  referenceCount: number;
  categories: DiagnosticCategory[];
}

interface SmartCleanModalProps {
  t: Translations;
  items: SmartCleanItem[];
  onClose: () => void;
  onApply: (idsToRemove: string[]) => void;
}

export const SmartCleanModal: React.FC<SmartCleanModalProps> = ({
  t,
  items,
  onClose,
  onApply,
}) => {
  const [rule, setRule] = useState<CleanupRule>(() => loadPreferences().sheetCleanRule);

  const updateRule = (patch: Partial<CleanupRule>) => {
    setRule((prev) => {
      const next = { ...prev, ...patch };
      savePreferences({ sheetCleanRule: next });
      return next;
    });
  };

  const matched = useMemo(() => {
    return items.filter((item) => {
      if (rule.protectBuiltIn && item.isBuiltIn) return false;
      if (rule.protectReferenced && item.referenceCount > 0) return false;
      if (rule.protectDynamicRefs && item.categories.includes('dynamicRef')) return false;
      const hitError = rule.removeErrors && item.categories.includes('error');
      const hitExt = rule.removeExternal && item.categories.includes('external');
      const hitHidden = rule.removeHidden && item.categories.includes('hidden');
      const hitUnused = rule.removeUnused && item.categories.includes('unused');
      return hitError || hitExt || hitHidden || hitUnused;
    });
  }, [items, rule]);

  return (
    <ModalShell onClose={onClose} ariaLabel={t.smartCleanModalTitle} maxWidthClass="max-w-2xl">
      <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
          <div className="flex items-center gap-2">
            <Sparkles className="h-4 w-4 text-amber-600" />
            <h3 className="text-sm font-semibold text-slate-900">{t.smartCleanModalTitle}</h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
            <div className="rounded-xl border border-slate-200 p-3 space-y-2 bg-slate-50/50">
              {(
                [
                  ['removeErrors', t.ruleErrors],
                  ['removeExternal', t.ruleExternal],
                  ['removeHidden', t.ruleHidden],
                  ['removeUnused', t.ruleUnused],
                ] as const
              ).map(([key, label]) => (
                <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={rule[key]}
                    onChange={(e) => updateRule({ [key]: e.target.checked })}
                    className="h-4 w-4 mt-0.5 rounded border-slate-300 text-emerald-600"
                  />
                  <span className="text-slate-700">{label}</span>
                </label>
              ))}
            </div>

            <div className="rounded-xl border border-emerald-200 p-3 space-y-2 bg-emerald-50/30">
              {(
                [
                  ['protectBuiltIn', t.ruleProtectBuiltin],
                  ['protectReferenced', t.ruleProtectReferenced],
                  ['protectDynamicRefs', t.ruleProtectDynamicRefs],
                ] as const
              ).map(([key, label]) => (
                <label key={key} className="flex items-start gap-2 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={rule[key]}
                    onChange={(e) => updateRule({ [key]: e.target.checked })}
                    className="h-4 w-4 mt-0.5 rounded border-slate-300 text-emerald-600"
                  />
                  <span className="text-slate-700">{label}</span>
                </label>
              ))}
            </div>
          </div>

          <div>
            <div className="text-xs font-semibold text-slate-800 mb-2">
              {fmt(t.smartCleanMatchesCount, { n: matched.length })}
            </div>
            {matched.length === 0 ? (
              <div className="rounded-lg border border-dashed border-slate-200 py-8 text-center text-xs text-slate-400">
                {t.smartCleanEmpty}
              </div>
            ) : (
              <VirtualPreviewList
                items={matched}
                estimateSize={48}
                maxHeightClass="max-h-56"
                className="border border-slate-200 rounded-lg"
                getKey={(item) => item.id}
                renderItem={(item) => (
                  <div className="flex items-center justify-between gap-3 px-3 py-2 text-xs border-b border-slate-100">
                    <div className="min-w-0 flex-1">
                      <div className="font-mono font-medium text-slate-900 truncate">
                        {item.name}
                      </div>
                      <div className="font-mono text-[11px] text-slate-500 truncate">
                        ={item.refersTo}
                      </div>
                    </div>
                    <span className="text-[11px] text-slate-500 shrink-0">{item.scopeName}</span>
                  </div>
                )}
              />
            )}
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
            disabled={matched.length === 0}
            onClick={() => onApply(matched.map((m) => m.id))}
            className="rounded-lg bg-amber-600 px-4 py-1.5 text-xs font-semibold text-white hover:bg-amber-700 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            {t.smartCleanApply} ({matched.length})
          </button>
        </div>
      </ModalShell>
  );
};
