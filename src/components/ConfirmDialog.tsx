import React from 'react';
import { AlertTriangle, ShieldCheck, X } from 'lucide-react';
import type { Translations } from '../i18n';
import { ModalShell } from './shared/ModalShell';

interface ConfirmDialogProps {
  t: Translations;
  title: string;
  tone: 'danger' | 'primary';
  confirmLabel: string;
  secondaryAction?: {
    label: string;
    onClick: () => void;
  };
  onCancel: () => void;
  onConfirm: () => void;
  children: React.ReactNode;
}

export const ConfirmDialog: React.FC<ConfirmDialogProps> = ({
  t,
  title,
  tone,
  confirmLabel,
  secondaryAction,
  onCancel,
  onConfirm,
  children,
}) => {
  return (
    <ModalShell onClose={onCancel} ariaLabel={title} maxWidthClass="max-w-md">
      <div className="flex items-center justify-between px-4 py-3 border-b border-hairline bg-subtle/60">
        <div className="flex items-center gap-2">
          {tone === 'danger' ? (
            <AlertTriangle className="h-4 w-4 shrink-0" style={{ color: 'var(--status-danger-dot)' }} />
          ) : (
            <ShieldCheck className="h-4 w-4 shrink-0 text-accent-text" />
          )}
          <h3 className="text-[13px] font-semibold text-ink">{title}</h3>
        </div>
        <button
          type="button"
          onClick={onCancel}
          aria-label={t.close}
          className="aw-icon-btn"
        >
          <X className="h-4 w-4" />
        </button>
      </div>

      <div className="p-4 text-xs text-ink-secondary space-y-3 overflow-y-auto">{children}</div>

      <div className="flex flex-wrap items-center justify-end gap-2 px-4 py-2.5 border-t border-hairline bg-subtle/60">
        <button type="button" onClick={onCancel} className="aw-btn">
          {t.cancel}
        </button>
        {secondaryAction && (
          <button type="button" onClick={secondaryAction.onClick} className="aw-btn aw-btn-primary">
            {secondaryAction.label}
          </button>
        )}
        <button
          type="button"
          onClick={onConfirm}
          className={`aw-btn ${tone === 'danger' ? 'aw-btn-danger-solid' : 'aw-btn-primary'}`}
        >
          {confirmLabel}
        </button>
      </div>
    </ModalShell>
  );
};
