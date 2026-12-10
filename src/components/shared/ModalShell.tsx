import React, { useEffect } from 'react';

interface ModalShellProps {
  onClose: () => void;
  ariaLabel?: string;
  maxWidthClass?: string;
  zIndexClass?: string;
  children: React.ReactNode;
}

/**
 * Accessible modal backdrop & container with Escape-key dismiss and click-outside dismiss.
 */
export const ModalShell: React.FC<ModalShellProps> = ({
  onClose,
  ariaLabel,
  maxWidthClass = 'max-w-lg',
  zIndexClass = 'z-50',
  children,
}) => {
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [onClose]);

  return (
    <div
      className={`fixed inset-0 ${zIndexClass} flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-4`}
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) {
          onClose();
        }
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label={ariaLabel}
        className={`w-full ${maxWidthClass} rounded-xl bg-white shadow-2xl border border-slate-200 overflow-hidden flex flex-col max-h-[88vh]`}
      >
        {children}
      </div>
    </div>
  );
};
