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
      className={`fixed inset-0 ${zIndexClass} flex items-center justify-center p-3 sm:p-4 backdrop-blur-[1.5px]`}
      style={{ backgroundColor: 'var(--backdrop)' }}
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
        style={{ boxShadow: '0 0 0 1px var(--modal-ring), var(--shadow-modal)' }}
        className={`aw-modal-enter w-full ${maxWidthClass} rounded-xl bg-surface text-ink border border-hairline overflow-hidden flex flex-col max-h-[88vh]`}
      >
        {children}
      </div>
    </div>
  );
};
