import React, { useEffect, useRef, useState } from 'react';
import { ChevronDown, Download } from 'lucide-react';

export interface ExportMenuItem {
  label: string;
  onClick: () => void;
  disabled?: boolean;
}

interface ExportMenuProps {
  label: string;
  items: ExportMenuItem[];
  disabled?: boolean;
}

export const ExportMenu: React.FC<ExportMenuProps> = ({ label, items, disabled = false }) => {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    document.addEventListener('mousedown', onPointerDown);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative inline-flex">
      <button
        type="button"
        disabled={disabled}
        aria-haspopup="menu"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
        className="aw-btn"
      >
        <Download className="h-3.5 w-3.5 text-ink-muted" />
        <span>{label}</span>
        <ChevronDown className="h-3 w-3 text-ink-faint" />
      </button>

      {open && (
        <div
          role="menu"
          className="aw-popover absolute right-0 top-full mt-1 z-30 min-w-[144px] py-1"
        >
          {items.map((item) => (
            <button
              key={item.label}
              type="button"
              role="menuitem"
              disabled={item.disabled}
              onClick={() => {
                setOpen(false);
                item.onClick();
              }}
              className="w-full text-left px-3 py-1.5 text-xs text-ink-secondary hover:bg-subtle hover:text-ink disabled:opacity-40 disabled:cursor-not-allowed transition-colors cursor-pointer"
            >
              {item.label}
            </button>
          ))}
        </div>
      )}
    </div>
  );
};
