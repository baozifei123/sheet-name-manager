import React, { useCallback, useEffect, useRef, useState } from 'react';
import { PanelRightClose, PanelRightOpen } from 'lucide-react';

interface ResizableInspectorProps {
  open: boolean;
  onToggle: () => void;
  defaultWidth?: number;
  minWidth?: number;
  maxWidth?: number;
  storageKey?: string;
  header?: React.ReactNode;
  footer?: React.ReactNode;
  collapseTitle: string;
  expandTitle: string;
  children: React.ReactNode;
}

export const ResizableInspector: React.FC<ResizableInspectorProps> = ({
  open,
  onToggle,
  defaultWidth = 340,
  minWidth = 280,
  maxWidth = 480,
  storageKey = 'snm_inspector_width',
  header,
  footer,
  collapseTitle,
  expandTitle,
  children,
}) => {
  const [width, setWidth] = useState<number>(() => {
    try {
      const raw = window.localStorage.getItem(storageKey);
      if (raw) {
        const parsed = Number.parseInt(raw, 10);
        if (Number.isFinite(parsed) && parsed >= minWidth && parsed <= maxWidth) {
          return parsed;
        }
      }
    } catch {
      // Ignore storage access errors
    }
    return defaultWidth;
  });

  const [dragging, setDragging] = useState(false);
  const startXRef = useRef(0);
  const startWidthRef = useRef(defaultWidth);

  const handleMouseDown = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      startXRef.current = e.clientX;
      startWidthRef.current = width;
      setDragging(true);
    },
    [width],
  );

  useEffect(() => {
    if (!dragging) return;
    const prevCursor = document.body.style.cursor;
    const prevSelect = document.body.style.userSelect;
    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';

    const onMove = (e: MouseEvent) => {
      const delta = startXRef.current - e.clientX;
      const next = Math.max(minWidth, Math.min(maxWidth, startWidthRef.current + delta));
      setWidth(next);
    };

    const onUp = () => {
      setDragging(false);
      try {
        window.localStorage.setItem(storageKey, String(width));
      } catch {
        // Ignore storage write errors
      }
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      document.body.style.cursor = prevCursor;
      document.body.style.userSelect = prevSelect;
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [dragging, minWidth, maxWidth, storageKey, width]);

  useEffect(() => {
    if (!dragging) {
      try {
        window.localStorage.setItem(storageKey, String(width));
      } catch {
        // Ignore storage write errors
      }
    }
  }, [dragging, storageKey, width]);

  if (!open) {
    return (
      <div className="shrink-0 w-8 border-l border-hairline bg-subtle/60 flex flex-col items-center pt-2 select-none">
        <button
          type="button"
          onClick={onToggle}
          title={expandTitle}
          aria-label={expandTitle}
          className="aw-icon-btn"
        >
          <PanelRightOpen className="h-4 w-4" />
        </button>
      </div>
    );
  }

  return (
    <aside
      style={{ width, maxWidth: 'min(40vw, 480px)' }}
      className="relative shrink-0 border-l border-hairline bg-inset flex flex-col min-h-0"
    >
      {/* Left draggable resize handle */}
      <div
        role="separator"
        aria-orientation="vertical"
        aria-label="Resize inspector"
        title="Drag to resize · Double-click to reset"
        onMouseDown={handleMouseDown}
        onDoubleClick={() => setWidth(defaultWidth)}
        className={`absolute inset-y-0 -left-[3px] w-[6px] z-20 cursor-col-resize group flex justify-center`}
      >
        <div
          className={`w-[2px] h-full transition-colors ${
            dragging ? 'bg-accent' : 'bg-transparent group-hover:bg-accent/60'
          }`}
        />
      </div>

      {/* Header with optional tabs/title + collapse toggle */}
      <div className="shrink-0 flex items-center justify-between gap-2 border-b border-hairline bg-surface px-2.5 min-h-[38px]">
        <div className="flex items-center gap-1 min-w-0 flex-1">{header}</div>
        <button
          type="button"
          onClick={onToggle}
          title={collapseTitle}
          aria-label={collapseTitle}
          className="aw-icon-btn shrink-0"
        >
          <PanelRightClose className="h-3.5 w-3.5" />
        </button>
      </div>

      <div className="flex-1 min-h-0 overflow-y-auto p-3.5 space-y-3.5">{children}</div>

      {footer && (
        <div className="shrink-0 border-t border-hairline bg-surface p-3 space-y-2.5">
          {footer}
        </div>
      )}
    </aside>
  );
};
