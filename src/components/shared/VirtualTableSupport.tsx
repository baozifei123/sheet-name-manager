import React, { useRef } from 'react';
import { useVirtualizer } from '@tanstack/react-virtual';
import { ArrowDown, ArrowUp, ArrowUpDown } from 'lucide-react';

export type SortDirection = 'asc' | 'desc';

export interface SortState<K extends string> {
  key: K;
  dir: SortDirection;
}

export function nextSortState<K extends string>(
  prev: SortState<K> | null,
  key: K,
): SortState<K> | null {
  if (!prev || prev.key !== key) return { key, dir: 'asc' };
  if (prev.dir === 'asc') return { key, dir: 'desc' };
  return null;
}

interface SortableThProps<K extends string> {
  label: string;
  sortKey: K;
  sort: SortState<K> | null;
  onToggle: (key: K) => void;
  className?: string;
  align?: 'left' | 'right' | 'center';
}

export function SortableTh<K extends string>({
  label,
  sortKey,
  sort,
  onToggle,
  className = '',
  align = 'left',
}: SortableThProps<K>) {
  const isActive = sort?.key === sortKey;
  const justify =
    align === 'right' ? 'justify-end' : align === 'center' ? 'justify-center' : 'justify-start';

  return (
    <th className={`whitespace-nowrap ${className}`}>
      <button
        type="button"
        onClick={() => onToggle(sortKey)}
        className={`inline-flex items-center gap-1 w-full whitespace-nowrap ${justify} hover:text-ink transition-colors cursor-pointer`}
      >
        <span>{label}</span>
        {isActive ? (
          sort.dir === 'asc' ? (
            <ArrowUp className="h-3 w-3 text-accent-text shrink-0" />
          ) : (
            <ArrowDown className="h-3 w-3 text-accent-text shrink-0" />
          )
        ) : (
          <ArrowUpDown className="h-3 w-3 text-ink-faint shrink-0" />
        )}
      </button>
    </th>
  );
}

export function useTableVirtualizer(
  count: number,
  scrollRef: React.RefObject<HTMLDivElement | null>,
  estimateSize = 42,
) {
  const virtualizer = useVirtualizer({
    count,
    getScrollElement: () => scrollRef.current,
    estimateSize: () => estimateSize,
    overscan: 12,
  });
  const virtualItems = virtualizer.getVirtualItems();
  const paddingTop = virtualItems.length > 0 ? virtualItems[0].start : 0;
  const paddingBottom =
    virtualItems.length > 0
      ? Math.max(0, virtualizer.getTotalSize() - virtualItems[virtualItems.length - 1].end)
      : 0;

  return {
    virtualizer,
    virtualItems,
    paddingTop,
    paddingBottom,
  };
}

interface VirtualPreviewListProps<T> {
  items: T[];
  estimateSize?: number;
  maxHeightClass?: string;
  className?: string;
  getKey: (item: T, index: number) => string;
  renderItem: (item: T, index: number) => React.ReactNode;
}

export function VirtualPreviewList<T>({
  items,
  estimateSize = 36,
  maxHeightClass = 'max-h-56',
  className = '',
  getKey,
  renderItem,
}: VirtualPreviewListProps<T>) {
  const parentRef = useRef<HTMLDivElement>(null);
  const virtualizer = useVirtualizer({
    count: items.length,
    getScrollElement: () => parentRef.current,
    estimateSize: () => estimateSize,
    overscan: 10,
  });

  return (
    <div ref={parentRef} className={`${maxHeightClass} overflow-y-auto ${className}`}>
      <div style={{ height: virtualizer.getTotalSize(), position: 'relative', width: '100%' }}>
        {virtualizer.getVirtualItems().map((vRow) => {
          const item = items[vRow.index];
          return (
            <div
              key={getKey(item, vRow.index)}
              data-index={vRow.index}
              ref={virtualizer.measureElement}
              style={{
                position: 'absolute',
                top: 0,
                left: 0,
                width: '100%',
                transform: `translateY(${vRow.start}px)`,
              }}
            >
              {renderItem(item, vRow.index)}
            </div>
          );
        })}
      </div>
    </div>
  );
}
