import { parseCsvRows } from '../ioFormat';
import type {
  DocxAnalysis,
  DocxBookmarkDraft,
  DocxBookmarkEntry,
  DocxCleanupRule,
  ImportedBookmarkFillRow,
} from './types';

export function selectBookmarksForCleanup(
  bookmarks: DocxBookmarkEntry[],
  rule: DocxCleanupRule,
): DocxBookmarkEntry[] {
  return bookmarks.filter((bm) => {
    if (rule.protectSystemBookmarks && bm.isProtected) return false;
    if (rule.protectReferenced && bm.references.length > 0) return false;

    const hitJunk = rule.removeJunk && bm.isJunk;
    const hitEmpty = rule.removeEmpty && bm.isEmpty;
    const hitHidden = rule.removeHidden && bm.isHidden;
    const hitUnused = rule.removeUnused && bm.categories.includes('unused');

    return hitJunk || hitEmpty || hitHidden || hitUnused;
  });
}

export function bookmarkEntriesToDrafts(entries: DocxBookmarkEntry[]): DocxBookmarkDraft[] {
  return entries.map((e) => ({
    id: e.id,
    xmlId: e.xmlId,
    partPath: e.partPath,
    originalName: e.name,
    name: e.name,
    originalText: e.fullText,
    text: e.fullText,
    isTextEditable: e.isTextEditable,
    isProtected: e.isProtected,
  }));
}

function escapeCsvField(value: string): string {
  if (/[",\r\n]/.test(value)) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

export interface ExportableBookmarkRow {
  name: string;
  partLabel: string;
  text: string;
  isTextEditable: boolean;
  isHidden: boolean;
  isProtected: boolean;
  referenceCount: number;
  categories: string[];
}

export function exportBookmarksToCsv(rowsInput: ExportableBookmarkRow[]): string {
  const header = [
    'Name',
    'Location',
    'Text',
    'Editable',
    'Hidden',
    'Protected',
    'ReferenceCount',
    'Categories',
  ];
  const rows = rowsInput.map((b) => [
    b.name,
    b.partLabel,
    b.text,
    b.isTextEditable ? 'TRUE' : 'FALSE',
    b.isHidden ? 'TRUE' : 'FALSE',
    b.isProtected ? 'TRUE' : 'FALSE',
    String(b.referenceCount),
    b.categories.join(';'),
  ]);
  const lines = [header, ...rows].map((r) => r.map(escapeCsvField).join(','));
  return String.fromCharCode(0xfeff) + lines.join('\r\n');
}

export function exportBookmarksToJson(
  fileName: string,
  rowsInput: ExportableBookmarkRow[],
  summary?: DocxAnalysis['summary'],
): string {
  return JSON.stringify(
    {
      fileName,
      exportedAt: new Date().toISOString(),
      ...(summary ? { summary } : {}),
      bookmarks: rowsInput.map((b) => ({
        name: b.name,
        location: b.partLabel,
        text: b.text,
        editable: b.isTextEditable,
        hidden: b.isHidden,
        protected: b.isProtected,
        referenceCount: b.referenceCount,
        categories: b.categories,
      })),
    },
    null,
    2,
  );
}

/**
 * Parse CSV or JSON bookmark fill table (Name + Text / NewName) for batch template filling.
 */
export function parseImportedBookmarkFills(
  content: string,
  format: 'csv' | 'json',
): ImportedBookmarkFillRow[] {
  if (format === 'json') {
    const parsed = JSON.parse(content) as unknown;
    const list: unknown[] = Array.isArray(parsed)
      ? parsed
      : typeof parsed === 'object' &&
          parsed !== null &&
          Array.isArray((parsed as { bookmarks?: unknown[] }).bookmarks)
        ? (parsed as { bookmarks: unknown[] }).bookmarks
        : [];

    return list
      .filter((item): item is Record<string, unknown> => typeof item === 'object' && item !== null)
      .map((item) => ({
        name: String(item.name ?? '').trim(),
        newName: item.newName !== undefined ? String(item.newName).trim() : undefined,
        text:
          item.text !== undefined
            ? String(item.text)
            : item.value !== undefined
              ? String(item.value)
              : undefined,
      }))
      .filter((r) => r.name.length > 0);
  }

  const rows = parseCsvRows(content);
  if (rows.length < 2) return [];
  const header = rows[0].map((h) => h.trim().toLowerCase());
  const idxName = header.findIndex((h) => h === 'name' || h === '书签名' || h === '名称');
  const idxNewName = header.findIndex((h) => h === 'newname' || h === '新书签名');
  const idxText = header.findIndex((h) => h === 'text' || h === 'value' || h === '正文' || h === '内容');

  if (idxName === -1) return [];

  return rows
    .slice(1)
    .map((cols) => ({
      name: (cols[idxName] ?? '').trim(),
      newName: idxNewName >= 0 && cols[idxNewName]?.trim() ? cols[idxNewName].trim() : undefined,
      text: idxText >= 0 ? (cols[idxText] ?? '') : undefined,
    }))
    .filter((r) => r.name.length > 0);
}
