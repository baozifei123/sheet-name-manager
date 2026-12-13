import type {
  CleanupRule,
  DefinedNameDraft,
  DefinedNameEntry,
  ImportedNameRow,
  WorkbookAnalysis,
  WriteSummary,
} from './types';

/**
 * Determine which DefinedNameEntry items match a given CleanupRule for removal.
 */
export function selectNamesForCleanup(
  names: DefinedNameEntry[],
  rule: CleanupRule,
): DefinedNameEntry[] {
  return names.filter((n) => {
    if (rule.protectBuiltIn && n.isBuiltIn) return false;
    if (rule.protectReferenced && n.references.length > 0) return false;
    if (rule.protectDynamicRefs && n.categories.includes('dynamicRef')) return false;

    const hitError = rule.removeErrors && n.categories.includes('error');
    const hitExternal = rule.removeExternal && n.categories.includes('external');
    const hitHidden = rule.removeHidden && n.categories.includes('hidden');
    const hitUnused = rule.removeUnused && n.categories.includes('unused');

    return hitError || hitExternal || hitHidden || hitUnused;
  });
}

/**
 * Convert DefinedNameEntry[] into editable DefinedNameDraft[]
 */
export function entriesToDrafts(entries: DefinedNameEntry[]): DefinedNameDraft[] {
  return entries.map((e) => ({
    id: e.id,
    originalName: e.name,
    originalLocalSheetId: e.localSheetId,
    name: e.name,
    refersTo: e.refersTo,
    localSheetId: e.localSheetId,
    hidden: e.hidden,
    comment: e.comment,
    extraAttributes: { ...e.extraAttributes },
  }));
}

function escapeCsvField(value: string): string {
  if (/[",\r\n]/.test(value)) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

export interface ExportableNameRow {
  name: string;
  scopeName: string;
  refersTo: string;
  hidden: boolean;
  isBuiltIn: boolean;
  referenceCount: number;
  categories: string[];
  comment: string;
}

/**
 * Export edited or analyzed name rows to UTF-8 CSV (with BOM so Excel/WPS opens Chinese text cleanly).
 */
export function exportRowsToCsv(rowsInput: ExportableNameRow[]): string {
  const header = [
    'Name',
    'Scope',
    'RefersTo',
    'Hidden',
    'BuiltIn',
    'ReferenceCount',
    'Categories',
    'Comment',
  ];
  const rows = rowsInput.map((n) => [
    n.name,
    n.scopeName,
    `=${n.refersTo}`,
    n.hidden ? 'TRUE' : 'FALSE',
    n.isBuiltIn ? 'TRUE' : 'FALSE',
    String(n.referenceCount),
    n.categories.join(';'),
    n.comment,
  ]);
  const lines = [header, ...rows].map((r) => r.map(escapeCsvField).join(','));
  return String.fromCharCode(0xfeff) + lines.join('\r\n');
}

/**
 * Export defined names to UTF-8 CSV (with BOM so Excel/WPS opens Chinese text cleanly).
 */
export function exportNamesToCsv(analysis: WorkbookAnalysis): string {
  return exportRowsToCsv(
    analysis.names.map((n) => ({
      name: n.name,
      scopeName: n.scopeName,
      refersTo: n.refersTo,
      hidden: n.hidden,
      isBuiltIn: n.isBuiltIn,
      referenceCount: n.references.length,
      categories: n.categories,
      comment: n.comment,
    })),
  );
}

/**
 * Export edited or analyzed name rows to structured JSON.
 */
export function exportRowsToJson(
  fileName: string,
  rowsInput: ExportableNameRow[],
  summary?: WorkbookAnalysis['summary'],
): string {
  const payload = {
    fileName,
    exportedAt: new Date().toISOString(),
    ...(summary ? { summary } : {}),
    names: rowsInput.map((n) => ({
      name: n.name,
      scope: n.scopeName,
      refersTo: n.refersTo,
      hidden: n.hidden,
      builtIn: n.isBuiltIn,
      referenceCount: n.referenceCount,
      categories: n.categories,
      comment: n.comment,
    })),
  };
  return JSON.stringify(payload, null, 2);
}

/**
 * Export defined names to structured JSON.
 */
export function exportNamesToJson(analysis: WorkbookAnalysis): string {
  return exportRowsToJson(
    analysis.fileName,
    analysis.names.map((n) => ({
      name: n.name,
      scopeName: n.scopeName,
      refersTo: n.refersTo,
      hidden: n.hidden,
      isBuiltIn: n.isBuiltIn,
      referenceCount: n.references.length,
      categories: n.categories,
      comment: n.comment,
    })),
    analysis.summary,
  );
}

/**
 * RFC 4180 compliant CSV parser supporting quoted fields, embedded newlines, and BOM.
 */
export function parseCsvRows(input: string): string[][] {
  const text = input.startsWith(String.fromCharCode(0xfeff)) ? input.slice(1) : input;
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  let i = 0;

  while (i < text.length) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
      i++;
    } else if (ch === ',') {
      row.push(field);
      field = '';
      i++;
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i++;
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i++;
    } else {
      field += ch;
      i++;
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  return rows.filter((r) => r.some((cell) => cell.trim() !== ''));
}

/**
 * Parse imported CSV or JSON text into normalized ImportedNameRow[].
 */
export function parseImportedNames(content: string, format: 'csv' | 'json'): ImportedNameRow[] {
  if (format === 'json') {
    const parsed = JSON.parse(content) as unknown;
    const list: unknown[] = Array.isArray(parsed)
      ? parsed
      : typeof parsed === 'object' &&
          parsed !== null &&
          Array.isArray((parsed as { names?: unknown[] }).names)
        ? (parsed as { names: unknown[] }).names
        : [];

    return list
      .filter((item): item is Record<string, unknown> => typeof item === 'object' && item !== null)
      .map((item) => {
        const rawRef = String(item.refersTo ?? item.formula ?? '');
        return {
          name: String(item.name ?? '').trim(),
          refersTo: rawRef.startsWith('=') ? rawRef.slice(1) : rawRef,
          scope: String(item.scope ?? item.scopeName ?? 'Workbook').trim() || 'Workbook',
          hidden: Boolean(item.hidden),
          comment: String(item.comment ?? ''),
        };
      })
      .filter((r) => r.name.length > 0);
  }

  const rows = parseCsvRows(content);
  if (rows.length < 2) return [];
  const header = rows[0].map((h) => h.trim().toLowerCase());
  const idxName = header.findIndex((h) => h === 'name' || h === '名称');
  const idxRef = header.findIndex((h) => h === 'refersto' || h === 'formula' || h === '引用位置');
  const idxScope = header.findIndex((h) => h === 'scope' || h === 'scopename' || h === '作用域');
  const idxHidden = header.findIndex((h) => h === 'hidden' || h === '隐藏');
  const idxComment = header.findIndex((h) => h === 'comment' || h === '备注');

  if (idxName === -1 || idxRef === -1) return [];

  return rows
    .slice(1)
    .map((cols) => {
      const rawRef = (cols[idxRef] ?? '').trim();
      const hiddenStr = idxHidden >= 0 ? (cols[idxHidden] ?? '').trim().toLowerCase() : '';
      return {
        name: (cols[idxName] ?? '').trim(),
        refersTo: rawRef.startsWith('=') ? rawRef.slice(1) : rawRef,
        scope: idxScope >= 0 ? (cols[idxScope] ?? '').trim() || 'Workbook' : 'Workbook',
        hidden: hiddenStr === 'true' || hiddenStr === '1' || hiddenStr === 'yes' || hiddenStr === '是',
        comment: idxComment >= 0 ? (cols[idxComment] ?? '').trim() : '',
      };
    })
    .filter((r) => r.name.length > 0);
}

export interface BatchCleanupReportItem {
  fileName: string;
  filePath?: string;
  status: 'cleaned' | 'skipped' | 'error';
  errorMessage?: string;
  healthScoreBefore?: number;
  summary?: WriteSummary;
}

/**
 * Generate a Markdown summary report for batch cleanup runs.
 */
export function buildBatchReportMarkdown(items: BatchCleanupReportItem[]): string {
  const lines: string[] = [
    '# Office·WPS 名称书签助手 — 批量清理报告 / Batch Cleanup Report',
    '',
    `Generated: ${new Date().toISOString()}`,
    '',
    '| 文件名 / File | 状态 / Status | 清理前名称 / Before | 清理后名称 / After | 移除名称 / Removed | 清理孤立外链 / Orphan Links | 说明 / Note |',
    '|---|---:|---:|---:|---:|---:|---|',
  ];

  for (const item of items) {
    const before = item.summary ? String(item.summary.originalNameCount) : '-';
    const after = item.summary ? String(item.summary.finalNameCount) : '-';
    const removed = item.summary ? String(item.summary.removedCount) : '-';
    const extRemoved = item.summary ? String(item.summary.removedExternalLinkCount) : '-';
    const note = item.errorMessage ?? (item.status === 'skipped' ? 'No matching items' : 'OK');
    lines.push(
      `| ${item.fileName} | ${item.status} | ${before} | ${after} | ${removed} | ${extRemoved} | ${note} |`,
    );
  }

  return lines.join('\n');
}

/**
 * Generate a UTF-8 BOM CSV summary report for batch cleanup runs.
 */
export function buildBatchReportCsv(items: BatchCleanupReportItem[]): string {
  const header = [
    'FileName',
    'Status',
    'HealthScoreBefore',
    'OriginalNames',
    'FinalNames',
    'RemovedNames',
    'RemovedExternalLinks',
    'RemappedExternalLinks',
    'Note',
  ];
  const rows = items.map((item) => [
    item.fileName,
    item.status,
    item.healthScoreBefore !== undefined ? String(item.healthScoreBefore) : '',
    item.summary ? String(item.summary.originalNameCount) : '',
    item.summary ? String(item.summary.finalNameCount) : '',
    item.summary ? String(item.summary.removedCount) : '',
    item.summary ? String(item.summary.removedExternalLinkCount) : '',
    item.summary ? String(item.summary.remappedExternalLinkCount) : '',
    item.errorMessage ?? '',
  ]);
  const lines = [header, ...rows].map((r) => r.map(escapeCsvField).join(','));
  return String.fromCharCode(0xfeff) + lines.join('\r\n');
}

/**
 * Compute default safe output filename (never overwrites original silently).
 */
export function buildCleanedFileName(fileName: string): string {
  const dot = fileName.lastIndexOf('.');
  if (dot <= 0) return `${fileName}_cleaned.xlsx`;
  return `${fileName.slice(0, dot)}_cleaned${fileName.slice(dot)}`;
}
