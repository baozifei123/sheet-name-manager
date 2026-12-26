import type { ExcelNameValue } from './ooxmlValueReader';

export type ValueFormatterSpec =
  | { kind: 'raw' }
  | {
      kind: 'number';
      /** Divisor applied before rounding: 1 (元), 1000 (千元), 10000 (万元), 100000000 (亿元) */
      scale?: number;
      /** Decimal places (0–6, default 2) */
      decimals?: number;
      /** Insert ',' thousands separators (default true) */
      thousandsSep?: boolean;
      /** How to render negative values: '-1,234.56' or '(1,234.56)' */
      negativeStyle?: 'minus' | 'parens';
      prefix?: string;
      suffix?: string;
    }
  | {
      kind: 'percent';
      /** Decimal places (0–6, default 2) */
      decimals?: number;
    }
  | {
      kind: 'date';
      pattern?: 'YYYY-MM-DD' | 'YYYY年MM月DD日' | 'YYYY/MM/DD';
    };

export const DEFAULT_FORMATTER: ValueFormatterSpec = { kind: 'raw' };

export interface CrossFillMappingItem {
  bookmarkName: string;
  sourceName: string;
  sourceId?: string;
  sourceScope?: string;
  formatter: ValueFormatterSpec;
}

export interface CrossFillRecipeOptions {
  autoMatchByName: boolean;
  blockErrorValues: boolean;
  blockEmptyValues: boolean;
}

export const DEFAULT_RECIPE_OPTIONS: CrossFillRecipeOptions = {
  autoMatchByName: true,
  blockErrorValues: true,
  blockEmptyValues: true,
};

export interface CrossFillRecipe {
  schemaVersion: 1;
  name: string;
  updatedAt: string;
  options: CrossFillRecipeOptions;
  mappings: CrossFillMappingItem[];
}

export interface TargetBookmarkDescriptor {
  name: string;
  currentText: string;
  locationLabel: string;
  isTextEditable: boolean;
  isProtected?: boolean;
  structureWarning?: string | null;
}

export type CrossFillRowStatus =
  | 'ready'
  | 'unchanged'
  | 'unmatched'
  | 'blocked-error'
  | 'blocked-empty'
  | 'blocked-unavailable'
  | 'blocked-readonly';

export interface CrossFillPreviewRow {
  bookmarkName: string;
  locationLabel: string;
  currentText: string;
  isTextEditable: boolean;
  sourceName: string | null;
  sourceValue?: ExcelNameValue;
  formatter: ValueFormatterSpec;
  formattedText: string;
  status: CrossFillRowStatus;
  reason?: string;
  /** Default selection state: true for 'ready', false for blocked/unchanged/unmatched */
  defaultSelected: boolean;
}

export interface CrossFillAuditEntry {
  bookmarkName: string;
  sourceName: string;
  rawValue: string;
  formatterLabel: string;
  oldText: string;
  newText: string;
  outcome: 'applied' | 'skipped' | 'error';
  note?: string;
}

/**
 * Financial half-away-from-zero rounding that avoids IEEE-754 traps like (1.005).toFixed(2) === "1.00".
 */
export function roundFinancial(value: number, decimals: number): number {
  const d = Math.max(0, Math.min(6, Math.trunc(decimals)));
  if (!Number.isFinite(value)) return value;
  const sign = value < 0 ? -1 : 1;
  const abs = Math.abs(value);
  const shifted = Number(`${abs}e${d}`);
  const rounded = Number.isFinite(shifted)
    ? Math.round(shifted + 1e-12)
    : Math.round(abs * Math.pow(10, d));
  const result = Number(`${rounded}e-${d}`);
  return Object.is(result, 0) ? 0 : sign * result;
}

function addThousandsSeparators(intPart: string): string {
  return intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

/**
 * Convert an Excel serial date number to UTC calendar year/month/day.
 * Correctly handles the Lotus 1-2-3 / Excel 1900 leap-year bug (serial 60 = phantom 1900-02-29)
 * as well as the Mac/optional 1904 date system.
 */
export function excelSerialToYmd(
  serial: number,
  date1904 = false,
): { year: number; month: number; day: number } | null {
  if (!Number.isFinite(serial) || serial < 0 || serial > 2958465) {
    return null;
  }
  const wholeDays = Math.floor(serial);
  let utcMs: number;
  if (date1904) {
    utcMs = Date.UTC(1904, 0, 1) + wholeDays * 86_400_000;
  } else if (wholeDays === 60) {
    return { year: 1900, month: 2, day: 29 };
  } else if (wholeDays < 60) {
    utcMs = Date.UTC(1899, 11, 31) + wholeDays * 86_400_000;
  } else {
    utcMs = Date.UTC(1899, 11, 30) + wholeDays * 86_400_000;
  }
  const dt = new Date(utcMs);
  return {
    year: dt.getUTCFullYear(),
    month: dt.getUTCMonth() + 1,
    day: dt.getUTCDate(),
  };
}

function formatDateYmd(
  ymd: { year: number; month: number; day: number },
  pattern: 'YYYY-MM-DD' | 'YYYY年MM月DD日' | 'YYYY/MM/DD',
): string {
  const y = String(ymd.year).padStart(4, '0');
  const m = String(ymd.month).padStart(2, '0');
  const d = String(ymd.day).padStart(2, '0');
  switch (pattern) {
    case 'YYYY年MM月DD日':
      return `${y}年${m}月${d}日`;
    case 'YYYY/MM/DD':
      return `${y}/${m}/${d}`;
    case 'YYYY-MM-DD':
    default:
      return `${y}-${m}-${d}`;
  }
}

/**
 * Format an ExcelNameValue according to a ValueFormatterSpec.
 */
export function formatExcelValue(
  source: ExcelNameValue,
  spec: ValueFormatterSpec,
): { text: string; warning?: string } {
  if (source.kind === 'error' || source.kind === 'empty' || source.kind === 'multiCell' || source.kind === 'formulaNoCache' || source.kind === 'unresolved') {
    return { text: source.displayText || source.rawText };
  }

  if (spec.kind === 'raw') {
    return { text: source.displayText || source.rawText };
  }

  const parsedNum =
    source.kind === 'number' && typeof source.numericValue === 'number'
      ? source.numericValue
      : (() => {
          const cleaned = (source.rawText || source.displayText).replace(/,/g, '').trim();
          if (!cleaned) return Number.NaN;
          if (cleaned.endsWith('%')) {
            const p = Number(cleaned.slice(0, -1));
            return Number.isFinite(p) ? p / 100 : Number.NaN;
          }
          return Number(cleaned);
        })();

  if (spec.kind === 'number') {
    if (!Number.isFinite(parsedNum)) {
      return { text: source.displayText || source.rawText, warning: 'non-numeric source' };
    }
    const scale = spec.scale && spec.scale > 0 ? spec.scale : 1;
    const decimals = spec.decimals ?? 2;
    const scaled = roundFinancial(parsedNum / scale, decimals);
    const isNegative = scaled < 0;
    const absFixed = Math.abs(scaled).toFixed(Math.max(0, Math.min(6, Math.trunc(decimals))));
    const [intRaw, fracRaw] = absFixed.split('.');
    const intFormatted = spec.thousandsSep === false ? intRaw : addThousandsSeparators(intRaw);
    const core = fracRaw !== undefined ? `${intFormatted}.${fracRaw}` : intFormatted;
    const prefix = spec.prefix ?? '';
    const suffix = spec.suffix ?? '';
    if (isNegative) {
      if (spec.negativeStyle === 'parens') {
        return { text: `(${prefix}${core}${suffix})` };
      }
      return { text: `-${prefix}${core}${suffix}` };
    }
    return { text: `${prefix}${core}${suffix}` };
  }

  if (spec.kind === 'percent') {
    if (!Number.isFinite(parsedNum)) {
      return { text: source.displayText || source.rawText, warning: 'non-numeric source' };
    }
    const decimals = spec.decimals ?? 2;
    const pct = roundFinancial(parsedNum * 100, decimals);
    return { text: `${pct.toFixed(Math.max(0, Math.min(6, Math.trunc(decimals))))}%` };
  }

  if (spec.kind === 'date') {
    const pattern = spec.pattern ?? 'YYYY年MM月DD日';
    if (Number.isFinite(parsedNum)) {
      const ymd = excelSerialToYmd(parsedNum, Boolean(source.date1904));
      if (ymd) {
        return { text: formatDateYmd(ymd, pattern) };
      }
    }
    // Also support ISO-like text dates such as "2026-12-31" or "2026/12/31"
    const isoMatch = /^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?$/.exec(
      (source.rawText || source.displayText).trim(),
    );
    if (isoMatch) {
      return {
        text: formatDateYmd(
          {
            year: Number.parseInt(isoMatch[1], 10),
            month: Number.parseInt(isoMatch[2], 10),
            day: Number.parseInt(isoMatch[3], 10),
          },
          pattern,
        ),
      };
    }
    return { text: source.displayText || source.rawText, warning: 'non-date source' };
  }

  return { text: source.displayText || source.rawText };
}

export function describeFormatter(spec: ValueFormatterSpec, locale: 'zh' | 'en' = 'zh'): string {
  if (spec.kind === 'raw') {
    return locale === 'zh' ? '原样文本' : 'Raw';
  }
  if (spec.kind === 'percent') {
    const d = spec.decimals ?? 2;
    return locale === 'zh' ? `百分比 (${d}位)` : `Percent (${d}dp)`;
  }
  if (spec.kind === 'date') {
    return spec.pattern ?? 'YYYY年MM月DD日';
  }
  const scale = spec.scale ?? 1;
  const d = spec.decimals ?? 2;
  const unit =
    scale === 10000
      ? locale === 'zh'
        ? '万元'
        : '10k'
      : scale === 100000000
        ? locale === 'zh'
          ? '亿元'
          : '100M'
        : scale === 1000
          ? locale === 'zh'
            ? '千元'
            : '1k'
          : locale === 'zh'
            ? '原值'
            : '1x';
  return `${unit} · ${d}${locale === 'zh' ? '位小数' : 'dp'}${spec.suffix ? ` +${spec.suffix}` : ''}`;
}

export interface ManualCrossFillMapping {
  sourceName: string | null;
  sourceId?: string | null;
  sourceScope?: string;
  formatter: ValueFormatterSpec;
}

/**
 * Compute preview rows for Excel -> Word direct fill with full safety classification.
 */
export function buildCrossFillPreview(
  bookmarks: TargetBookmarkDescriptor[],
  excelValues: ExcelNameValue[],
  manualMappings: Map<string, ManualCrossFillMapping>,
  options: CrossFillRecipeOptions = DEFAULT_RECIPE_OPTIONS,
): CrossFillPreviewRow[] {
  const byId = new Map<string, ExcelNameValue>();
  const byLowerNameAndScope = new Map<string, ExcelNameValue>();
  const byLowerName = new Map<string, ExcelNameValue>();
  for (const val of excelValues) {
    byId.set(val.id.toLowerCase(), val);
    byLowerNameAndScope.set(`${val.scopeName.toLowerCase()}::${val.name.toLowerCase()}`, val);
    const key = val.name.toLowerCase();
    // Prefer Workbook-scoped name over sheet-scoped name on auto-match collision
    const existing = byLowerName.get(key);
    if (!existing || (existing.scopeName !== 'Workbook' && val.scopeName === 'Workbook')) {
      byLowerName.set(key, val);
    }
  }

  return bookmarks.map((bm) => {
    const override = manualMappings.get(bm.name);
    let sourceName: string | null = null;
    let sourceValue: ExcelNameValue | undefined;
    let formatter: ValueFormatterSpec = DEFAULT_FORMATTER;

    if (override) {
      sourceName = override.sourceName;
      formatter = override.formatter;
      if (override.sourceId) {
        sourceValue = byId.get(override.sourceId.toLowerCase());
      }
      if (!sourceValue && sourceName && override.sourceScope) {
        sourceValue = byLowerNameAndScope.get(
          `${override.sourceScope.toLowerCase()}::${sourceName.toLowerCase()}`,
        );
      }
      if (!sourceValue && sourceName) {
        sourceValue = byLowerName.get(sourceName.toLowerCase());
      }
      if (sourceValue) {
        sourceName = sourceValue.name;
      }
    } else if (options.autoMatchByName) {
      const autoHit = byLowerName.get(bm.name.toLowerCase());
      if (autoHit) {
        sourceName = autoHit.name;
        sourceValue = autoHit;
      }
    }

    if (!bm.isTextEditable) {
      return {
        bookmarkName: bm.name,
        locationLabel: bm.locationLabel,
        currentText: bm.currentText,
        isTextEditable: false,
        sourceName,
        sourceValue,
        formatter,
        formattedText: sourceValue ? formatExcelValue(sourceValue, formatter).text : '',
        status: 'blocked-readonly',
        reason:
          bm.structureWarning ??
          'Cross-structure bookmark is read-only to protect document layout',
        defaultSelected: false,
      };
    }

    if (!sourceName || !sourceValue) {
      return {
        bookmarkName: bm.name,
        locationLabel: bm.locationLabel,
        currentText: bm.currentText,
        isTextEditable: true,
        sourceName,
        formatter,
        formattedText: '',
        status: 'unmatched',
        defaultSelected: false,
      };
    }

    if (sourceValue.kind === 'multiCell' || sourceValue.kind === 'formulaNoCache' || sourceValue.kind === 'unresolved') {
      return {
        bookmarkName: bm.name,
        locationLabel: bm.locationLabel,
        currentText: bm.currentText,
        isTextEditable: true,
        sourceName: sourceValue.name,
        sourceValue,
        formatter,
        formattedText: '',
        status: 'blocked-unavailable',
        reason: sourceValue.note ?? sourceValue.kind,
        defaultSelected: false,
      };
    }

    if (sourceValue.kind === 'error') {
      return {
        bookmarkName: bm.name,
        locationLabel: bm.locationLabel,
        currentText: bm.currentText,
        isTextEditable: true,
        sourceName: sourceValue.name,
        sourceValue,
        formatter,
        formattedText: sourceValue.rawText,
        status: options.blockErrorValues ? 'blocked-error' : 'ready',
        reason: `Excel error value: ${sourceValue.rawText}`,
        defaultSelected: !options.blockErrorValues,
      };
    }

    const { text: formattedText } = formatExcelValue(sourceValue, formatter);

    if (sourceValue.kind === 'empty' || formattedText.trim().length === 0) {
      return {
        bookmarkName: bm.name,
        locationLabel: bm.locationLabel,
        currentText: bm.currentText,
        isTextEditable: true,
        sourceName: sourceValue.name,
        sourceValue,
        formatter,
        formattedText,
        status: options.blockEmptyValues ? 'blocked-empty' : 'ready',
        reason: 'Source cell value is empty',
        defaultSelected: !options.blockEmptyValues,
      };
    }

    if (formattedText === bm.currentText) {
      return {
        bookmarkName: bm.name,
        locationLabel: bm.locationLabel,
        currentText: bm.currentText,
        isTextEditable: true,
        sourceName: sourceValue.name,
        sourceValue,
        formatter,
        formattedText,
        status: 'unchanged',
        defaultSelected: false,
      };
    }

    return {
      bookmarkName: bm.name,
      locationLabel: bm.locationLabel,
      currentText: bm.currentText,
      isTextEditable: true,
      sourceName: sourceValue.name,
      sourceValue,
      formatter,
      formattedText,
      status: 'ready',
      defaultSelected: true,
    };
  });
}

/**
 * Serialize a CrossFillRecipe into pretty-printed `.snm-map.json`.
 */
export function serializeCrossFillRecipe(recipe: CrossFillRecipe): string {
  return `${JSON.stringify(recipe, null, 2)}\n`;
}

/**
 * Parse and validate a `.snm-map.json` recipe file.
 */
export function parseCrossFillRecipe(rawJson: string): CrossFillRecipe {
  const parsed = JSON.parse(rawJson) as Partial<CrossFillRecipe>;
  if (!parsed || typeof parsed !== 'object') {
    throw new Error('Invalid recipe JSON: root must be an object');
  }
  if (parsed.schemaVersion !== 1) {
    throw new Error(`Unsupported recipe schemaVersion: ${String(parsed.schemaVersion)}`);
  }
  const mappings: CrossFillMappingItem[] = [];
  if (Array.isArray(parsed.mappings)) {
    for (const m of parsed.mappings) {
      if (!m || typeof m !== 'object') continue;
      if (typeof m.bookmarkName !== 'string' || !m.bookmarkName.trim()) continue;
      if (typeof m.sourceName !== 'string' || !m.sourceName.trim()) continue;
      const fmtObj =
        m.formatter && typeof m.formatter === 'object' && typeof m.formatter.kind === 'string'
          ? (m.formatter as ValueFormatterSpec)
          : DEFAULT_FORMATTER;
      mappings.push({
        bookmarkName: m.bookmarkName.trim(),
        sourceName: m.sourceName.trim(),
        sourceId: typeof m.sourceId === 'string' && m.sourceId.trim() ? m.sourceId.trim() : undefined,
        sourceScope: typeof m.sourceScope === 'string' ? m.sourceScope : undefined,
        formatter: fmtObj,
      });
    }
  }
  return {
    schemaVersion: 1,
    name: typeof parsed.name === 'string' && parsed.name.trim() ? parsed.name.trim() : 'Untitled Recipe',
    updatedAt: typeof parsed.updatedAt === 'string' ? parsed.updatedAt : new Date().toISOString(),
    options: {
      autoMatchByName: parsed.options?.autoMatchByName ?? true,
      blockErrorValues: parsed.options?.blockErrorValues ?? true,
      blockEmptyValues: parsed.options?.blockEmptyValues ?? true,
    },
    mappings,
  };
}

function escapeCsvCell(val: string): string {
  const safe = /^[=+\-@\t\r]/.test(val) ? `'${val}` : val;
  if (/[",\r\n]/.test(safe)) {
    return `"${safe.replace(/"/g, '""')}"`;
  }
  return safe;
}

/**
 * Generate a CSV reconciliation / audit trail report after an Excel -> Word fill run.
 */
export function buildCrossFillAuditCsv(
  entries: CrossFillAuditEntry[],
  meta: { sourceWorkbook: string; targetDocument: string; channel: 'live' | 'offline' },
): string {
  const lines = [
    `# SourceWorkbook,${escapeCsvCell(meta.sourceWorkbook)},TargetDocument,${escapeCsvCell(meta.targetDocument)},Channel,${meta.channel}`,
    'BookmarkName,SourceName,RawValue,Formatter,OldText,NewText,Outcome,Note',
  ];
  for (const e of entries) {
    lines.push(
      [
        escapeCsvCell(e.bookmarkName),
        escapeCsvCell(e.sourceName),
        escapeCsvCell(e.rawValue),
        escapeCsvCell(e.formatterLabel),
        escapeCsvCell(e.oldText),
        escapeCsvCell(e.newText),
        escapeCsvCell(e.outcome),
        escapeCsvCell(e.note ?? ''),
      ].join(','),
    );
  }
  return `\uFEFF${lines.join('\r\n')}\r\n`;
}

/**
 * Generate a Markdown reconciliation / audit trail report after an Excel -> Word fill run.
 */
export function buildCrossFillAuditMarkdown(
  entries: CrossFillAuditEntry[],
  meta: { sourceWorkbook: string; targetDocument: string; channel: 'live' | 'offline' },
): string {
  const applied = entries.filter((e) => e.outcome === 'applied').length;
  const skipped = entries.filter((e) => e.outcome === 'skipped').length;
  const errors = entries.filter((e) => e.outcome === 'error').length;
  const esc = (s: string) => s.replace(/\|/g, '\\|').replace(/\r?\n/g, ' ');

  const lines = [
    '# Office·WPS 名称书签助手 — 底稿直填勾稽审计单',
    '',
    `- **生成时间**：${new Date().toISOString()}`,
    `- **执行通道**：${meta.channel === 'live' ? '实时联动（Windows COM）' : '离线双文件（OOXML）'}`,
    `- **来源工作簿**：\`${meta.sourceWorkbook}\``,
    `- **目标文档**：\`${meta.targetDocument}\``,
    `- **汇总统计**：写入成功 ${applied} 项 · 跳过 ${skipped} 项 · 异常 ${errors} 项`,
    '',
    '| Word 书签名 | 来源 Excel 名称 | 原始值 | 格式规则 | 原书签正文 | 写入新值 | 结果 | 备注 |',
    '|---|---|---|---|---|---|---|---|',
  ];

  for (const e of entries) {
    lines.push(
      `| \`${esc(e.bookmarkName)}\` | \`${esc(e.sourceName)}\` | ${esc(e.rawValue)} | ${esc(e.formatterLabel)} | ${esc(e.oldText)} | ${esc(e.newText)} | ${e.outcome} | ${esc(e.note ?? '')} |`,
    );
  }

  return `${lines.join('\n')}\n`;
}
