import { extractErrorTokens } from './formulaTokenizer';
import {
  decodeUtf8,
  findArchiveKey,
  parseWorkbookMetadata,
  unpackOoxmlArchive,
} from './ooxmlParser';
import type { SheetInfo } from './types';
import { decodeXmlEntities, findElementsByLocalName, parseAttributes } from './xml';

export type ExcelNameValueKind =
  | 'number'
  | 'string'
  | 'boolean'
  | 'error'
  | 'empty'
  | 'multiCell'
  | 'formulaNoCache'
  | 'unresolved';

export interface ExcelNameValue {
  /** Stable key: offline DefinedNameEntry.id or Live COM fullName */
  id: string;
  name: string;
  scopeName: string;
  refersTo: string;
  kind: ExcelNameValueKind;
  /** Raw numeric value when kind === 'number' (used for unit scaling, decimals, percent, serial dates) */
  numericValue?: number;
  /** Unformatted value string (or Excel error literal like #REF!) */
  rawText: string;
  /** Formatted display string (COM Range.Text in Live mode; rawText fallback offline) */
  displayText: string;
  /** Whether the workbook uses the 1904 date system */
  date1904?: boolean;
  /** Optional diagnostic note explaining why a value is unavailable or requires Live Link */
  note?: string;
}

export interface WorkbookNameValuesResult {
  fileName: string;
  date1904: boolean;
  values: ExcelNameValue[];
}

interface ParsedCellValue {
  kind: ExcelNameValueKind;
  numericValue?: number;
  rawText: string;
}

function parseSharedStrings(files: Record<string, Uint8Array>): string[] {
  const key = findArchiveKey(files, 'xl/sharedStrings.xml');
  if (!key) return [];
  const xml = decodeUtf8(files[key]);
  const sis = findElementsByLocalName(xml, 'si');
  return sis.map((si) => {
    if (si.selfClosing || !si.innerXml) return '';
    const tEls = findElementsByLocalName(si.innerXml, 't');
    return tEls.map((t) => decodeXmlEntities(t.innerXml)).join('');
  });
}

function extractSheetCellMap(
  sheetXml: string,
  neededCoords: Set<string>,
  sharedStrings: string[],
): Map<string, ParsedCellValue> {
  const result = new Map<string, ParsedCellValue>();
  if (neededCoords.size === 0) return result;

  const cellOpenRegex =
    /<!--[\s\S]*?-->|<((?:[A-Za-z_][\w.-]*:)?c)(?=[\s/>])((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
  let match: RegExpExecArray | null;
  while ((match = cellOpenRegex.exec(sheetXml)) !== null) {
    const fullTagName = match[1];
    if (!fullTagName) continue;
    const isSelfClosing = match[3] === '/';
    const attrsRaw = match[2] ?? '';

    // Fast pre-check on r="..." before full attribute parsing
    const rQuick = /\br\s*=\s*"([^"]+)"|\br\s*=\s*'([^']+)'/.exec(attrsRaw);
    const coord = (rQuick?.[1] ?? rQuick?.[2] ?? '').toUpperCase();
    if (!coord || !neededCoords.has(coord)) {
      if (!isSelfClosing) {
        const closeTag = `</${fullTagName}>`;
        const closeIdx = sheetXml.indexOf(closeTag, cellOpenRegex.lastIndex);
        if (closeIdx !== -1) {
          cellOpenRegex.lastIndex = closeIdx + closeTag.length;
        }
      }
      continue;
    }

    if (isSelfClosing) {
      result.set(coord, { kind: 'empty', rawText: '' });
      continue;
    }

    const openEnd = cellOpenRegex.lastIndex;
    const closeTag = `</${fullTagName}>`;
    const closeIdx = sheetXml.indexOf(closeTag, openEnd);
    if (closeIdx === -1) continue;
    cellOpenRegex.lastIndex = closeIdx + closeTag.length;

    const innerXml = sheetXml.slice(openEnd, closeIdx);
    const attrs = parseAttributes(attrsRaw);
    const cellType = (attrs['t'] ?? '').toLowerCase();

    const vEl = findElementsByLocalName(innerXml, 'v')[0];
    const hasFormula = innerXml.includes('<f') || innerXml.includes(':f');

    if (cellType === 'inlinestr') {
      const isEl = findElementsByLocalName(innerXml, 'is')[0];
      const text = isEl
        ? findElementsByLocalName(isEl.innerXml, 't')
            .map((t) => decodeXmlEntities(t.innerXml))
            .join('')
        : '';
      result.set(coord, {
        kind: text.length > 0 ? 'string' : 'empty',
        rawText: text,
      });
      continue;
    }

    if (!vEl || vEl.selfClosing) {
      if (hasFormula) {
        result.set(coord, { kind: 'formulaNoCache', rawText: '' });
      } else {
        result.set(coord, { kind: 'empty', rawText: '' });
      }
      continue;
    }

    const rawV = decodeXmlEntities(vEl.innerXml);
    if (cellType === 's') {
      const idx = Number.parseInt(rawV, 10);
      const text = Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : '';
      result.set(coord, {
        kind: text.length > 0 ? 'string' : 'empty',
        rawText: text,
      });
    } else if (cellType === 'e') {
      result.set(coord, { kind: 'error', rawText: rawV });
    } else if (cellType === 'b') {
      result.set(coord, {
        kind: 'boolean',
        rawText: rawV === '1' || rawV.toLowerCase() === 'true' ? 'TRUE' : 'FALSE',
      });
    } else if (cellType === 'str') {
      result.set(coord, {
        kind: rawV.length > 0 ? 'string' : 'empty',
        rawText: rawV,
      });
    } else {
      const trimmed = rawV.trim();
      if (!trimmed) {
        result.set(coord, { kind: 'empty', rawText: '' });
      } else {
        const num = Number(trimmed);
        if (Number.isFinite(num)) {
          result.set(coord, { kind: 'number', numericValue: num, rawText: trimmed });
        } else {
          result.set(coord, { kind: 'string', rawText: trimmed });
        }
      }
    }

    if (result.size === neededCoords.size) break;
  }

  return result;
}

type RefResolution =
  | { kind: 'singleCell'; sheetIndex: number; coord: string }
  | { kind: 'multiCell' }
  | { kind: 'constant'; value: ParsedCellValue }
  | { kind: 'formulaNoCache' }
  | { kind: 'unresolved'; note?: string };

function resolveRefersToOffline(
  refersTo: string,
  localSheetId: number | null,
  sheetNameToIndex: Map<string, number>,
): RefResolution {
  const trimmed = refersTo.trim();
  const body = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
  if (!body) {
    return { kind: 'constant', value: { kind: 'empty', rawText: '' } };
  }

  // Constant string literal: "..."
  if (body.startsWith('"') && body.endsWith('"') && body.length >= 2) {
    const inner = body.slice(1, -1);
    // Ensure no unescaped quote in the middle
    if (!/(^|[^"])"([^"]|$)/.test(inner.replace(/""/g, ''))) {
      const unescaped = inner.replace(/""/g, '"');
      return {
        kind: 'constant',
        value: { kind: unescaped.length > 0 ? 'string' : 'empty', rawText: unescaped },
      };
    }
  }

  // Constant boolean
  if (/^(TRUE|FALSE)$/i.test(body)) {
    return { kind: 'constant', value: { kind: 'boolean', rawText: body.toUpperCase() } };
  }

  // Constant number
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(body)) {
    const num = Number(body);
    if (Number.isFinite(num)) {
      return { kind: 'constant', value: { kind: 'number', numericValue: num, rawText: body } };
    }
  }

  // Pure Excel error literal
  const errs = extractErrorTokens(body);
  if (errs.length > 0 && errs[0].toUpperCase() === body.toUpperCase()) {
    return { kind: 'constant', value: { kind: 'error', rawText: errs[0] } };
  }

  // Sheet-qualified cell or range reference: 'Sheet Name'!$B$2 or Sheet1!$B$2:$B$10
  let sheetIdx: number | null = localSheetId;
  let refPart = body;

  const quotedMatch = /^'((?:[^']|'')+)'!(.+)$/.exec(body);
  if (quotedMatch) {
    const rawSheet = quotedMatch[1].replace(/''/g, "'");
    if (rawSheet.includes('[')) {
      return { kind: 'unresolved', note: 'external workbook reference' };
    }
    const found = sheetNameToIndex.get(rawSheet.toLowerCase());
    if (found === undefined) {
      return { kind: 'unresolved', note: `sheet not found: ${rawSheet}` };
    }
    sheetIdx = found;
    refPart = quotedMatch[2].trim();
  } else {
    const unquotedMatch = /^([^!'[\]()+\-*/,="]+)!(.*)$/.exec(body);
    if (unquotedMatch) {
      const rawSheet = unquotedMatch[1].trim();
      if (rawSheet.includes(':')) {
        return { kind: 'unresolved', note: '3D sheet reference' };
      }
      const found = sheetNameToIndex.get(rawSheet.toLowerCase());
      if (found === undefined) {
        return { kind: 'unresolved', note: `sheet not found: ${rawSheet}` };
      }
      sheetIdx = found;
      refPart = unquotedMatch[2].trim();
    } else if (/\[[^\]]+\]/.test(body)) {
      return { kind: 'unresolved', note: 'external workbook reference' };
    }
  }

  const cellOrRange = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(refPart);
  if (cellOrRange && sheetIdx !== null) {
    const startCoord = `${cellOrRange[1].toUpperCase()}${cellOrRange[2]}`;
    if (cellOrRange[3] && cellOrRange[4]) {
      const endCoord = `${cellOrRange[3].toUpperCase()}${cellOrRange[4]}`;
      if (startCoord !== endCoord) {
        return { kind: 'multiCell' };
      }
    }
    return { kind: 'singleCell', sheetIndex: sheetIdx, coord: startCoord };
  }

  // Whole-column / whole-row range like $A:$A or $1:$5
  if (/^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$/.test(refPart) || /^\$?\d+:\$?\d+$/.test(refPart)) {
    return { kind: 'multiCell' };
  }

  return { kind: 'formulaNoCache' };
}

/**
 * Offline OOXML reader that extracts cached single-cell and constant values for all Defined Names.
 * For multi-cell ranges or uncached formula-based names, returns an explicit status (`multiCell` / `formulaNoCache`)
 * so the UI can clearly instruct users to switch to Live Link mode when calculated values are needed.
 */
export function readWorkbookNameValues(
  bytes: Uint8Array,
  fileName: string,
): WorkbookNameValuesResult {
  const files = unpackOoxmlArchive(bytes);
  const meta = parseWorkbookMetadata(files);

  const wbKey = findArchiveKey(files, 'xl/workbook.xml') ?? 'xl/workbook.xml';
  const wbXml = decodeUtf8(files[wbKey]);
  const wbPr = findElementsByLocalName(wbXml, 'workbookPr')[0];
  const date1904Raw = (wbPr?.attrs['date1904'] ?? '').toLowerCase();
  const date1904 = date1904Raw === '1' || date1904Raw === 'true';

  const sheetByIndex = new Map<number, SheetInfo>();
  const sheetNameToIndex = new Map<string, number>();
  for (const s of meta.sheets) {
    sheetByIndex.set(s.index, s);
    sheetNameToIndex.set(s.name.toLowerCase(), s.index);
  }

  // First pass: resolve each defined name's target cell and group needed cell coords by sheet
  const resolutions = meta.rawDefinedNames.map((dn) =>
    resolveRefersToOffline(dn.refersTo, dn.localSheetId, sheetNameToIndex),
  );

  const coordsBySheet = new Map<number, Set<string>>();
  for (const res of resolutions) {
    if (res.kind === 'singleCell') {
      let set = coordsBySheet.get(res.sheetIndex);
      if (!set) {
        set = new Set();
        coordsBySheet.set(res.sheetIndex, set);
      }
      set.add(res.coord);
    }
  }

  // Lazily parse sharedStrings.xml only if we actually have cells to inspect
  const sharedStrings = coordsBySheet.size > 0 ? parseSharedStrings(files) : [];

  // Extract only the referenced cells per sheet
  const cellValuesBySheet = new Map<number, Map<string, ParsedCellValue>>();
  for (const [sheetIdx, coords] of coordsBySheet.entries()) {
    const sheetInfo = sheetByIndex.get(sheetIdx);
    if (!sheetInfo?.path) continue;
    const sheetKey = findArchiveKey(files, sheetInfo.path);
    if (!sheetKey) continue;
    const sheetXml = decodeUtf8(files[sheetKey]);
    cellValuesBySheet.set(sheetIdx, extractSheetCellMap(sheetXml, coords, sharedStrings));
  }

  const values: ExcelNameValue[] = meta.rawDefinedNames.map((dn, idx) => {
    const res = resolutions[idx];
    const scopeName =
      dn.localSheetId === null
        ? 'Workbook'
        : (sheetByIndex.get(dn.localSheetId)?.name ?? `Sheet #${dn.localSheetId + 1}`);

    if (res.kind === 'constant') {
      return {
        id: dn.id,
        name: dn.name,
        scopeName,
        refersTo: dn.refersTo,
        kind: res.value.kind,
        numericValue: res.value.numericValue,
        rawText: res.value.rawText,
        displayText: res.value.rawText,
        date1904,
      };
    }

    if (res.kind === 'singleCell') {
      const cellVal = cellValuesBySheet.get(res.sheetIndex)?.get(res.coord);
      if (!cellVal) {
        return {
          id: dn.id,
          name: dn.name,
          scopeName,
          refersTo: dn.refersTo,
          kind: 'empty',
          rawText: '',
          displayText: '',
          date1904,
        };
      }
      return {
        id: dn.id,
        name: dn.name,
        scopeName,
        refersTo: dn.refersTo,
        kind: cellVal.kind,
        numericValue: cellVal.numericValue,
        rawText: cellVal.rawText,
        displayText: cellVal.rawText,
        date1904,
        note:
          cellVal.kind === 'formulaNoCache'
            ? 'Cell formula has no cached value in XML; use Live Link mode'
            : undefined,
      };
    }

    if (res.kind === 'multiCell') {
      return {
        id: dn.id,
        name: dn.name,
        scopeName,
        refersTo: dn.refersTo,
        kind: 'multiCell',
        rawText: '',
        displayText: '',
        date1904,
        note: 'Points to a multi-cell range rather than a single cell',
      };
    }

    if (res.kind === 'formulaNoCache') {
      return {
        id: dn.id,
        name: dn.name,
        scopeName,
        refersTo: dn.refersTo,
        kind: 'formulaNoCache',
        rawText: '',
        displayText: '',
        date1904,
        note: 'Formula-based defined name has no cached value offline; use Live Link mode',
      };
    }

    return {
      id: dn.id,
      name: dn.name,
      scopeName,
      refersTo: dn.refersTo,
      kind: 'unresolved',
      rawText: '',
      displayText: '',
      date1904,
      note: res.note,
    };
  });

  return { fileName, date1904, values };
}
