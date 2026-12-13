import { unzipSync } from 'fflate';
import {
  buildTargetsByLowerName,
  countA1RangeCells,
  extractErrorTokens,
  extractExternalRefs,
  findDefinedNamesInFormula,
  findIndirectNameRefsInFormula,
  tokenizeExcelFormula,
  type ResolvableNameTarget,
} from './formulaTokenizer';
import { isBuiltInName } from './nameValidation';
import type {
  DefinedNameEntry,
  DiagnosticCategory,
  DiagnosticSummary,
  ExternalLinkInfo,
  NameReference,
  SheetInfo,
  WorkbookAnalysis,
} from './types';
import {
  decodeXmlEntities,
  findElementsByLocalName,
  parseAttributes,
  resolveOoxmlPath,
} from './xml';

const utf8Decoder = new TextDecoder('utf-8');

export class OoxmlError extends Error {
  readonly code: 'LEGACY_XLS_OR_ENCRYPTED' | 'BINARY_XLSB' | 'INVALID_ZIP' | 'MISSING_WORKBOOK';
  constructor(
    code: 'LEGACY_XLS_OR_ENCRYPTED' | 'BINARY_XLSB' | 'INVALID_ZIP' | 'MISSING_WORKBOOK',
    message: string,
  ) {
    super(message);
    this.name = 'OoxmlError';
    this.code = code;
  }
}

export function decodeUtf8(bytes: Uint8Array): string {
  // Strip UTF-8 BOM if present
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return utf8Decoder.decode(bytes.subarray(3));
  }
  return utf8Decoder.decode(bytes);
}

export function findArchiveKey(
  files: Record<string, Uint8Array>,
  expectedPath: string,
): string | undefined {
  if (expectedPath in files) return expectedPath;
  const lower = expectedPath.toLowerCase();
  return Object.keys(files).find((k) => k.toLowerCase() === lower);
}

/**
 * Resolve table XML paths (e.g. xl/tables/table1.xml) to their owning SheetInfo
 * by scanning each worksheet's _rels file.
 */
export function buildTableToSheetMap(
  files: Record<string, Uint8Array>,
  sheets: SheetInfo[],
): Map<string, SheetInfo> {
  const map = new Map<string, SheetInfo>();
  for (const sheet of sheets) {
    if (!sheet.path) continue;
    const lastSlash = sheet.path.lastIndexOf('/');
    const dir = lastSlash >= 0 ? sheet.path.slice(0, lastSlash) : '';
    const base = lastSlash >= 0 ? sheet.path.slice(lastSlash + 1) : sheet.path;
    const relsPath = dir ? `${dir}/_rels/${base}.rels` : `_rels/${base}.rels`;
    const relsKey = findArchiveKey(files, relsPath);
    if (!relsKey) continue;
    const relsXml = decodeUtf8(files[relsKey]);
    for (const rel of findElementsByLocalName(relsXml, 'Relationship')) {
      const target = rel.attrs['Target'];
      if (!target) continue;
      const type = (rel.attrs['Type'] ?? '').toLowerCase();
      if (type.endsWith('/table') || /\/table\d+\.xml$/i.test(target)) {
        const resolved = resolveOoxmlPath(dir, target);
        map.set(resolved.toLowerCase(), sheet);
      }
    }
  }
  return map;
}

/**
 * Unpack an OOXML spreadsheet archive and validate format before parsing.
 */
export function unpackOoxmlArchive(bytes: Uint8Array): Record<string, Uint8Array> {
  // Check OLE2 magic bytes (D0 CF 11 E0 A1 B1 1A E1): legacy .xls or password-encrypted .xlsx
  if (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0 &&
    bytes[4] === 0xa1 &&
    bytes[5] === 0xb1 &&
    bytes[6] === 0x1a &&
    bytes[7] === 0xe1
  ) {
    throw new OoxmlError(
      'LEGACY_XLS_OR_ENCRYPTED',
      'Legacy binary .xls or password-encrypted workbook is not supported directly. Please save as unencrypted .xlsx/.xlsm first.',
    );
  }

  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes);
  } catch {
    throw new OoxmlError('INVALID_ZIP', 'File is not a valid ZIP/OOXML spreadsheet archive.');
  }

  const wbXmlKey = findArchiveKey(files, 'xl/workbook.xml');
  const wbBinKey = findArchiveKey(files, 'xl/workbook.bin');

  if (wbBinKey && !wbXmlKey) {
    throw new OoxmlError(
      'BINARY_XLSB',
      'Binary .xlsb workbook is not supported. Please save as .xlsx or .xlsm first.',
    );
  }

  if (!wbXmlKey) {
    throw new OoxmlError(
      'MISSING_WORKBOOK',
      'Archive does not contain xl/workbook.xml. Please select a valid Excel/WPS spreadsheet (.xlsx/.xlsm/.xltx/.xltm).',
    );
  }

  return files;
}

export interface ParsedWorkbookMeta {
  sheets: SheetInfo[];
  externalLinks: ExternalLinkInfo[];
  rawDefinedNames: Array<{
    id: string;
    name: string;
    refersTo: string;
    localSheetId: number | null;
    hidden: boolean;
    comment: string;
    extraAttributes: Record<string, string>;
  }>;
  hasMacros: boolean;
  warnings: string[];
}

const STANDARD_DEFINED_NAME_ATTRS = new Set(['name', 'localSheetId', 'hidden', 'comment']);

/**
 * Parse workbook.xml + workbook.xml.rels to extract sheets, defined names, and external link metadata.
 */
export function parseWorkbookMetadata(files: Record<string, Uint8Array>): ParsedWorkbookMeta {
  const warnings: string[] = [];
  const wbKey = findArchiveKey(files, 'xl/workbook.xml') ?? 'xl/workbook.xml';
  const workbookXml = decodeUtf8(files[wbKey]);

  // Parse workbook relationships (rId -> Target)
  const relMap = new Map<string, { target: string; type: string }>();
  const relsKey = findArchiveKey(files, 'xl/_rels/workbook.xml.rels');
  const relsBytes = relsKey ? files[relsKey] : undefined;
  if (relsBytes) {
    const relsXml = decodeUtf8(relsBytes);
    for (const rel of findElementsByLocalName(relsXml, 'Relationship')) {
      const id = rel.attrs['Id'];
      const target = rel.attrs['Target'];
      const type = rel.attrs['Type'] ?? '';
      if (id && target) {
        relMap.set(id, { target, type });
      }
    }
  }

  // Parse sheets (order in <sheets> corresponds to 0-based localSheetId)
  const sheets: SheetInfo[] = [];
  const sheetElements = findElementsByLocalName(workbookXml, 'sheet');
  sheetElements.forEach((el, idx) => {
    const name = el.attrs['name'] ?? `Sheet${idx + 1}`;
    const sheetId = el.attrs['sheetId'] ?? String(idx + 1);
    const rId = el.attrs['r:id'] ?? el.attrs['id'] ?? '';
    const rel = relMap.get(rId);
    const path = rel ? resolveOoxmlPath('xl', rel.target) : '';
    const rawState = el.attrs['state'];
    const state: SheetInfo['state'] =
      rawState === 'hidden' || rawState === 'veryHidden' ? rawState : 'visible';

    sheets.push({
      index: idx,
      sheetId,
      name,
      rId,
      path,
      state,
    });
  });

  // Parse externalReferences (1-based index matches [1], [2], ... in formulas)
  const externalLinks: ExternalLinkInfo[] = [];
  const extRefElements = findElementsByLocalName(workbookXml, 'externalReference');
  extRefElements.forEach((el, idx) => {
    const rId = el.attrs['r:id'] ?? el.attrs['id'] ?? '';
    const rel = relMap.get(rId);
    const extPath = rel ? resolveOoxmlPath('xl', rel.target) : '';
    let displayTarget = extPath || rId;

    // Resolve actual external filename from xl/externalLinks/_rels/externalLinkN.xml.rels
    if (extPath) {
      const lastSlash = extPath.lastIndexOf('/');
      const dir = lastSlash >= 0 ? extPath.slice(0, lastSlash) : '';
      const base = lastSlash >= 0 ? extPath.slice(lastSlash + 1) : extPath;
      const extRelsPath = dir ? `${dir}/_rels/${base}.rels` : `_rels/${base}.rels`;
      const extRelsBytes = files[extRelsPath];
      if (extRelsBytes) {
        const extRelsXml = decodeUtf8(extRelsBytes);
        const targetRel = findElementsByLocalName(extRelsXml, 'Relationship')[0];
        if (targetRel?.attrs['Target']) {
          try {
            displayTarget = decodeURIComponent(targetRel.attrs['Target']);
          } catch {
            displayTarget = targetRel.attrs['Target'];
          }
        }
      }
    }

    externalLinks.push({
      index: idx + 1,
      rId,
      path: extPath,
      target: displayTarget,
      referenceCount: 0,
    });
  });

  // Parse definedNames
  const rawDefinedNames: ParsedWorkbookMeta['rawDefinedNames'] = [];
  const definedNameElements = findElementsByLocalName(workbookXml, 'definedName');
  definedNameElements.forEach((el, idx) => {
    const name = el.attrs['name'] ?? '';
    const refersTo = decodeXmlEntities(el.innerXml);
    const localSheetIdRaw = el.attrs['localSheetId'];
    const parsedSheetId =
      localSheetIdRaw !== undefined && localSheetIdRaw !== ''
        ? Number.parseInt(localSheetIdRaw, 10)
        : null;
    const localSheetId =
      parsedSheetId !== null && !Number.isNaN(parsedSheetId) ? parsedSheetId : null;
    const hiddenVal = (el.attrs['hidden'] ?? '').toLowerCase();
    const hidden = hiddenVal === '1' || hiddenVal === 'true';
    const comment = el.attrs['comment'] ?? '';

    const extraAttributes: Record<string, string> = {};
    for (const [k, v] of Object.entries(el.attrs)) {
      if (!STANDARD_DEFINED_NAME_ATTRS.has(k)) {
        extraAttributes[k] = v;
      }
    }

    rawDefinedNames.push({
      id: `dn_${idx}_${localSheetId ?? 'wb'}_${name}`,
      name,
      refersTo,
      localSheetId,
      hidden,
      comment,
      extraAttributes,
    });
  });

  const hasMacros = Object.keys(files).some(
    (p) => p.toLowerCase() === 'xl/vbaproject.bin' || p.toLowerCase().endsWith('.bin') && p.includes('vba'),
  );

  return {
    sheets,
    externalLinks,
    rawDefinedNames,
    hasMacros,
    warnings,
  };
}

/**
 * Scan all L1 (cells, definedNames, dataValidation, conditionalFormatting) and
 * L2 (charts, pivotCaches) locations for references to defined names and external links.
 */
export function analyzeWorkbook(
  bytes: Uint8Array,
  fileName: string,
  filePath?: string,
): WorkbookAnalysis {
  const files = unpackOoxmlArchive(bytes);
  const meta = parseWorkbookMetadata(files);

  const sheetByIndex = new Map<number, SheetInfo>();
  const sheetNameToIndex = new Map<string, number>();
  for (const s of meta.sheets) {
    sheetByIndex.set(s.index, s);
    sheetNameToIndex.set(s.name.toLowerCase(), s.index);
  }

  const targets: ResolvableNameTarget[] = meta.rawDefinedNames.map((n) => ({
    id: n.id,
    name: n.name,
    localSheetId: n.localSheetId,
  }));
  const targetsByLowerName = buildTargetsByLowerName(targets);

  const refsByTargetId = new Map<string, NameReference[]>();
  const depsBySourceId = new Map<string, Set<string>>();
  for (const t of targets) {
    refsByTargetId.set(t.id, []);
    depsBySourceId.set(t.id, new Set());
  }

  const extLinkRefCounts = new Map<number, number>();

  const recordFormulaHits = (
    formula: string,
    currentSheetIndex: number | null,
    metaInfo: {
      sourceType: NameReference['sourceType'];
      filePath: string;
      sheetName?: string;
      location: string;
      rewritable: boolean;
      sourceNameId?: string;
      sharedRange?: string;
      affectedCellCount?: number;
    },
    skipTargetId?: string,
  ) => {
    if (!formula) return;
    const tokens = tokenizeExcelFormula(formula);
    const ext = extractExternalRefs(formula, tokens);
    for (const idx of ext.indices) {
      extLinkRefCounts.set(idx, (extLinkRefCounts.get(idx) ?? 0) + 1);
    }
    const hits = findDefinedNamesInFormula(
      formula,
      targets,
      sheetNameToIndex,
      currentSheetIndex,
      targetsByLowerName,
      tokens,
    );
    for (const hit of hits) {
      if (hit.targetId === skipTargetId) continue;
      if (metaInfo.sourceNameId) {
        depsBySourceId.get(metaInfo.sourceNameId)?.add(hit.targetId);
      }
      refsByTargetId.get(hit.targetId)?.push({
        sourceType: metaInfo.sourceType,
        filePath: metaInfo.filePath,
        sheetName: metaInfo.sheetName,
        location: metaInfo.location,
        formula,
        matchStart: hit.start,
        matchEnd: hit.end,
        rewritable: metaInfo.rewritable,
        sourceNameId: metaInfo.sourceNameId,
        sharedRange: metaInfo.sharedRange,
        affectedCellCount: metaInfo.affectedCellCount,
      });
    }
    // Dynamic INDIRECT(...) string-literal / prefix-concat reference detection (non-rewritable safety hint)
    const indirectHits = findIndirectNameRefsInFormula(
      formula,
      targets,
      sheetNameToIndex,
      currentSheetIndex,
      targetsByLowerName,
      tokens,
    );
    for (const hit of indirectHits) {
      if (hit.targetId === skipTargetId) continue;
      if (metaInfo.sourceNameId) {
        depsBySourceId.get(metaInfo.sourceNameId)?.add(hit.targetId);
      }
      refsByTargetId.get(hit.targetId)?.push({
        sourceType: 'indirect',
        filePath: metaInfo.filePath,
        sheetName: metaInfo.sheetName,
        location: metaInfo.location,
        formula,
        matchStart: hit.start,
        matchEnd: hit.end,
        rewritable: false,
        sourceNameId: metaInfo.sourceNameId,
        sharedRange: metaInfo.sharedRange,
        affectedCellCount: metaInfo.affectedCellCount,
      });
    }
  };

  // 1. Other Defined Names referencing defined names
  for (const dn of meta.rawDefinedNames) {
    const scopeSheetName =
      dn.localSheetId !== null ? sheetByIndex.get(dn.localSheetId)?.name : undefined;
    recordFormulaHits(
      dn.refersTo,
      dn.localSheetId,
      {
        sourceType: 'definedName',
        filePath: 'xl/workbook.xml',
        sheetName: scopeSheetName,
        location: dn.name,
        rewritable: true,
        sourceNameId: dn.id,
      },
      dn.id,
    );
  }

  // 2. Worksheet XMLs: cell formulas, data validations, conditional formatting
  for (const sheet of meta.sheets) {
    if (!sheet.path || !files[sheet.path]) continue;
    const sheetXml = decodeUtf8(files[sheet.path]);

    // 2a. Cells with <f>...</f>
    // Fast path: skip cell scan if no '<f' exists in the sheet, and pre-filter cell inner XML
    // before running parseAttributes so 500k+ pure-value cells incur near-zero allocations.
    if (sheetXml.includes('<f') || sheetXml.includes(':f')) {
      const cellOpenRegex =
        /<!--[\s\S]*?-->|<((?:[A-Za-z_][\w.-]*:)?c)(?=[\s/>])((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
      let cellMatch: RegExpExecArray | null;
      while ((cellMatch = cellOpenRegex.exec(sheetXml)) !== null) {
        const fullTagName = cellMatch[1];
        if (!fullTagName || cellMatch[3] === '/') continue;
        const openEnd = cellOpenRegex.lastIndex;
        const closeTag = `</${fullTagName}>`;
        const closeIdx = sheetXml.indexOf(closeTag, openEnd);
        if (closeIdx === -1) continue;
        const end = closeIdx + closeTag.length;
        cellOpenRegex.lastIndex = end;

        const innerXml = sheetXml.slice(openEnd, closeIdx);
        if (!innerXml.includes('<f') && !innerXml.includes(':f')) {
          continue;
        }
        const cellAttrs = parseAttributes(cellMatch[2] ?? '');
        const coord = cellAttrs['r'] ?? '?';
        const fEls = findElementsByLocalName(innerXml, 'f');
        for (const fEl of fEls) {
          if (fEl.selfClosing || !fEl.innerXml) continue;
          const formula = decodeXmlEntities(fEl.innerXml);
          const fType = fEl.attrs['t'];
          const fRef = fEl.attrs['ref'];
          const isMultiCell = Boolean(
            fRef && fRef !== coord && (fType === 'shared' || fType === 'array'),
          );
          const sharedRange = isMultiCell ? fRef : undefined;
          const affectedCellCount = isMultiCell && fRef ? countA1RangeCells(fRef) : 1;
          const location = isMultiCell ? `${coord} (${fType} ${fRef})` : coord;
          recordFormulaHits(formula, sheet.index, {
            sourceType: 'cell',
            filePath: sheet.path,
            sheetName: sheet.name,
            location,
            rewritable: true,
            sharedRange,
            affectedCellCount,
          });
        }
      }
    }

    // 2b. Data validations (both standard <dataValidation> and Excel 2010+ <x14:dataValidation><x14:formula1><xm:f>...)
    if (sheetXml.includes('dataValidation')) {
      const dvs = findElementsByLocalName(sheetXml, 'dataValidation');
      for (const dv of dvs) {
        if (dv.selfClosing) continue;
        const sqrefEl = findElementsByLocalName(dv.innerXml, 'sqref')[0];
        const sqref =
          dv.attrs['sqref'] ??
          (sqrefEl && !sqrefEl.selfClosing ? decodeXmlEntities(sqrefEl.innerXml) : 'DataValidation');

        for (const tag of ['formula1', 'formula2'] as const) {
          const fTags = findElementsByLocalName(dv.innerXml, tag);
          for (const fTag of fTags) {
            if (fTag.selfClosing || !fTag.innerXml) continue;
            // x14:formula1 wraps formula text inside <xm:f>...</xm:f>
            const innerF = findElementsByLocalName(fTag.innerXml, 'f')[0];
            const raw = innerF
              ? decodeXmlEntities(innerF.innerXml)
              : decodeXmlEntities(fTag.innerXml);
            const formula = raw.startsWith('=') ? raw.slice(1) : raw;
            recordFormulaHits(formula, sheet.index, {
              sourceType: 'dataValidation',
              filePath: sheet.path,
              sheetName: sheet.name,
              location: `${sqref} (${tag})`,
              rewritable: true,
            });
          }
        }
      }
    }

    // 2c. Conditional formatting (standard <formula> and <x14:conditionalFormatting> with <xm:f>)
    if (sheetXml.includes('conditionalFormatting')) {
      const cfs = findElementsByLocalName(sheetXml, 'conditionalFormatting');
      for (const cf of cfs) {
        if (cf.selfClosing) continue;
        const sqrefEl = findElementsByLocalName(cf.innerXml, 'sqref')[0];
        const sqref =
          cf.attrs['sqref'] ??
          (sqrefEl && !sqrefEl.selfClosing ? decodeXmlEntities(sqrefEl.innerXml) : 'ConditionalFormat');
        const formulas = [
          ...findElementsByLocalName(cf.innerXml, 'formula'),
          ...findElementsByLocalName(cf.innerXml, 'f'),
        ];
        for (const fEl of formulas) {
          if (fEl.selfClosing || !fEl.innerXml || fEl.innerXml.includes('<')) continue;
          const formula = decodeXmlEntities(fEl.innerXml);
          recordFormulaHits(formula, sheet.index, {
            sourceType: 'conditionalFormatting',
            filePath: sheet.path,
            sheetName: sheet.name,
            location: sqref,
            rewritable: true,
          });
        }
      }
    }

    // 2d. Sparklines (<x14:sparkline><xm:f>...</xm:f><xm:sqref>...</xm:sqref></x14:sparkline>)
    if (sheetXml.includes('sparkline')) {
      const sparklines = findElementsByLocalName(sheetXml, 'sparkline');
      for (const sp of sparklines) {
        if (sp.selfClosing) continue;
        const fEl = findElementsByLocalName(sp.innerXml, 'f')[0];
        const sqEl = findElementsByLocalName(sp.innerXml, 'sqref')[0];
        if (!fEl || fEl.selfClosing || !fEl.innerXml) continue;
        const formula = decodeXmlEntities(fEl.innerXml);
        const loc = sqEl && !sqEl.selfClosing ? decodeXmlEntities(sqEl.innerXml) : 'Sparkline';
        recordFormulaHits(formula, sheet.index, {
          sourceType: 'sparkline',
          filePath: sheet.path,
          sheetName: sheet.name,
          location: loc,
          rewritable: true,
        });
      }
    }
  }

  // 2e. Excel Tables (xl/tables/table*.xml -> <calculatedColumnFormula> / <totalsRowFormula>)
  const tableToSheet = buildTableToSheetMap(files, meta.sheets);
  const tablePaths = Object.keys(files).filter((p) => /^xl\/tables\/table\d+\.xml$/i.test(p));
  for (const tablePath of tablePaths) {
    const tableXml = decodeUtf8(files[tablePath]);
    if (
      !tableXml.includes('calculatedColumnFormula') &&
      !tableXml.includes('totalsRowFormula')
    ) {
      continue;
    }
    const ownerSheet = tableToSheet.get(tablePath.toLowerCase());
    const tableEl = findElementsByLocalName(tableXml, 'table')[0];
    const tableName =
      tableEl?.attrs['displayName'] ??
      tableEl?.attrs['name'] ??
      tablePath.split('/').pop() ??
      tablePath;

    const columns = findElementsByLocalName(tableXml, 'tableColumn');
    for (const col of columns) {
      if (col.selfClosing) continue;
      const colName = col.attrs['name'] ?? 'Column';
      for (const fTag of ['calculatedColumnFormula', 'totalsRowFormula'] as const) {
        for (const fEl of findElementsByLocalName(col.innerXml, fTag)) {
          if (fEl.selfClosing || !fEl.innerXml) continue;
          const formula = decodeXmlEntities(fEl.innerXml);
          recordFormulaHits(formula, ownerSheet ? ownerSheet.index : null, {
            sourceType: 'table',
            filePath: tablePath,
            sheetName: ownerSheet?.name,
            location: `${tableName}[${colName}]`,
            rewritable: true,
          });
        }
      }
    }
  }

  // 3. L2 Charts: xl/charts/chart*.xml AND Excel 2016+ xl/charts/chartEx*.xml (<c:f> / <cx:f>)
  const chartPaths = Object.keys(files).filter((p) =>
    /^xl\/charts\/chart(?:ex)?\d+\.xml$/i.test(p),
  );
  for (const chartPath of chartPaths) {
    const chartXml = decodeUtf8(files[chartPath]);
    const chartLabel = chartPath.split('/').pop() ?? chartPath;
    const fEls = findElementsByLocalName(chartXml, 'f');
    fEls.forEach((fEl, idx) => {
      if (fEl.selfClosing || !fEl.innerXml) return;
      const formula = decodeXmlEntities(fEl.innerXml);
      recordFormulaHits(formula, null, {
        sourceType: 'chart',
        filePath: chartPath,
        location: `${chartLabel} #${idx + 1}`,
        rewritable: true,
      });
    });
  }

  // 4. L2 Form Controls (xl/ctrlProps/ctrlProp*.xml -> fmlaRange / fmlaLink) & Drawing textlink
  const ctrlPaths = Object.keys(files).filter((p) => /^xl\/ctrlProps\/ctrlProp\d+\.xml$/i.test(p));
  for (const ctrlPath of ctrlPaths) {
    const ctrlXml = decodeUtf8(files[ctrlPath]);
    const label = ctrlPath.split('/').pop() ?? ctrlPath;
    for (const el of findElementsByLocalName(ctrlXml, 'formControlPr')) {
      for (const attr of ['fmlaRange', 'fmlaLink'] as const) {
        const raw = el.attrs[attr];
        if (!raw) continue;
        const formula = raw.startsWith('=') ? raw.slice(1) : raw;
        recordFormulaHits(formula, null, {
          sourceType: 'control',
          filePath: ctrlPath,
          location: `${label} (${attr})`,
          rewritable: false,
        });
      }
    }
  }

  const drawingPaths = Object.keys(files).filter((p) => /^xl\/drawings\/drawing\d+\.xml$/i.test(p));
  for (const drawingPath of drawingPaths) {
    const drawingXml = decodeUtf8(files[drawingPath]);
    if (!drawingXml.includes('textlink')) continue;
    const label = drawingPath.split('/').pop() ?? drawingPath;
    for (const sp of findElementsByLocalName(drawingXml, 'sp')) {
      const raw = sp.attrs['textlink'];
      if (!raw) continue;
      const formula = raw.startsWith('=') ? raw.slice(1) : raw;
      recordFormulaHits(formula, null, {
        sourceType: 'control',
        filePath: drawingPath,
        location: `${label} (textlink)`,
        rewritable: false,
      });
    }
  }

  // 5. L2 QueryTables (xl/queryTables/queryTable*.xml -> name matches defined name)
  const qtPaths = Object.keys(files).filter((p) => /^xl\/queryTables\/queryTable\d+\.xml$/i.test(p));
  for (const qtPath of qtPaths) {
    const qtXml = decodeUtf8(files[qtPath]);
    const label = qtPath.split('/').pop() ?? qtPath;
    for (const qt of findElementsByLocalName(qtXml, 'queryTable')) {
      const qtName = qt.attrs['name'];
      if (!qtName) continue;
      const lower = qtName.toLowerCase();
      const matched = targets.find((t) => t.name.toLowerCase() === lower);
      if (matched) {
        refsByTargetId.get(matched.id)?.push({
          sourceType: 'queryTable',
          filePath: qtPath,
          location: label,
          formula: `queryTable name="${qtName}"`,
          matchStart: 17,
          matchEnd: 17 + qtName.length,
          rewritable: false,
        });
      }
    }
  }

  // 6. L2 PivotTables: xl/pivotCache/pivotCacheDefinition*.xml -> <worksheetSource name="..."/>
  const pivotPaths = Object.keys(files).filter((p) =>
    /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i.test(p),
  );
  for (const pivotPath of pivotPaths) {
    const pivotXml = decodeUtf8(files[pivotPath]);
    const pivotLabel = pivotPath.split('/').pop() ?? pivotPath;
    const sources = findElementsByLocalName(pivotXml, 'worksheetSource');
    for (const src of sources) {
      const sourceName = src.attrs['name'];
      if (!sourceName) continue;
      const sourceSheet = src.attrs['sheet'];
      const sheetIdx = sourceSheet ? (sheetNameToIndex.get(sourceSheet.toLowerCase()) ?? null) : null;

      // Match defined name (sheet local first if sheet is given, else workbook global)
      const lower = sourceName.toLowerCase();
      const matched =
        (sheetIdx !== null
          ? targets.find((t) => t.name.toLowerCase() === lower && t.localSheetId === sheetIdx)
          : undefined) ?? targets.find((t) => t.name.toLowerCase() === lower && t.localSheetId === null);

      if (matched) {
        refsByTargetId.get(matched.id)?.push({
          sourceType: 'pivotTable',
          filePath: pivotPath,
          sheetName: sourceSheet,
          location: pivotLabel,
          formula: `worksheetSource name="${sourceName}"`,
          matchStart: 22,
          matchEnd: 22 + sourceName.length,
          rewritable: false,
        });
      }

      // Also check if pivot source points to an external workbook r:id
      if (src.attrs['r:id']) {
        const ext = extractExternalRefs(sourceName);
        for (const idx of ext.indices) {
          extLinkRefCounts.set(idx, (extLinkRefCounts.get(idx) ?? 0) + 1);
        }
      }
    }
  }

  // Update external link ref counts
  for (const link of meta.externalLinks) {
    link.referenceCount = extLinkRefCounts.get(link.index) ?? 0;
  }

  // Detect duplicate / conflicting names (same lowercase name appearing in multiple scopes)
  const nameOccurrenceCount = new Map<string, number>();
  for (const dn of meta.rawDefinedNames) {
    const lower = dn.name.toLowerCase();
    nameOccurrenceCount.set(lower, (nameOccurrenceCount.get(lower) ?? 0) + 1);
  }

  // Build quick lookup for upstream dependency resolution
  const rawById = new Map(meta.rawDefinedNames.map((n) => [n.id, n]));

  // Build final DefinedNameEntry list with diagnostic categories
  const names: DefinedNameEntry[] = meta.rawDefinedNames.map((dn) => {
    const builtIn = isBuiltInName(dn.name);
    const errorTokens = extractErrorTokens(dn.refersTo);
    const isOutOfRangeSheet =
      dn.localSheetId !== null && (dn.localSheetId < 0 || !sheetByIndex.has(dn.localSheetId));
    if (isOutOfRangeSheet) {
      errorTokens.push('#INVALID_SCOPE');
    }

    const ext = extractExternalRefs(dn.refersTo);
    const references = refsByTargetId.get(dn.id) ?? [];
    const dependencies = Array.from(depsBySourceId.get(dn.id) ?? [])
      .map((depId) => rawById.get(depId))
      .filter((d): d is NonNullable<typeof d> => Boolean(d))
      .map((d) => ({
        targetId: d.id,
        targetName: d.name,
        scopeName:
          d.localSheetId === null
            ? 'Workbook'
            : (sheetByIndex.get(d.localSheetId)?.name ?? `Sheet #${d.localSheetId + 1}`),
      }));

    const scopeName =
      dn.localSheetId === null
        ? 'Workbook'
        : (sheetByIndex.get(dn.localSheetId)?.name ?? `Invalid Sheet #${dn.localSheetId + 1}`);

    const hasDynamicRef = references.some((r) => r.sourceType === 'indirect');
    const categories: DiagnosticCategory[] = [];
    if (builtIn) categories.push('builtin');
    if (errorTokens.length > 0) categories.push('error');
    if (ext.rawRefs.length > 0) categories.push('external');
    if (dn.hidden) categories.push('hidden');
    if (hasDynamicRef) categories.push('dynamicRef');
    if (!builtIn && references.length === 0) categories.push('unused');
    if (!builtIn && (nameOccurrenceCount.get(dn.name.toLowerCase()) ?? 0) > 1) {
      categories.push('conflict');
    }

    return {
      id: dn.id,
      name: dn.name,
      refersTo: dn.refersTo,
      localSheetId: dn.localSheetId,
      scopeName,
      hidden: dn.hidden,
      comment: dn.comment,
      extraAttributes: dn.extraAttributes,
      isBuiltIn: builtIn,
      categories,
      errorTokens,
      externalRefs: ext.rawRefs,
      references,
      dependencies,
    };
  });

  // Compute summary and health score
  const summary: DiagnosticSummary = {
    total: names.length,
    builtIn: 0,
    error: 0,
    external: 0,
    hidden: 0,
    unused: 0,
    conflict: 0,
    dynamicRef: 0,
    healthy: 0,
  };

  for (const n of names) {
    if (n.isBuiltIn) summary.builtIn++;
    if (n.categories.includes('error')) summary.error++;
    if (n.categories.includes('external')) summary.external++;
    if (n.categories.includes('hidden')) summary.hidden++;
    if (n.categories.includes('unused')) summary.unused++;
    if (n.categories.includes('conflict')) summary.conflict++;
    if (n.categories.includes('dynamicRef')) summary.dynamicRef++;
    const hasProblem =
      n.categories.includes('error') ||
      n.categories.includes('external') ||
      n.categories.includes('hidden') ||
      n.categories.includes('unused') ||
      n.categories.includes('conflict');
    if (!hasProblem) summary.healthy++;
  }

  // Weighted health score (0-100)
  const penalty =
    Math.min(45, summary.error * 12) +
    Math.min(35, summary.external * 10) +
    Math.min(15, summary.hidden * 2) +
    Math.min(15, summary.unused * 1.5) +
    Math.min(10, summary.conflict * 4);
  const healthScore = Math.max(0, Math.round(100 - penalty));

  return {
    fileName,
    filePath,
    fileSize: bytes.byteLength,
    hasMacros: meta.hasMacros,
    sheets: meta.sheets,
    externalLinks: meta.externalLinks,
    names,
    summary,
    healthScore,
    warnings: meta.warnings,
  };
}

/**
 * Helper to parse raw XML attributes for callers that need quick inspection.
 */
export { parseAttributes };
