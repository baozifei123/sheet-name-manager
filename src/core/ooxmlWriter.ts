import { zipOoxmlArchive } from './ooxmlZip';
import {
  buildTargetsByLowerName,
  extractExternalRefs,
  remapExternalLinkIndicesInFormula,
  rewriteFormulaDefinedNames,
  type NameRewriteSpec,
  type ResolvableNameTarget,
} from './formulaTokenizer';
import {
  buildTableToSheetMap,
  decodeUtf8,
  findArchiveKey,
  parseWorkbookMetadata,
  unpackOoxmlArchive,
} from './ooxmlParser';
import type { DefinedNameDraft, WritePlan, WriteResult, WriteSummary } from './types';
import {
  applyTextReplacements,
  decodeXmlEntities,
  encodeXmlAttr,
  encodeXmlText,
  findElementsByLocalName,
  type TextReplacement,
} from './xml';

const utf8Encoder = new TextEncoder();

function getWorkbookTagPrefix(workbookXml: string): string {
  const wb = findElementsByLocalName(workbookXml, 'workbook')[0];
  if (!wb) return '';
  const colonIdx = wb.tagName.indexOf(':');
  return colonIdx >= 0 ? wb.tagName.slice(0, colonIdx + 1) : '';
}

function serializeDefinedNameElement(draft: DefinedNameDraft, tagPrefix: string): string {
  const attrs: string[] = [`name="${encodeXmlAttr(draft.name)}"`];

  if (draft.localSheetId !== null) {
    attrs.push(`localSheetId="${draft.localSheetId}"`);
  }
  if (draft.hidden) {
    attrs.push('hidden="1"');
  }
  if (draft.comment) {
    attrs.push(`comment="${encodeXmlAttr(draft.comment)}"`);
  }
  for (const [k, v] of Object.entries(draft.extraAttributes)) {
    attrs.push(`${k}="${encodeXmlAttr(v)}"`);
  }

  const body = draft.refersTo.startsWith('=') ? draft.refersTo.slice(1) : draft.refersTo;
  const tag = `${tagPrefix}definedName`;
  return `<${tag} ${attrs.join(' ')}>${encodeXmlText(body)}</${tag}>`;
}

/**
 * Surgically replace, remove, or insert <definedNames> in xl/workbook.xml while keeping
 * all other elements, namespaces, and formatting intact.
 */
function updateWorkbookDefinedNames(workbookXml: string, drafts: DefinedNameDraft[]): string {
  const existingBlocks = findElementsByLocalName(workbookXml, 'definedNames');
  const tagPrefix = getWorkbookTagPrefix(workbookXml);
  const blockTag = `${tagPrefix}definedNames`;
  const newBlock =
    drafts.length > 0
      ? `<${blockTag}>${drafts.map((d) => serializeDefinedNameElement(d, tagPrefix)).join('')}</${blockTag}>`
      : '';

  if (existingBlocks.length > 0) {
    const block = existingBlocks[0];
    return workbookXml.slice(0, block.start) + newBlock + workbookXml.slice(block.end);
  }

  if (!newBlock) {
    return workbookXml;
  }

  // Insert in OOXML schema-valid position (namespace-prefix aware)
  const insertBeforeLocalNames = [
    'calcPr',
    'oleSize',
    'customWorkbookViews',
    'pivotCaches',
    'smartTagPr',
    'webPublishing',
    'fileRecoveryPr',
    'extLst',
  ];
  for (const localName of insertBeforeLocalNames) {
    const found = findElementsByLocalName(workbookXml, localName)[0];
    if (found) {
      return workbookXml.slice(0, found.start) + newBlock + workbookXml.slice(found.start);
    }
  }

  const closeTag = `</${tagPrefix}workbook>`;
  const closeIdx = workbookXml.lastIndexOf(closeTag);
  if (closeIdx !== -1) {
    return workbookXml.slice(0, closeIdx) + newBlock + workbookXml.slice(closeIdx);
  }

  return workbookXml;
}

/**
 * Ensure <calcPr fullCalcOnLoad="1" .../> is set in xl/workbook.xml so Excel/WPS
 * recalculates cached values upon opening after formula rewrites.
 */
function ensureFullCalcOnLoad(workbookXml: string): string {
  const calcPrs = findElementsByLocalName(workbookXml, 'calcPr');
  if (calcPrs.length > 0) {
    const el = calcPrs[0];
    const openTagEnd = el.selfClosing ? el.end - 2 : el.innerStart - 1;
    const openTag = workbookXml.slice(el.start, openTagEnd);
    let updatedOpenTag: string;
    if (/\bfullCalcOnLoad\s*=\s*(?:"[^"]*"|'[^']*')/.test(openTag)) {
      updatedOpenTag = openTag.replace(
        /\bfullCalcOnLoad\s*=\s*(?:"[^"]*"|'[^']*')/,
        () => 'fullCalcOnLoad="1"',
      );
    } else {
      updatedOpenTag = `${openTag} fullCalcOnLoad="1"`;
    }
    return workbookXml.slice(0, el.start) + updatedOpenTag + workbookXml.slice(openTagEnd);
  }

  const tagPrefix = getWorkbookTagPrefix(workbookXml);
  const calcTag = `<${tagPrefix}calcPr fullCalcOnLoad="1"/>`;
  const extLst = findElementsByLocalName(workbookXml, 'extLst')[0];
  if (extLst) {
    return workbookXml.slice(0, extLst.start) + calcTag + workbookXml.slice(extLst.start);
  }
  const closeTag = `</${tagPrefix}workbook>`;
  const closeIdx = workbookXml.lastIndexOf(closeTag);
  if (closeIdx !== -1) {
    return workbookXml.slice(0, closeIdx) + calcTag + workbookXml.slice(closeIdx);
  }
  return workbookXml;
}

/**
 * Rewrite formula elements inside a worksheet XML for both name renames and external link index remaps.
 */
function transformWorksheetXml(
  sheetXml: string,
  sheetIndex: number,
  targets: ResolvableNameTarget[],
  rewriteById: Map<string, NameRewriteSpec>,
  extIndexMap: Map<number, number>,
  sheetNameToIndex: Map<string, number>,
  sheetIndexToName: Map<number, string>,
  prebuiltByLowerName?: Map<string, ResolvableNameTarget[]>,
): { xml: string; formulaRewriteCount: number; extRemapCount: number } {
  const replacements: TextReplacement[] = [];
  let formulaRewriteCount = 0;
  let extRemapCount = 0;

  const transformElementInner = (
    innerStart: number,
    innerEnd: number,
    innerXml: string,
    stripLeadingEq: boolean,
  ) => {
    const decoded = decodeXmlEntities(innerXml);
    const hasLeadingEq = stripLeadingEq && decoded.startsWith('=');
    let current = hasLeadingEq ? decoded.slice(1) : decoded;
    let changed = false;

    if (rewriteById.size > 0) {
      const res = rewriteFormulaDefinedNames(
        current,
        targets,
        rewriteById,
        sheetNameToIndex,
        sheetIndex,
        sheetIndexToName,
        undefined,
        prebuiltByLowerName,
      );
      if (res.count > 0) {
        current = res.formula;
        formulaRewriteCount += res.count;
        changed = true;
      }
    }

    if (extIndexMap.size > 0) {
      const res = remapExternalLinkIndicesInFormula(current, extIndexMap);
      if (res.count > 0) {
        current = res.formula;
        extRemapCount += res.count;
        changed = true;
      }
    }

    if (changed) {
      const finalStr = hasLeadingEq ? `=${current}` : current;
      replacements.push({
        start: innerStart,
        end: innerEnd,
        replacement: encodeXmlText(finalStr),
      });
    }
  };

  // Cell <f> tags and x14/xm <xm:f> tags (inside dataValidation, conditionalFormatting, sparklines)
  // Skipping any <f> whose innerXml contains child tags ensures zero nested corruption.
  for (const fEl of findElementsByLocalName(sheetXml, 'f')) {
    if (fEl.selfClosing || !fEl.innerXml || fEl.innerXml.includes('<')) continue;
    transformElementInner(fEl.innerStart, fEl.innerEnd, fEl.innerXml, false);
  }

  // Standard DataValidation <formula1> / <formula2> (skip x14 wrappers that contain <xm:f> handled above)
  for (const tag of ['formula1', 'formula2'] as const) {
    if (!sheetXml.includes(tag)) continue;
    for (const el of findElementsByLocalName(sheetXml, tag)) {
      if (el.selfClosing || !el.innerXml || el.innerXml.includes('<')) continue;
      transformElementInner(el.innerStart, el.innerEnd, el.innerXml, true);
    }
  }

  // Standard ConditionalFormatting <formula>
  if (sheetXml.includes('conditionalFormatting')) {
    for (const el of findElementsByLocalName(sheetXml, 'formula')) {
      if (el.selfClosing || !el.innerXml || el.innerXml.includes('<')) continue;
      transformElementInner(el.innerStart, el.innerEnd, el.innerXml, false);
    }
  }

  if (replacements.length === 0) {
    return { xml: sheetXml, formulaRewriteCount: 0, extRemapCount: 0 };
  }

  return {
    xml: applyTextReplacements(sheetXml, replacements),
    formulaRewriteCount,
    extRemapCount,
  };
}

/**
 * Rewrite formula elements inside an Excel Table XML (<calculatedColumnFormula> / <totalsRowFormula>).
 */
function transformTableXml(
  tableXml: string,
  sheetIndex: number | null,
  targets: ResolvableNameTarget[],
  rewriteById: Map<string, NameRewriteSpec>,
  extIndexMap: Map<number, number>,
  sheetNameToIndex: Map<string, number>,
  sheetIndexToName: Map<number, string>,
  prebuiltByLowerName?: Map<string, ResolvableNameTarget[]>,
): { xml: string; formulaRewriteCount: number; extRemapCount: number } {
  const replacements: TextReplacement[] = [];
  let formulaRewriteCount = 0;
  let extRemapCount = 0;

  for (const tag of ['calculatedColumnFormula', 'totalsRowFormula'] as const) {
    if (!tableXml.includes(tag)) continue;
    for (const el of findElementsByLocalName(tableXml, tag)) {
      if (el.selfClosing || !el.innerXml || el.innerXml.includes('<')) continue;
      let current = decodeXmlEntities(el.innerXml);
      let changed = false;

      if (rewriteById.size > 0) {
        const res = rewriteFormulaDefinedNames(
          current,
          targets,
          rewriteById,
          sheetNameToIndex,
          sheetIndex,
          sheetIndexToName,
          undefined,
          prebuiltByLowerName,
        );
        if (res.count > 0) {
          current = res.formula;
          formulaRewriteCount += res.count;
          changed = true;
        }
      }

      if (extIndexMap.size > 0) {
        const res = remapExternalLinkIndicesInFormula(current, extIndexMap);
        if (res.count > 0) {
          current = res.formula;
          extRemapCount += res.count;
          changed = true;
        }
      }

      if (changed) {
        replacements.push({
          start: el.innerStart,
          end: el.innerEnd,
          replacement: encodeXmlText(current),
        });
      }
    }
  }

  if (replacements.length === 0) {
    return { xml: tableXml, formulaRewriteCount: 0, extRemapCount: 0 };
  }

  return {
    xml: applyTextReplacements(tableXml, replacements),
    formulaRewriteCount,
    extRemapCount,
  };
}

/**
 * Remap external link indices inside XML attributes (e.g. ctrlProps fmlaRange/fmlaLink,
 * drawing sp textlink, pivotCache worksheetSource name).
 */
function remapExternalLinksInElementAttrs(
  xml: string,
  localName: string,
  attrNames: string[],
  extIndexMap: Map<number, number>,
): { xml: string; extRemapCount: number } {
  if (extIndexMap.size === 0) return { xml, extRemapCount: 0 };
  const replacements: TextReplacement[] = [];
  let extRemapCount = 0;

  for (const el of findElementsByLocalName(xml, localName)) {
    const openEnd = el.selfClosing ? el.end : el.innerStart;
    let openTag = xml.slice(el.start, openEnd);
    let tagChanged = false;

    for (const attr of attrNames) {
      const rawVal = el.attrs[attr];
      if (!rawVal) continue;
      const res = remapExternalLinkIndicesInFormula(rawVal, extIndexMap);
      if (res.count > 0) {
        const escapedAttr = attr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const attrRegex = new RegExp(`(\\b${escapedAttr}\\s*=\\s*)(?:"[^"]*"|'[^']*')`);
        const nextOpenTag = openTag.replace(
          attrRegex,
          (_, prefix: string) => `${prefix}"${encodeXmlAttr(res.formula)}"`,
        );
        if (nextOpenTag !== openTag) {
          openTag = nextOpenTag;
          tagChanged = true;
          extRemapCount += res.count;
        }
      }
    }

    if (tagChanged) {
      replacements.push({
        start: el.start,
        end: openEnd,
        replacement: openTag,
      });
    }
  }

  if (replacements.length === 0) {
    return { xml, extRemapCount: 0 };
  }

  return {
    xml: applyTextReplacements(xml, replacements),
    extRemapCount,
  };
}

/**
 * Rewrite formula elements inside a chart XML (<c:f>).
 */
function transformChartXml(
  chartXml: string,
  targets: ResolvableNameTarget[],
  rewriteById: Map<string, NameRewriteSpec>,
  extIndexMap: Map<number, number>,
  sheetNameToIndex: Map<string, number>,
  sheetIndexToName: Map<number, string>,
  prebuiltByLowerName?: Map<string, ResolvableNameTarget[]>,
): { xml: string; formulaRewriteCount: number; extRemapCount: number } {
  const replacements: TextReplacement[] = [];
  let formulaRewriteCount = 0;
  let extRemapCount = 0;

  for (const fEl of findElementsByLocalName(chartXml, 'f')) {
    if (fEl.selfClosing || !fEl.innerXml) continue;
    let current = decodeXmlEntities(fEl.innerXml);
    let changed = false;

    if (rewriteById.size > 0) {
      const res = rewriteFormulaDefinedNames(
        current,
        targets,
        rewriteById,
        sheetNameToIndex,
        null,
        sheetIndexToName,
        undefined,
        prebuiltByLowerName,
      );
      if (res.count > 0) {
        current = res.formula;
        formulaRewriteCount += res.count;
        changed = true;
      }
    }

    if (extIndexMap.size > 0) {
      const res = remapExternalLinkIndicesInFormula(current, extIndexMap);
      if (res.count > 0) {
        current = res.formula;
        extRemapCount += res.count;
        changed = true;
      }
    }

    if (changed) {
      replacements.push({
        start: fEl.innerStart,
        end: fEl.innerEnd,
        replacement: encodeXmlText(current),
      });
    }
  }

  if (replacements.length === 0) {
    return { xml: chartXml, formulaRewriteCount: 0, extRemapCount: 0 };
  }

  return {
    xml: applyTextReplacements(chartXml, replacements),
    formulaRewriteCount,
    extRemapCount,
  };
}

/**
 * Collect all 1-based external link indices still referenced anywhere in the workbook
 * (after applying the updated defined name drafts).
 */
function collectUsedExternalLinkIndices(
  files: Record<string, Uint8Array>,
  sheetPaths: string[],
  drafts: DefinedNameDraft[],
): Set<number> {
  const used = new Set<number>();

  const scanFormula = (formula: string) => {
    const ext = extractExternalRefs(formula);
    for (const idx of ext.indices) used.add(idx);
  };

  // 1. Draft defined names
  for (const d of drafts) {
    scanFormula(d.refersTo);
  }

  // 2. Worksheet XMLs
  for (const sheetPath of sheetPaths) {
    const bytes = files[sheetPath];
    if (!bytes) continue;
    const xml = decodeUtf8(bytes);
    for (const tag of ['f', 'formula1', 'formula2', 'formula'] as const) {
      if (!xml.includes(tag)) continue;
      for (const el of findElementsByLocalName(xml, tag)) {
        if (el.selfClosing || !el.innerXml) continue;
        scanFormula(decodeXmlEntities(el.innerXml));
      }
    }
  }

  // 2b. Excel Tables
  for (const p of Object.keys(files)) {
    if (!/^xl\/tables\/table\d+\.xml$/i.test(p)) continue;
    const xml = decodeUtf8(files[p]);
    for (const tag of ['calculatedColumnFormula', 'totalsRowFormula'] as const) {
      if (!xml.includes(tag)) continue;
      for (const el of findElementsByLocalName(xml, tag)) {
        if (el.selfClosing || !el.innerXml) continue;
        scanFormula(decodeXmlEntities(el.innerXml));
      }
    }
  }

  // 3. Chart XMLs (chart*.xml and Excel 2016+ chartEx*.xml)
  for (const p of Object.keys(files)) {
    if (!/^xl\/charts\/chart(?:ex)?\d+\.xml$/i.test(p)) continue;
    const xml = decodeUtf8(files[p]);
    for (const el of findElementsByLocalName(xml, 'f')) {
      if (el.selfClosing || !el.innerXml) continue;
      scanFormula(decodeXmlEntities(el.innerXml));
    }
  }

  // 4. Form controls & drawing textlink
  for (const p of Object.keys(files)) {
    if (/^xl\/ctrlProps\/ctrlProp\d+\.xml$/i.test(p)) {
      const xml = decodeUtf8(files[p]);
      for (const el of findElementsByLocalName(xml, 'formControlPr')) {
        if (el.attrs['fmlaRange']) scanFormula(el.attrs['fmlaRange']);
        if (el.attrs['fmlaLink']) scanFormula(el.attrs['fmlaLink']);
      }
    } else if (/^xl\/drawings\/drawing\d+\.xml$/i.test(p)) {
      const xml = decodeUtf8(files[p]);
      if (xml.includes('textlink')) {
        for (const sp of findElementsByLocalName(xml, 'sp')) {
          if (sp.attrs['textlink']) scanFormula(sp.attrs['textlink']);
        }
      }
    }
  }

  // 5. PivotCache definitions
  for (const p of Object.keys(files)) {
    if (!/^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i.test(p)) continue;
    const xml = decodeUtf8(files[p]);
    for (const el of findElementsByLocalName(xml, 'worksheetSource')) {
      if (el.attrs['name']) scanFormula(el.attrs['name']);
    }
  }

  return used;
}

/**
 * Remove orphaned externalLink registrations from workbook.xml, workbook.xml.rels,
 * [Content_Types].xml, and the ZIP entries themselves.
 */
function removeOrphanExternalLinksFromArchive(
  files: Record<string, Uint8Array>,
  workbookXml: string,
  externalLinks: Array<{ index: number; rId: string; path: string }>,
  removedIndices: Set<number>,
): { workbookXml: string; modifiedPaths: Set<string> } {
  const modifiedPaths = new Set<string>();
  const removedRIds = new Set<string>();
  const removedPartNames = new Set<string>();

  for (const link of externalLinks) {
    if (!removedIndices.has(link.index)) continue;
    if (link.rId) removedRIds.add(link.rId);
    if (link.path) {
      removedPartNames.add(`/${link.path.replace(/^\/+/, '')}`);
      delete files[link.path];
      // Also delete accompanying _rels/externalLinkN.xml.rels if present
      const lastSlash = link.path.lastIndexOf('/');
      const dir = lastSlash >= 0 ? link.path.slice(0, lastSlash) : '';
      const base = lastSlash >= 0 ? link.path.slice(lastSlash + 1) : link.path;
      const extRelsPath = dir ? `${dir}/_rels/${base}.rels` : `_rels/${base}.rels`;
      if (files[extRelsPath]) {
        delete files[extRelsPath];
      }
    }
  }

  // 1. Update <externalReferences> in xl/workbook.xml
  let nextWorkbookXml = workbookXml;
  const tagPrefix = getWorkbookTagPrefix(nextWorkbookXml);
  const extRefsBlocks = findElementsByLocalName(nextWorkbookXml, 'externalReferences');
  if (extRefsBlocks.length > 0) {
    const block = extRefsBlocks[0];
    const children = findElementsByLocalName(block.innerXml, 'externalReference');
    const kept = children.filter((child) => {
      const rId = child.attrs['r:id'] ?? child.attrs['id'] ?? '';
      return !removedRIds.has(rId);
    });
    const extRefsTag = `${tagPrefix}externalReferences`;
    const replacement =
      kept.length > 0
        ? `<${extRefsTag}>${kept
            .map((k) => block.innerXml.slice(k.start, k.end))
            .join('')}</${extRefsTag}>`
        : '';
    nextWorkbookXml =
      nextWorkbookXml.slice(0, block.start) + replacement + nextWorkbookXml.slice(block.end);
    modifiedPaths.add('xl/workbook.xml');
  }

  // 2. Remove corresponding <Relationship> from xl/_rels/workbook.xml.rels
  const wbRelsPath = findArchiveKey(files, 'xl/_rels/workbook.xml.rels');
  if (wbRelsPath && removedRIds.size > 0) {
    const relsXml = decodeUtf8(files[wbRelsPath]);
    const relEls = findElementsByLocalName(relsXml, 'Relationship');
    const removals: TextReplacement[] = [];
    for (const rel of relEls) {
      if (removedRIds.has(rel.attrs['Id'] ?? '')) {
        removals.push({ start: rel.start, end: rel.end, replacement: '' });
      }
    }
    if (removals.length > 0) {
      files[wbRelsPath] = utf8Encoder.encode(applyTextReplacements(relsXml, removals));
      modifiedPaths.add(wbRelsPath);
    }
  }

  // 3. Remove corresponding <Override> from [Content_Types].xml (case-insensitive PartName match)
  const ctPath = findArchiveKey(files, '[Content_Types].xml');
  if (ctPath && removedPartNames.size > 0) {
    const removedPartNamesLower = new Set(Array.from(removedPartNames, (p) => p.toLowerCase()));
    const ctXml = decodeUtf8(files[ctPath]);
    const overrides = findElementsByLocalName(ctXml, 'Override');
    const removals: TextReplacement[] = [];
    for (const ov of overrides) {
      const partName = ov.attrs['PartName'] ?? '';
      if (removedPartNamesLower.has(partName.toLowerCase())) {
        removals.push({ start: ov.start, end: ov.end, replacement: '' });
      }
    }
    if (removals.length > 0) {
      files[ctPath] = utf8Encoder.encode(applyTextReplacements(ctXml, removals));
      modifiedPaths.add(ctPath);
    }
  }

  return { workbookXml: nextWorkbookXml, modifiedPaths };
}

/**
 * Surgically apply a WritePlan to the original workbook bytes and return a new lossless ZIP archive.
 * Untouched entries (styles, themes, media, vbaProject.bin, pivot caches, etc.) are preserved byte-for-byte.
 */
export function writeWorkbookChanges(originalBytes: Uint8Array, plan: WritePlan): WriteResult {
  const files = unpackOoxmlArchive(originalBytes);
  const meta = parseWorkbookMetadata(files);

  const sheetNameToIndex = new Map<string, number>();
  const sheetIndexToName = new Map<number, string>();
  for (const s of meta.sheets) {
    sheetNameToIndex.set(s.name.toLowerCase(), s.index);
    sheetIndexToName.set(s.index, s.name);
  }

  // Track original entries to compute diff stats and rename/scope-change map
  const originalById = new Map(meta.rawDefinedNames.map((n) => [n.id, n]));
  const targets: ResolvableNameTarget[] = meta.rawDefinedNames.map((n) => ({
    id: n.id,
    name: n.name,
    localSheetId: n.localSheetId,
  }));

  const rewriteById = new Map<string, NameRewriteSpec>();
  const keptOriginalIds = new Set<string>();
  let addedCount = 0;
  let modifiedCount = 0;
  let renamedCount = 0;

  for (const draft of plan.drafts) {
    const orig = originalById.get(draft.id);
    if (!orig) {
      addedCount++;
      continue;
    }
    keptOriginalIds.add(orig.id);
    const nameChanged = orig.name !== draft.name;
    const scopeChanged = orig.localSheetId !== draft.localSheetId;
    if (nameChanged) {
      renamedCount++;
    }
    if (nameChanged || scopeChanged) {
      rewriteById.set(orig.id, {
        newName: draft.name,
        scopeChanged,
        oldLocalSheetId: orig.localSheetId,
        newLocalSheetId: draft.localSheetId,
      });
    }
    if (
      nameChanged ||
      orig.refersTo !== draft.refersTo ||
      scopeChanged ||
      orig.hidden !== draft.hidden ||
      orig.comment !== draft.comment
    ) {
      modifiedCount++;
    }
  }

  const removedCount = meta.rawDefinedNames.length - keptOriginalIds.size;

  // Register Inline Replacement targets for deleted names requested to be inlined
  const inlineSet = new Set(plan.inlineDeletedIds ?? []);
  const inlineTargets: Array<{ id: string; localSheetId: number | null }> = [];
  let inlinedCount = 0;
  for (const orig of meta.rawDefinedNames) {
    if (!keptOriginalIds.has(orig.id) && inlineSet.has(orig.id)) {
      rewriteById.set(orig.id, {
        newName: orig.name,
        inlineFormula: orig.refersTo,
      });
      inlineTargets.push({ id: orig.id, localSheetId: orig.localSheetId });
      inlinedCount++;
    }
  }

  const targetsByLowerName = buildTargetsByLowerName(targets);

  // Topologically expand chained inline-deleted names (e.g. A depends on B and both are inlined,
  // or A references a renamed/scope-changed name C). Bounded passes prevent cycles from looping.
  if (inlineTargets.length > 0 && rewriteById.size > 0) {
    const maxPasses = Math.min(inlineTargets.length + 1, 16);
    for (let pass = 0; pass < maxPasses; pass++) {
      let anyExpanded = false;
      for (const item of inlineTargets) {
        const spec = rewriteById.get(item.id);
        if (!spec?.inlineFormula) continue;
        const res = rewriteFormulaDefinedNames(
          spec.inlineFormula,
          targets,
          rewriteById,
          sheetNameToIndex,
          item.localSheetId,
          sheetIndexToName,
          item.id,
          targetsByLowerName,
        );
        if (res.count > 0 && res.formula !== spec.inlineFormula) {
          spec.inlineFormula = res.formula;
          anyExpanded = true;
        }
      }
      if (!anyExpanded) break;
    }
  }

  // Check for pivotTable warnings if any renamed, scope-changed, inlined, or deleted target is used by a PivotTable
  const pivotWarnings: WriteSummary['pivotWarnings'] = [];
  if (rewriteById.size > 0 || removedCount > 0) {
    const pivotPaths = Object.keys(files).filter((p) =>
      /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i.test(p),
    );
    for (const pivotPath of pivotPaths) {
      const pivotXml = decodeUtf8(files[pivotPath]);
      const sources = findElementsByLocalName(pivotXml, 'worksheetSource');
      for (const src of sources) {
        const sourceName = src.attrs['name'];
        if (!sourceName) continue;
        const sourceSheet = src.attrs['sheet'];
        const sheetIdx = sourceSheet
          ? (sheetNameToIndex.get(sourceSheet.toLowerCase()) ?? null)
          : null;
        const lower = sourceName.toLowerCase();
        const matched =
          (sheetIdx !== null
            ? targets.find((t) => t.name.toLowerCase() === lower && t.localSheetId === sheetIdx)
            : undefined) ??
          targets.find((t) => t.name.toLowerCase() === lower && t.localSheetId === null);

        if (!matched) continue;
        const spec = rewriteById.get(matched.id);
        const wasDeleted = !keptOriginalIds.has(matched.id);
        const needsWarning =
          wasDeleted ||
          (spec !== undefined &&
            (spec.newName !== matched.name ||
              spec.scopeChanged ||
              spec.inlineFormula !== undefined));
        if (needsWarning) {
          pivotWarnings.push({
            oldName: matched.name,
            newName: wasDeleted ? '' : (spec?.newName ?? matched.name),
            filePath: pivotPath,
            location: pivotPath.split('/').pop() ?? pivotPath,
          });
        }
      }
    }
  }

  // Clone drafts so we can rewrite formulas inside definedNames themselves.
  // Use the original localSheetId when resolving unqualified refs inside a name whose scope changed,
  // and skip self-matching via skipTargetId.
  const workingDrafts: DefinedNameDraft[] = plan.drafts.map((d) => ({ ...d }));
  let rewrittenFormulaCount = 0;

  if (rewriteById.size > 0) {
    for (const draft of workingDrafts) {
      const orig = originalById.get(draft.id);
      const evalSheetId = orig ? orig.localSheetId : draft.localSheetId;
      const res = rewriteFormulaDefinedNames(
        draft.refersTo,
        targets,
        rewriteById,
        sheetNameToIndex,
        evalSheetId,
        sheetIndexToName,
        orig?.id,
        targetsByLowerName,
      );
      if (res.count > 0) {
        draft.refersTo = res.formula;
        rewrittenFormulaCount += res.count;
      }
    }
  }

  const modifiedFiles = new Set<string>();
  const emptyExtMap = new Map<number, number>();
  const tableToSheet = buildTableToSheetMap(files, meta.sheets);
  const chartPaths = Object.keys(files).filter((p) =>
    /^xl\/charts\/chart(?:ex)?\d+\.xml$/i.test(p),
  );
  const tablePaths = Object.keys(files).filter((p) => /^xl\/tables\/table\d+\.xml$/i.test(p));

  // Pass 1: Rewrite worksheet, table, and chart formulas for name renames, scope changes,
  // and inline replacements BEFORE computing orphan external links (so newly inlined external refs are kept!).
  if (rewriteById.size > 0) {
    for (const sheet of meta.sheets) {
      if (!sheet.path || !files[sheet.path]) continue;
      const xml = decodeUtf8(files[sheet.path]);
      const res = transformWorksheetXml(
        xml,
        sheet.index,
        targets,
        rewriteById,
        emptyExtMap,
        sheetNameToIndex,
        sheetIndexToName,
        targetsByLowerName,
      );
      if (res.formulaRewriteCount > 0) {
        files[sheet.path] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(sheet.path);
        rewrittenFormulaCount += res.formulaRewriteCount;
      }
    }

    for (const tablePath of tablePaths) {
      const ownerSheet = tableToSheet.get(tablePath.toLowerCase());
      const xml = decodeUtf8(files[tablePath]);
      const res = transformTableXml(
        xml,
        ownerSheet ? ownerSheet.index : null,
        targets,
        rewriteById,
        emptyExtMap,
        sheetNameToIndex,
        sheetIndexToName,
        targetsByLowerName,
      );
      if (res.formulaRewriteCount > 0) {
        files[tablePath] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(tablePath);
        rewrittenFormulaCount += res.formulaRewriteCount;
      }
    }

    for (const chartPath of chartPaths) {
      const xml = decodeUtf8(files[chartPath]);
      const res = transformChartXml(
        xml,
        targets,
        rewriteById,
        emptyExtMap,
        sheetNameToIndex,
        sheetIndexToName,
        targetsByLowerName,
      );
      if (res.formulaRewriteCount > 0) {
        files[chartPath] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(chartPath);
        rewrittenFormulaCount += res.formulaRewriteCount;
      }
    }
  }

  // Determine orphan external links and index remap on the ALREADY-rewritten workbook state
  const removedExternalIndices = new Set<number>();
  const extIndexMap = new Map<number, number>();

  if (plan.removeOrphanExternalLinks && meta.externalLinks.length > 0) {
    const sheetPaths = meta.sheets.map((s) => s.path).filter(Boolean);
    const usedIndices = collectUsedExternalLinkIndices(files, sheetPaths, workingDrafts);

    let nextIdx = 1;
    for (const link of meta.externalLinks) {
      if (!usedIndices.has(link.index)) {
        removedExternalIndices.add(link.index);
      } else {
        if (nextIdx !== link.index) {
          extIndexMap.set(link.index, nextIdx);
        }
        nextIdx++;
      }
    }
  }

  // Pass 2: Remap surviving external link indices across all parts if any earlier link was removed
  let remappedExternalLinkCount = 0;
  if (extIndexMap.size > 0) {
    const emptyRewriteMap = new Map<string, NameRewriteSpec>();

    for (const draft of workingDrafts) {
      const res = remapExternalLinkIndicesInFormula(draft.refersTo, extIndexMap);
      if (res.count > 0) {
        draft.refersTo = res.formula;
        remappedExternalLinkCount += res.count;
      }
    }

    for (const sheet of meta.sheets) {
      if (!sheet.path || !files[sheet.path]) continue;
      const xml = decodeUtf8(files[sheet.path]);
      const res = transformWorksheetXml(
        xml,
        sheet.index,
        targets,
        emptyRewriteMap,
        extIndexMap,
        sheetNameToIndex,
        sheetIndexToName,
      );
      if (res.extRemapCount > 0) {
        files[sheet.path] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(sheet.path);
        remappedExternalLinkCount += res.extRemapCount;
      }
    }

    for (const tablePath of tablePaths) {
      const ownerSheet = tableToSheet.get(tablePath.toLowerCase());
      const xml = decodeUtf8(files[tablePath]);
      const res = transformTableXml(
        xml,
        ownerSheet ? ownerSheet.index : null,
        targets,
        emptyRewriteMap,
        extIndexMap,
        sheetNameToIndex,
        sheetIndexToName,
      );
      if (res.extRemapCount > 0) {
        files[tablePath] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(tablePath);
        remappedExternalLinkCount += res.extRemapCount;
      }
    }

    for (const chartPath of chartPaths) {
      const xml = decodeUtf8(files[chartPath]);
      const res = transformChartXml(
        xml,
        targets,
        emptyRewriteMap,
        extIndexMap,
        sheetNameToIndex,
        sheetIndexToName,
      );
      if (res.extRemapCount > 0) {
        files[chartPath] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(chartPath);
        remappedExternalLinkCount += res.extRemapCount;
      }
    }

    // Also remap external indices inside ctrlProps, drawings textlink, and pivotCache worksheetSource
    for (const p of Object.keys(files)) {
      if (/^xl\/ctrlProps\/ctrlProp\d+\.xml$/i.test(p)) {
        const res = remapExternalLinksInElementAttrs(
          decodeUtf8(files[p]),
          'formControlPr',
          ['fmlaRange', 'fmlaLink'],
          extIndexMap,
        );
        if (res.extRemapCount > 0) {
          files[p] = utf8Encoder.encode(res.xml);
          modifiedFiles.add(p);
          remappedExternalLinkCount += res.extRemapCount;
        }
      } else if (/^xl\/drawings\/drawing\d+\.xml$/i.test(p)) {
        const xml = decodeUtf8(files[p]);
        if (xml.includes('textlink')) {
          const res = remapExternalLinksInElementAttrs(xml, 'sp', ['textlink'], extIndexMap);
          if (res.extRemapCount > 0) {
            files[p] = utf8Encoder.encode(res.xml);
            modifiedFiles.add(p);
            remappedExternalLinkCount += res.extRemapCount;
          }
        }
      } else if (/^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i.test(p)) {
        const res = remapExternalLinksInElementAttrs(
          decodeUtf8(files[p]),
          'worksheetSource',
          ['name'],
          extIndexMap,
        );
        if (res.extRemapCount > 0) {
          files[p] = utf8Encoder.encode(res.xml);
          modifiedFiles.add(p);
          remappedExternalLinkCount += res.extRemapCount;
        }
      }
    }
  }

  // Update xl/workbook.xml (<definedNames>, <externalReferences>, <calcPr>)
  const wbKey = findArchiveKey(files, 'xl/workbook.xml') ?? 'xl/workbook.xml';
  let workbookXml = decodeUtf8(files[wbKey]);
  workbookXml = updateWorkbookDefinedNames(workbookXml, workingDrafts);
  modifiedFiles.add(wbKey);

  if (removedExternalIndices.size > 0) {
    const extRes = removeOrphanExternalLinksFromArchive(
      files,
      workbookXml,
      meta.externalLinks,
      removedExternalIndices,
    );
    workbookXml = extRes.workbookXml;
    for (const p of extRes.modifiedPaths) {
      modifiedFiles.add(p);
    }
  }

  const shouldSetFullCalc =
    renamedCount > 0 ||
    inlinedCount > 0 ||
    rewrittenFormulaCount > 0 ||
    remappedExternalLinkCount > 0 ||
    modifiedCount > 0;
  if (shouldSetFullCalc) {
    workbookXml = ensureFullCalcOnLoad(workbookXml);
  }

  files[wbKey] = utf8Encoder.encode(workbookXml);

  // Repack ZIP preserving all untouched entries byte-for-byte (level 0 for pre-compressed media)
  const outBytes = zipOoxmlArchive(files);

  return {
    bytes: outBytes,
    summary: {
      originalNameCount: meta.rawDefinedNames.length,
      finalNameCount: workingDrafts.length,
      addedCount,
      removedCount,
      inlinedCount,
      modifiedCount,
      renamedCount,
      rewrittenFormulaCount,
      rewrittenFileCount: modifiedFiles.size,
      removedExternalLinkCount: removedExternalIndices.size,
      remappedExternalLinkCount,
      pivotWarnings,
      setFullCalcOnLoad: shouldSetFullCalc,
    },
  };
}
