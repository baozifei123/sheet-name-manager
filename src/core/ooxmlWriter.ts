import { zipSync } from 'fflate';
import {
  extractExternalRefs,
  remapExternalLinkIndicesInFormula,
  rewriteFormulaDefinedNames,
  type NameRewriteSpec,
  type ResolvableNameTarget,
} from './formulaTokenizer';
import { decodeUtf8, parseWorkbookMetadata, unpackOoxmlArchive } from './ooxmlParser';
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

function serializeDefinedNameElement(draft: DefinedNameDraft): string {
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
  return `<definedName ${attrs.join(' ')}>${encodeXmlText(body)}</definedName>`;
}

/**
 * Surgically replace, remove, or insert <definedNames> in xl/workbook.xml while keeping
 * all other elements, namespaces, and formatting intact.
 */
function updateWorkbookDefinedNames(workbookXml: string, drafts: DefinedNameDraft[]): string {
  const existingBlocks = findElementsByLocalName(workbookXml, 'definedNames');
  const newBlock =
    drafts.length > 0
      ? `<definedNames>${drafts.map(serializeDefinedNameElement).join('')}</definedNames>`
      : '';

  if (existingBlocks.length > 0) {
    const block = existingBlocks[0];
    return workbookXml.slice(0, block.start) + newBlock + workbookXml.slice(block.end);
  }

  if (!newBlock) {
    return workbookXml;
  }

  // Insert in OOXML schema-valid position: before <calcPr, <oleSize, <customWorkbookViews,
  // <pivotCaches, <extLst, or </workbook>
  const insertBeforeAnchors = [
    '<calcPr',
    '<oleSize',
    '<customWorkbookViews',
    '<pivotCaches',
    '<smartTagPr',
    '<webPublishing',
    '<fileRecoveryPr',
    '<extLst',
    '</workbook>',
  ];
  for (const anchor of insertBeforeAnchors) {
    const idx = workbookXml.indexOf(anchor);
    if (idx !== -1) {
      return workbookXml.slice(0, idx) + newBlock + workbookXml.slice(idx);
    }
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
        'fullCalcOnLoad="1"',
      );
    } else {
      updatedOpenTag = `${openTag} fullCalcOnLoad="1"`;
    }
    return workbookXml.slice(0, el.start) + updatedOpenTag + workbookXml.slice(openTagEnd);
  }

  const insertBeforeAnchors = ['<extLst', '</workbook>'];
  for (const anchor of insertBeforeAnchors) {
    const idx = workbookXml.indexOf(anchor);
    if (idx !== -1) {
      return workbookXml.slice(0, idx) + '<calcPr fullCalcOnLoad="1"/>' + workbookXml.slice(idx);
    }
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
 * Rewrite formula elements inside a chart XML (<c:f>).
 */
function transformChartXml(
  chartXml: string,
  targets: ResolvableNameTarget[],
  rewriteById: Map<string, NameRewriteSpec>,
  extIndexMap: Map<number, number>,
  sheetNameToIndex: Map<string, number>,
  sheetIndexToName: Map<number, string>,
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
  const extRefsBlocks = findElementsByLocalName(nextWorkbookXml, 'externalReferences');
  if (extRefsBlocks.length > 0) {
    const block = extRefsBlocks[0];
    const children = findElementsByLocalName(block.innerXml, 'externalReference');
    const kept = children.filter((child) => {
      const rId = child.attrs['r:id'] ?? child.attrs['id'] ?? '';
      return !removedRIds.has(rId);
    });
    const replacement =
      kept.length > 0
        ? `<externalReferences>${kept
            .map((k) => block.innerXml.slice(k.start, k.end))
            .join('')}</externalReferences>`
        : '';
    nextWorkbookXml =
      nextWorkbookXml.slice(0, block.start) + replacement + nextWorkbookXml.slice(block.end);
    modifiedPaths.add('xl/workbook.xml');
  }

  // 2. Remove corresponding <Relationship> from xl/_rels/workbook.xml.rels
  const wbRelsPath = 'xl/_rels/workbook.xml.rels';
  if (files[wbRelsPath] && removedRIds.size > 0) {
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

  // 3. Remove corresponding <Override> from [Content_Types].xml
  const ctPath = '[Content_Types].xml';
  if (files[ctPath] && removedPartNames.size > 0) {
    const ctXml = decodeUtf8(files[ctPath]);
    const overrides = findElementsByLocalName(ctXml, 'Override');
    const removals: TextReplacement[] = [];
    for (const ov of overrides) {
      const partName = ov.attrs['PartName'] ?? '';
      if (removedPartNames.has(partName)) {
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
  let inlinedCount = 0;
  for (const orig of meta.rawDefinedNames) {
    if (!keptOriginalIds.has(orig.id) && inlineSet.has(orig.id)) {
      rewriteById.set(orig.id, {
        newName: orig.name,
        inlineFormula: orig.refersTo,
      });
      inlinedCount++;
    }
  }

  // Check for pivotTable warnings if any renamed target is used by a PivotTable
  const pivotWarnings: WriteSummary['pivotWarnings'] = [];
  if (rewriteById.size > 0) {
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

        const spec = matched ? rewriteById.get(matched.id) : undefined;
        if (matched && spec && spec.newName !== matched.name) {
          pivotWarnings.push({
            oldName: matched.name,
            newName: spec.newName,
            filePath: pivotPath,
            location: pivotPath.split('/').pop() ?? pivotPath,
          });
        }
      }
    }
  }

  // Clone drafts so we can rewrite formulas inside definedNames themselves
  const workingDrafts: DefinedNameDraft[] = plan.drafts.map((d) => ({ ...d }));
  let rewrittenFormulaCount = 0;

  if (rewriteById.size > 0) {
    for (const draft of workingDrafts) {
      const res = rewriteFormulaDefinedNames(
        draft.refersTo,
        targets,
        rewriteById,
        sheetNameToIndex,
        draft.localSheetId,
        sheetIndexToName,
      );
      if (res.count > 0) {
        draft.refersTo = res.formula;
        rewrittenFormulaCount += res.count;
      }
    }
  }

  // Determine orphan external links and index remap (if enabled)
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

  // Remap external link indices inside working drafts if needed
  let remappedExternalLinkCount = 0;
  if (extIndexMap.size > 0) {
    for (const draft of workingDrafts) {
      const res = remapExternalLinkIndicesInFormula(draft.refersTo, extIndexMap);
      if (res.count > 0) {
        draft.refersTo = res.formula;
        remappedExternalLinkCount += res.count;
      }
    }
  }

  const modifiedFiles = new Set<string>();

  // Rewrite worksheet XMLs & chart XMLs when renaming, changing scope, or remapping external links
  if (rewriteById.size > 0 || extIndexMap.size > 0) {
    for (const sheet of meta.sheets) {
      if (!sheet.path || !files[sheet.path]) continue;
      const xml = decodeUtf8(files[sheet.path]);
      const res = transformWorksheetXml(
        xml,
        sheet.index,
        targets,
        rewriteById,
        extIndexMap,
        sheetNameToIndex,
        sheetIndexToName,
      );
      if (res.formulaRewriteCount > 0 || res.extRemapCount > 0) {
        files[sheet.path] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(sheet.path);
        rewrittenFormulaCount += res.formulaRewriteCount;
        remappedExternalLinkCount += res.extRemapCount;
      }
    }

    const chartPaths = Object.keys(files).filter((p) =>
      /^xl\/charts\/chart(?:ex)?\d+\.xml$/i.test(p),
    );
    for (const chartPath of chartPaths) {
      const xml = decodeUtf8(files[chartPath]);
      const res = transformChartXml(
        xml,
        targets,
        rewriteById,
        extIndexMap,
        sheetNameToIndex,
        sheetIndexToName,
      );
      if (res.formulaRewriteCount > 0 || res.extRemapCount > 0) {
        files[chartPath] = utf8Encoder.encode(res.xml);
        modifiedFiles.add(chartPath);
        rewrittenFormulaCount += res.formulaRewriteCount;
        remappedExternalLinkCount += res.extRemapCount;
      }
    }
  }

  // Update xl/workbook.xml (<definedNames>, <externalReferences>, <calcPr>)
  let workbookXml = decodeUtf8(files['xl/workbook.xml']);
  workbookXml = updateWorkbookDefinedNames(workbookXml, workingDrafts);
  modifiedFiles.add('xl/workbook.xml');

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

  files['xl/workbook.xml'] = utf8Encoder.encode(workbookXml);

  // Repack ZIP preserving all untouched entries byte-for-byte
  const outBytes = zipSync(files, { level: 6 });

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
