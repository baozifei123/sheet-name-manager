import { zipOoxmlArchive } from '../ooxmlZip';
import { decodeUtf8 } from '../ooxmlParser';
import {
  applyTextReplacements,
  encodeXmlAttr,
  encodeXmlText,
  parseAttributes,
  type TextReplacement,
} from '../xml';
import {
  findBookmarkSpansInXml,
  getStoryPartPaths,
  isSafeEditableBookmarkSpan,
  unpackDocxArchive,
} from './docxParser';
import { rewriteFieldInstruction, scanComplexFieldsInXml } from './fieldParser';
import type { DocxWritePlan, DocxWriteResult } from './types';

const utf8Encoder = new TextEncoder();

/**
 * Find the start offset of the nearest enclosing <w:p> opening tag (not <w:pPr>/<w:proofErr>/<w:pict>).
 */
function findNearestParagraphStart(partXml: string, beforeOffset: number): number {
  const prefix = partXml.slice(0, beforeOffset);
  const pOpenRegex = /<w:p(?=[\s>])/g;
  let lastIdx = -1;
  let m: RegExpExecArray | null;
  while ((m = pOpenRegex.exec(prefix)) !== null) {
    lastIdx = m.index;
  }
  return lastIdx;
}

/**
 * Extract the first <w:rPr>...</w:rPr> inside a bookmark slice (or look back in the enclosing
 * paragraph for an empty bookmark) so replacement text inherits original font, size, and color.
 */
function findInheritedRunProps(partXml: string, startTagStart: number, innerSlice: string): string {
  const innerMatch = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(innerSlice);
  if (innerMatch) return innerMatch[0];

  // Fallback: look back within the same <w:p> paragraph for the nearest preceding <w:rPr>
  const pStart = findNearestParagraphStart(partXml, startTagStart);
  if (pStart !== -1) {
    const beforeSlice = partXml.slice(pStart, startTagStart);
    const allRPr = beforeSlice.match(/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/g);
    if (allRPr && allRPr.length > 0) {
      return allRPr[allRPr.length - 1];
    }
  }
  return '';
}

function buildReplacementRunsXml(newText: string, inheritedRPr: string): string {
  if (!newText) return '';
  // Support explicit line breaks via <w:br/> within a single paragraph
  const lines = newText.split(/\r?\n/);
  const inner = lines
    .map((line, idx) => {
      const textTag = `<w:t xml:space="preserve">${encodeXmlText(line)}</w:t>`;
      return idx === 0 ? textTag : `<w:br/>${textTag}`;
    })
    .join('');
  return `<w:r>${inheritedRPr}${inner}</w:r>`;
}

/**
 * Rewrite <w:hyperlink w:anchor>, <w:fldSimple w:instr>, and complex field <w:instrText>
 * references inside a single Word XML part.
 */
function rewriteBookmarkReferencesInPart(
  xml: string,
  renameMapLower: Map<string, string>,
): { xml: string; count: number } {
  if (renameMapLower.size === 0) return { xml, count: 0 };

  const replacements: TextReplacement[] = [];
  let count = 0;

  // 1. <w:hyperlink w:anchor="...">
  if (xml.includes('hyperlink')) {
    const hlRegex = /<w:hyperlink\b([^>]*?)>/g;
    let m: RegExpExecArray | null;
    while ((m = hlRegex.exec(xml)) !== null) {
      const attrs = parseAttributes(m[1]);
      const anchor = attrs['w:anchor'] ?? attrs['anchor'];
      if (!anchor) continue;
      const next = renameMapLower.get(anchor.toLowerCase());
      if (!next || next === anchor) continue;

      const updatedTag = m[0].replace(
        /(\b(?:w:)?anchor\s*=\s*)(?:"[^"]*"|'[^']*')/,
        (_, prefix: string) => `${prefix}"${encodeXmlAttr(next)}"`,
      );
      if (updatedTag !== m[0]) {
        replacements.push({
          start: m.index,
          end: m.index + m[0].length,
          replacement: updatedTag,
        });
        count++;
      }
    }
  }

  // 2. <w:fldSimple w:instr="...">
  if (xml.includes('fldSimple')) {
    const fsRegex = /<w:fldSimple\b([^>]*?)>/g;
    let m: RegExpExecArray | null;
    while ((m = fsRegex.exec(xml)) !== null) {
      const attrs = parseAttributes(m[1]);
      const instr = attrs['w:instr'] ?? attrs['instr'];
      if (!instr) continue;
      const res = rewriteFieldInstruction(instr, renameMapLower);
      if (!res.changed) continue;
      const updatedTag = m[0].replace(
        /(\b(?:w:)?instr\s*=\s*)(?:"[^"]*"|'[^']*')/,
        (_, prefix: string) => `${prefix}"${encodeXmlAttr(res.instruction)}"`,
      );
      if (updatedTag !== m[0]) {
        replacements.push({
          start: m.index,
          end: m.index + m[0].length,
          replacement: updatedTag,
        });
        count++;
      }
    }
  }

  // 3. Complex fields: write updated instruction into first <w:instrText>, clear trailing fragments
  const complexFields = scanComplexFieldsInXml(xml);
  for (const cf of complexFields) {
    const res = rewriteFieldInstruction(cf.instruction, renameMapLower);
    if (!res.changed) continue;
    const first = cf.instrSpans[0];
    replacements.push({
      start: first.tagStart,
      end: first.tagEnd,
      replacement: `<w:instrText xml:space="preserve">${encodeXmlText(res.instruction)}</w:instrText>`,
    });
    for (let i = 1; i < cf.instrSpans.length; i++) {
      const rest = cf.instrSpans[i];
      replacements.push({
        start: rest.innerStart,
        end: rest.innerEnd,
        replacement: '',
      });
    }
    count++;
  }

  if (replacements.length === 0) {
    return { xml, count: 0 };
  }

  return {
    xml: applyTextReplacements(xml, replacements),
    count,
  };
}

/**
 * Ensure <w:updateFields w:val="true"/> is present in word/settings.xml so Word/WPS
 * automatically refreshes REF / PAGEREF display values upon opening.
 */
function ensureUpdateFieldsInSettings(settingsXml: string): string {
  const existingRegex = /<w:updateFields\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/w:updateFields>)/;
  if (existingRegex.test(settingsXml)) {
    return settingsXml.replace(existingRegex, () => '<w:updateFields w:val="true"/>');
  }
  const closeIdx = settingsXml.lastIndexOf('</w:settings>');
  if (closeIdx !== -1) {
    return (
      settingsXml.slice(0, closeIdx) +
      '<w:updateFields w:val="true"/>' +
      settingsXml.slice(closeIdx)
    );
  }
  return settingsXml;
}

/**
 * Surgically apply a DocxWritePlan to the original .docx/.docm bytes.
 * Untouched ZIP entries (styles, numbering, media, vbaProject.bin) are copied byte-for-byte.
 */
export function writeDocxChanges(originalBytes: Uint8Array, plan: DocxWritePlan): DocxWriteResult {
  const files = unpackDocxArchive(originalBytes);
  const partPaths = getStoryPartPaths(files);

  // Index drafts by (partPath, xmlId, originalName)
  const draftByKey = new Map<string, (typeof plan.drafts)[number]>();
  const renameMapLower = new Map<string, string>();
  let renamedCount = 0;
  let textFilledCount = 0;

  for (const d of plan.drafts) {
    draftByKey.set(`${d.partPath}::${d.xmlId}::${d.originalName}`, d);
    if (d.name !== d.originalName) {
      renameMapLower.set(d.originalName.toLowerCase(), d.name);
      renamedCount++;
    }
  }

  let originalCount = 0;
  let removedCount = 0;
  let rewrittenRefCount = 0;
  const modifiedParts = new Set<string>();

  for (const partPath of partPaths) {
    let xml = decodeUtf8(files[partPath]);
    const spans = findBookmarkSpansInXml(xml);
    originalCount += spans.length;

    const replacements: TextReplacement[] = [];

    for (const span of spans) {
      const key = `${partPath}::${span.xmlId}::${span.name}`;
      const draft = draftByKey.get(key);

      if (!draft) {
        // Deleted bookmark: remove start & end milestone tags ONLY, preserving all body text!
        removedCount++;
        replacements.push({
          start: span.startTagStart,
          end: span.startTagEnd,
          replacement: '',
        });
        if (span.endTagStart !== null && span.endTagEnd !== null) {
          replacements.push({
            start: span.endTagStart,
            end: span.endTagEnd,
            replacement: '',
          });
        }
        continue;
      }

      // Rename <w:bookmarkStart w:name="...">
      if (draft.name !== span.name) {
        const origStartTag = xml.slice(span.startTagStart, span.startTagEnd);
        const updatedStartTag = origStartTag.replace(
          /(\b(?:w:)?name\s*=\s*)(?:"[^"]*"|'[^']*')/,
          (_, prefix: string) => `${prefix}"${encodeXmlAttr(draft.name)}"`,
        );
        if (updatedStartTag !== origStartTag) {
          replacements.push({
            start: span.startTagStart,
            end: span.startTagEnd,
            replacement: updatedStartTag,
          });
        }
      }

      // Bookmark Value Fill (single-paragraph / empty safe bookmarks only — re-verified against XML)
      if (
        draft.isTextEditable &&
        draft.text !== draft.originalText &&
        span.endTagStart !== null &&
        isSafeEditableBookmarkSpan(xml, span.startTagStart, span.startTagEnd, span.endTagStart)
      ) {
        const innerSlice = xml.slice(span.startTagEnd, span.endTagStart);
        const inheritedRPr = findInheritedRunProps(xml, span.startTagStart, innerSlice);
        const newRuns = buildReplacementRunsXml(draft.text, inheritedRPr);
        replacements.push({
          start: span.startTagEnd,
          end: span.endTagStart,
          replacement: newRuns,
        });
        textFilledCount++;
      }
    }

    let partChanged = false;
    if (replacements.length > 0) {
      xml = applyTextReplacements(xml, replacements);
      partChanged = true;
    }

    // Propagate renames into hyperlinks & REF/PAGEREF/NOTEREF/HYPERLINK fields
    if (renameMapLower.size > 0) {
      const refRes = rewriteBookmarkReferencesInPart(xml, renameMapLower);
      if (refRes.count > 0) {
        xml = refRes.xml;
        rewrittenRefCount += refRes.count;
        partChanged = true;
      }
    }

    if (partChanged) {
      files[partPath] = utf8Encoder.encode(xml);
      modifiedParts.add(partPath);
    }
  }

  let setUpdateFields = false;
  if ((renamedCount > 0 || textFilledCount > 0) && files['word/settings.xml']) {
    const settingsXml = decodeUtf8(files['word/settings.xml']);
    const updatedSettings = ensureUpdateFieldsInSettings(settingsXml);
    if (updatedSettings !== settingsXml) {
      files['word/settings.xml'] = utf8Encoder.encode(updatedSettings);
      modifiedParts.add('word/settings.xml');
      setUpdateFields = true;
    }
  }

  const outBytes = zipOoxmlArchive(files);

  return {
    bytes: outBytes,
    summary: {
      originalCount,
      finalCount: plan.drafts.length,
      removedCount,
      renamedCount,
      textFilledCount,
      rewrittenRefCount,
      rewrittenPartCount: modifiedParts.size,
      setUpdateFields,
    },
  };
}
