import { unzipSync } from 'fflate';
import { decodeUtf8 } from '../ooxmlParser';
import { decodeXmlEntities, parseAttributes } from '../xml';
import { parseFieldBookmarkRef, scanComplexFieldsInXml } from './fieldParser';
import type {
  DocxAnalysis,
  DocxBookmarkEntry,
  DocxBookmarkReference,
  DocxDanglingReference,
  DocxDiagnosticCategory,
  DocxDiagnosticSummary,
} from './types';
import {
  isHiddenBookmarkName,
  isJunkBookmarkName,
  isProtectedBookmarkName,
} from './validation';

export class DocxError extends Error {
  readonly code: 'LEGACY_DOC_OR_ENCRYPTED' | 'INVALID_ZIP' | 'MISSING_DOCUMENT';
  constructor(
    code: 'LEGACY_DOC_OR_ENCRYPTED' | 'INVALID_ZIP' | 'MISSING_DOCUMENT',
    message: string,
  ) {
    super(message);
    this.name = 'DocxError';
    this.code = code;
  }
}

export function unpackDocxArchive(bytes: Uint8Array): Record<string, Uint8Array> {
  // OLE2 header (D0 CF 11 E0 A1 B1 1A E1): legacy .doc or password-encrypted .docx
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
    throw new DocxError(
      'LEGACY_DOC_OR_ENCRYPTED',
      'Legacy binary .doc or password-encrypted document is not supported directly. Please save as unencrypted .docx/.docm first.',
    );
  }

  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes);
  } catch {
    throw new DocxError('INVALID_ZIP', 'File is not a valid ZIP/OOXML Word document.');
  }

  if (!files['word/document.xml']) {
    throw new DocxError(
      'MISSING_DOCUMENT',
      'Archive does not contain word/document.xml. Please select a valid Word/WPS document (.docx/.docm/.dotx/.dotm).',
    );
  }

  return files;
}

export function getStoryPartPaths(files: Record<string, Uint8Array>): string[] {
  const paths = Object.keys(files).filter((p) =>
    /^word\/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml$/i.test(p),
  );
  // Ensure document.xml comes first
  return paths.sort((a, b) => {
    if (a.toLowerCase() === 'word/document.xml') return -1;
    if (b.toLowerCase() === 'word/document.xml') return 1;
    return a.localeCompare(b);
  });
}

export function formatPartLabel(partPath: string): string {
  const name = partPath.replace(/^word\//i, '').replace(/\.xml$/i, '');
  if (name.toLowerCase() === 'document') return '正文 (document)';
  if (name.toLowerCase() === 'footnotes') return '脚注 (footnotes)';
  if (name.toLowerCase() === 'endnotes') return '尾注 (endnotes)';
  if (name.toLowerCase() === 'comments') return '批注 (comments)';
  return name;
}

export interface BookmarkMarkerSpan {
  xmlId: string;
  name: string;
  startTagStart: number;
  startTagEnd: number;
  endTagStart: number | null;
  endTagEnd: number | null;
}

/**
 * Scan all <w:bookmarkStart> and matching <w:bookmarkEnd> milestones in a Word XML part.
 */
export function findBookmarkSpansInXml(xml: string): BookmarkMarkerSpan[] {
  if (!xml.includes('bookmarkStart')) return [];

  const starts: Array<{ xmlId: string; name: string; start: number; end: number }> = [];
  const endsById = new Map<string, { start: number; end: number }>();

  const startRegex = /<!--[\s\S]*?-->|<w:bookmarkStart\b((?:[^>"']|"[^"]*"|'[^']*')*?)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = startRegex.exec(xml)) !== null) {
    if (m[1] === undefined) continue;
    const attrs = parseAttributes(m[1]);
    const xmlId = attrs['w:id'] ?? attrs['id'] ?? '';
    const name = attrs['w:name'] ?? attrs['name'] ?? '';
    if (!name) continue;
    // Handle non-self-closing <w:bookmarkStart ...></w:bookmarkStart> defensively
    let endOffset = startRegex.lastIndex;
    if (!m[0].endsWith('/>')) {
      const closeIdx = xml.indexOf('</w:bookmarkStart>', endOffset);
      if (closeIdx !== -1) endOffset = closeIdx + '</w:bookmarkStart>'.length;
    }
    starts.push({ xmlId, name, start: m.index, end: endOffset });
  }

  const endRegex = /<!--[\s\S]*?-->|<w:bookmarkEnd\b((?:[^>"']|"[^"]*"|'[^']*')*?)\/?>/g;
  while ((m = endRegex.exec(xml)) !== null) {
    if (m[1] === undefined) continue;
    const attrs = parseAttributes(m[1]);
    const xmlId = attrs['w:id'] ?? attrs['id'] ?? '';
    if (!xmlId) continue;
    let endOffset = endRegex.lastIndex;
    if (!m[0].endsWith('/>')) {
      const closeIdx = xml.indexOf('</w:bookmarkEnd>', endOffset);
      if (closeIdx !== -1) endOffset = closeIdx + '</w:bookmarkEnd>'.length;
    }
    if (!endsById.has(xmlId)) {
      endsById.set(xmlId, { start: m.index, end: endOffset });
    }
  }

  return starts.map((s) => {
    const endMatch = endsById.get(s.xmlId);
    return {
      xmlId: s.xmlId,
      name: s.name,
      startTagStart: s.start,
      startTagEnd: s.end,
      endTagStart: endMatch ? endMatch.start : null,
      endTagEnd: endMatch ? endMatch.end : null,
    };
  });
}

/**
 * Extract readable plain text from an XML slice between bookmarkStart and bookmarkEnd.
 */
function extractPlainTextFromWordXml(slice: string): string {
  if (!slice) return '';
  const parts: string[] = [];
  const tokenRegex = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/>|<w:br\b[^>]*\/>|<\/w:p>/g;
  let m: RegExpExecArray | null;
  while ((m = tokenRegex.exec(slice)) !== null) {
    if (m[1] !== undefined) {
      parts.push(decodeXmlEntities(m[1]));
    } else if (m[0].startsWith('<w:tab')) {
      parts.push('\t');
    } else {
      parts.push('\n');
    }
  }
  return parts.join('').replace(/\n+$/, '');
}

export const CROSS_STRUCTURE_TAG_REGEX =
  /<\/?(?:w:(?:p|pPr|tc|tr|tbl|drawing|pict|object|fldChar|fldSimple|hyperlink|bookmarkStart|bookmarkEnd|sdt|ins|del|commentRangeStart|commentRangeEnd|moveFrom|moveTo)|mc:AlternateContent|m:oMath|m:oMathPara)\b/i;

/**
 * Compute in a single O(xml.length) linear pass whether each sorted offset lies directly inside
 * a <w:p> paragraph (and NOT outside paragraphs under <w:body>/<w:tc>, and NOT inside <w:pPr>).
 */
function computeEditableParagraphFlags(xml: string, sortedOffsets: number[]): boolean[] {
  const result = new Array<boolean>(sortedOffsets.length).fill(false);
  if (sortedOffsets.length === 0) return result;

  const tagRegex = /<!--[\s\S]*?-->|<(\/?)(w:p|w:pPr)(?=[\s/>])((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
  let pDepth = 0;
  let pPrDepth = 0;
  let cursor = 0;
  const maxOffset = sortedOffsets[sortedOffsets.length - 1];

  let m: RegExpExecArray | null;
  while ((m = tagRegex.exec(xml)) !== null) {
    const tagStart = m.index;
    while (cursor < sortedOffsets.length && sortedOffsets[cursor] <= tagStart) {
      result[cursor] = pDepth > 0 && pPrDepth === 0;
      cursor++;
    }
    if (cursor >= sortedOffsets.length || tagStart > maxOffset) break;

    const tag = m[2];
    if (!tag) continue;
    const isClose = m[1] === '/';
    const isSelfClose = m[4] === '/';
    if (isSelfClose) continue;
    if (tag === 'w:p') {
      pDepth = isClose ? Math.max(0, pDepth - 1) : pDepth + 1;
    } else if (tag === 'w:pPr') {
      pPrDepth = isClose ? Math.max(0, pPrDepth - 1) : pPrDepth + 1;
    }
  }

  while (cursor < sortedOffsets.length) {
    result[cursor] = pDepth > 0 && pPrDepth === 0;
    cursor++;
  }

  return result;
}

/**
 * Determine whether a byte/char offset in WordprocessingML lies directly inside a <w:p> paragraph
 * (and NOT outside paragraphs under <w:body>/<w:tc>, and NOT inside <w:pPr>).
 */
export function isOffsetInEditableParagraphContext(xml: string, offset: number): boolean {
  return computeEditableParagraphFlags(xml, [offset])[0];
}

/**
 * Defense-in-depth check that a bookmark span is safe for single-paragraph offline text fill.
 */
export function isSafeEditableBookmarkSpan(
  xml: string,
  startTagStart: number,
  startTagEnd: number,
  endTagStart: number | null,
): boolean {
  if (endTagStart === null || endTagStart < startTagEnd) return false;
  const innerSlice = xml.slice(startTagEnd, endTagStart);
  if (CROSS_STRUCTURE_TAG_REGEX.test(innerSlice)) return false;
  return isOffsetInEditableParagraphContext(xml, startTagStart);
}

/**
 * Analyze a Word / WPS Writer OOXML document (.docx/.docm/.dotx/.dotm).
 */
export function analyzeDocx(
  bytes: Uint8Array,
  fileName: string,
  filePath?: string,
): DocxAnalysis {
  const files = unpackDocxArchive(bytes);
  const partPaths = getStoryPartPaths(files);
  const warnings: string[] = [];

  const rawBookmarks: Array<Omit<DocxBookmarkEntry, 'categories' | 'references'>> = [];
  const allRefs: DocxBookmarkReference[] = [];

  for (const partPath of partPaths) {
    const xml = decodeUtf8(files[partPath]);
    const partLabel = formatPartLabel(partPath);

    // 1. Collect bookmarks in this part (single O(xml.length) pass for paragraph context)
    const spans = findBookmarkSpansInXml(xml);
    const editableParagraphFlags = computeEditableParagraphFlags(
      xml,
      spans.map((s) => s.startTagStart),
    );
    spans.forEach((span, idx) => {
      const hasEndMarker = span.endTagStart !== null && span.endTagStart >= span.startTagEnd;
      const innerSlice = hasEndMarker ? xml.slice(span.startTagEnd, span.endTagStart!) : '';
      const fullText = extractPlainTextFromWordXml(innerSlice);
      const isEmpty = fullText.trim().length === 0 && !/<w:(drawing|pict|object)\b/i.test(innerSlice);
      const insideParagraph = hasEndMarker && editableParagraphFlags[idx];
      const isCrossStructure =
        hasEndMarker && (CROSS_STRUCTURE_TAG_REGEX.test(innerSlice) || !insideParagraph);
      // Safe offline text replacement requires a matched end marker inside a <w:p> and no structural/nested elements
      const isTextEditable = hasEndMarker && !isCrossStructure;

      const textPreview =
        fullText.replace(/\s+/g, ' ').trim().slice(0, 160) +
        (fullText.replace(/\s+/g, ' ').trim().length > 160 ? '…' : '');

      rawBookmarks.push({
        id: `bm_${partPath}_${span.xmlId}_${idx}`,
        xmlId: span.xmlId,
        name: span.name,
        partPath,
        partLabel,
        textPreview,
        fullText,
        isEmpty,
        isHidden: isHiddenBookmarkName(span.name),
        isProtected: isProtectedBookmarkName(span.name),
        isJunk: isJunkBookmarkName(span.name),
        isCrossStructure,
        isTextEditable,
        hasEndMarker,
      });
    });

    // 2a. Internal hyperlinks: <w:hyperlink w:anchor="BookmarkName" ...>
    if (xml.includes('hyperlink')) {
      const hlRegex = /<w:hyperlink\b([^>]*?)>/g;
      let m: RegExpExecArray | null;
      while ((m = hlRegex.exec(xml)) !== null) {
        const attrs = parseAttributes(m[1]);
        const anchor = attrs['w:anchor'] ?? attrs['anchor'];
        if (!anchor) continue;
        const instr = `HYPERLINK anchor="${anchor}"`;
        allRefs.push({
          sourceType: 'hyperlink',
          partPath,
          partLabel,
          instruction: instr,
          targetName: anchor,
          matchStart: 18,
          matchEnd: 18 + anchor.length,
        });
      }
    }

    // 2b. Simple fields: <w:fldSimple w:instr="REF MyBookmark \h">
    if (xml.includes('fldSimple')) {
      const fsRegex = /<w:fldSimple\b([^>]*?)>/g;
      let m: RegExpExecArray | null;
      while ((m = fsRegex.exec(xml)) !== null) {
        const attrs = parseAttributes(m[1]);
        const instr = attrs['w:instr'] ?? attrs['instr'];
        if (!instr) continue;
        const parsed = parseFieldBookmarkRef(instr);
        if (!parsed) continue;
        allRefs.push({
          sourceType: parsed.sourceType,
          partPath,
          partLabel,
          instruction: instr.trim(),
          targetName: parsed.targetName,
          matchStart: parsed.matchStart - (instr.length - instr.trimStart().length),
          matchEnd: parsed.matchEnd - (instr.length - instr.trimStart().length),
        });
      }
    }

    // 2c. Complex fields: <w:fldChar begin/separate/end> + <w:instrText>
    const complexFields = scanComplexFieldsInXml(xml);
    for (const cf of complexFields) {
      const parsed = parseFieldBookmarkRef(cf.instruction);
      if (!parsed) continue;
      const leadingTrim = cf.instruction.length - cf.instruction.trimStart().length;
      allRefs.push({
        sourceType: parsed.sourceType,
        partPath,
        partLabel,
        instruction: cf.instruction.trim(),
        targetName: parsed.targetName,
        matchStart: Math.max(0, parsed.matchStart - leadingTrim),
        matchEnd: Math.max(0, parsed.matchEnd - leadingTrim),
      });
    }
  }

  // Index bookmarks by lowercase name and match references + find dangling refs
  const byLowerName = new Map<string, string>();
  const refsByBookmarkId = new Map<string, DocxBookmarkReference[]>();
  for (const bm of rawBookmarks) {
    byLowerName.set(bm.name.toLowerCase(), bm.id);
    refsByBookmarkId.set(bm.id, []);
  }

  const danglingReferences: DocxDanglingReference[] = [];
  for (const ref of allRefs) {
    const targetId = byLowerName.get(ref.targetName.toLowerCase());
    if (targetId) {
      refsByBookmarkId.get(targetId)?.push(ref);
    } else {
      danglingReferences.push({
        sourceType: ref.sourceType,
        partPath: ref.partPath,
        partLabel: ref.partLabel,
        instruction: ref.instruction,
        missingBookmarkName: ref.targetName,
      });
    }
  }

  const bookmarks: DocxBookmarkEntry[] = rawBookmarks.map((bm) => {
    const references = refsByBookmarkId.get(bm.id) ?? [];
    const categories: DocxDiagnosticCategory[] = [];
    if (bm.isProtected) categories.push('protected');
    if (bm.isJunk) categories.push('junk');
    if (bm.isHidden) categories.push('hidden');
    if (bm.isEmpty) categories.push('empty');
    if (bm.isCrossStructure) categories.push('crossStructure');
    if (!bm.hasEndMarker) categories.push('unpaired');
    if (!bm.isProtected && !bm.isJunk && references.length === 0) {
      categories.push('unused');
    }

    return {
      ...bm,
      categories,
      references,
    };
  });

  const summary: DocxDiagnosticSummary = {
    total: bookmarks.length,
    protected: 0,
    junk: 0,
    hidden: 0,
    empty: 0,
    unused: 0,
    crossStructure: 0,
    danglingRefs: danglingReferences.length,
    healthy: 0,
  };

  for (const bm of bookmarks) {
    if (bm.isProtected) summary.protected++;
    if (bm.isJunk) summary.junk++;
    if (bm.isHidden) summary.hidden++;
    if (bm.isEmpty) summary.empty++;
    if (bm.categories.includes('unused')) summary.unused++;
    if (bm.isCrossStructure) summary.crossStructure++;
    const hasProblem =
      bm.isJunk || !bm.hasEndMarker || bm.categories.includes('unused') || (bm.isHidden && !bm.isProtected);
    if (!hasProblem) summary.healthy++;
  }

  const penalty =
    Math.min(45, summary.danglingRefs * 15) +
    Math.min(30, summary.junk * 5) +
    Math.min(15, summary.unused * 1.5) +
    Math.min(10, summary.empty * 1);
  const healthScore = Math.max(0, Math.round(100 - penalty));

  const hasMacros = Object.keys(files).some(
    (p) => p.toLowerCase() === 'word/vbaproject.bin' || (p.toLowerCase().endsWith('.bin') && p.includes('vba')),
  );

  return {
    fileName,
    filePath,
    fileSize: bytes.byteLength,
    hasMacros,
    scannedParts: partPaths,
    bookmarks,
    danglingReferences,
    summary,
    healthScore,
    warnings,
  };
}
