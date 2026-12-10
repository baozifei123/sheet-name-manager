import type { DocxReferenceSourceType } from './types';
import { decodeXmlEntities, parseAttributes } from '../xml';

export interface ParsedFieldBookmark {
  sourceType: DocxReferenceSourceType;
  targetName: string;
  /** Start offset of targetName inside the instruction string (excluding surrounding quotes if any) */
  matchStart: number;
  /** End offset of targetName inside the instruction string */
  matchEnd: number;
}

interface InstrToken {
  raw: string;
  unquoted: string;
  start: number;
  end: number;
  innerStart: number;
  innerEnd: number;
}

function tokenizeFieldInstruction(instr: string): InstrToken[] {
  const tokens: InstrToken[] = [];
  const len = instr.length;
  let i = 0;

  while (i < len) {
    while (i < len && /\s/.test(instr[i])) i++;
    if (i >= len) break;

    if (instr[i] === '"') {
      const start = i;
      i++;
      const innerStart = i;
      while (i < len && instr[i] !== '"') {
        if (instr[i] === '\\' && i + 1 < len) {
          i += 2;
          continue;
        }
        i++;
      }
      const innerEnd = i;
      if (i < len && instr[i] === '"') i++;
      tokens.push({
        raw: instr.slice(start, i),
        unquoted: instr.slice(innerStart, innerEnd),
        start,
        end: i,
        innerStart,
        innerEnd,
      });
    } else if (instr[i] === '\\') {
      // Field switch token such as \l, \h, \# (stop before whitespace, quote, or another switch)
      const start = i;
      i++;
      while (i < len && !/\s/.test(instr[i]) && instr[i] !== '"' && instr[i] !== '\\') i++;
      tokens.push({
        raw: instr.slice(start, i),
        unquoted: instr.slice(start, i),
        start,
        end: i,
        innerStart: start,
        innerEnd: i,
      });
    } else {
      const start = i;
      while (i < len && !/\s/.test(instr[i]) && instr[i] !== '"' && instr[i] !== '\\') i++;
      tokens.push({
        raw: instr.slice(start, i),
        unquoted: instr.slice(start, i),
        start,
        end: i,
        innerStart: start,
        innerEnd: i,
      });
    }
  }

  return tokens;
}

/**
 * Parse a Word field instruction string and extract any bookmark reference:
 * - REF <BookmarkName> [switches]
 * - PAGEREF <BookmarkName> [switches]
 * - NOTEREF <BookmarkName> [switches]
 * - HYPERLINK \l <BookmarkName> [switches]
 */
export function parseFieldBookmarkRef(instruction: string): ParsedFieldBookmark | null {
  const tokens = tokenizeFieldInstruction(instruction);
  if (tokens.length < 2) return null;

  const cmd = tokens[0].unquoted.toUpperCase();
  if (cmd === 'REF' || cmd === 'PAGEREF' || cmd === 'NOTEREF') {
    const target = tokens[1];
    if (!target.unquoted || target.unquoted.startsWith('\\')) return null;
    const sourceType: DocxReferenceSourceType =
      cmd === 'REF' ? 'ref' : cmd === 'PAGEREF' ? 'pageref' : 'noteref';
    return {
      sourceType,
      targetName: target.unquoted,
      matchStart: target.innerStart,
      matchEnd: target.innerEnd,
    };
  }

  if (cmd === 'HYPERLINK') {
    for (let i = 1; i < tokens.length - 1; i++) {
      if (tokens[i].unquoted.toLowerCase() === '\\l') {
        const target = tokens[i + 1];
        if (!target.unquoted || target.unquoted.startsWith('\\')) return null;
        return {
          sourceType: 'hyperlinkField',
          targetName: target.unquoted,
          matchStart: target.innerStart,
          matchEnd: target.innerEnd,
        };
      }
    }
  }

  return null;
}

/**
 * Rewrite the bookmark name inside a Word field instruction if it matches oldName (case-insensitive).
 */
export function rewriteFieldInstruction(
  instruction: string,
  renameMapLower: Map<string, string>,
): { instruction: string; changed: boolean } {
  const parsed = parseFieldBookmarkRef(instruction);
  if (!parsed) return { instruction, changed: false };
  const nextName = renameMapLower.get(parsed.targetName.toLowerCase());
  if (!nextName || nextName === parsed.targetName) {
    return { instruction, changed: false };
  }
  const updated =
    instruction.slice(0, parsed.matchStart) + nextName + instruction.slice(parsed.matchEnd);
  return { instruction: updated, changed: true };
}

export interface ComplexFieldSpan {
  /** Combined decoded instruction text from all <w:instrText> runs inside begin..separate/end */
  instruction: string;
  /** Individual <w:instrText> tag inner spans in document order */
  instrSpans: Array<{
    tagStart: number;
    tagEnd: number;
    innerStart: number;
    innerEnd: number;
    openTagEnd: number;
  }>;
}

/**
 * State-machine scanner for Word complex fields (<w:fldChar begin/separate/end> + <w:instrText>).
 * Supports nested fields via an explicit stack.
 */
export function scanComplexFieldsInXml(xml: string): ComplexFieldSpan[] {
  const results: ComplexFieldSpan[] = [];
  if (!xml.includes('fldChar') || !xml.includes('instrText')) {
    return results;
  }

  interface ActiveField {
    inInstruction: boolean;
    parts: string[];
    spans: ComplexFieldSpan['instrSpans'];
  }

  const stack: ActiveField[] = [];
  const tokenRegex =
    /<!--[\s\S]*?-->|<w:fldChar\b((?:[^>"']|"[^"]*"|'[^']*')*?)\/?>|<w:instrText\b((?:[^>"']|"[^"]*"|'[^']*')*?)>([\s\S]*?)<\/w:instrText>/g;

  let match: RegExpExecArray | null;
  while ((match = tokenRegex.exec(xml)) !== null) {
    if (match[1] === undefined && match[2] === undefined) {
      // XML comment — skipped
      continue;
    }
    if (match[1] !== undefined) {
      const attrs = parseAttributes(match[1]);
      const charType = (attrs['w:fldCharType'] ?? attrs['fldCharType'] ?? '').toLowerCase();
      if (charType === 'begin') {
        stack.push({ inInstruction: true, parts: [], spans: [] });
      } else if (charType === 'separate') {
        if (stack.length > 0) {
          stack[stack.length - 1].inInstruction = false;
        }
      } else if (charType === 'end') {
        const finished = stack.pop();
        if (finished && finished.spans.length > 0) {
          results.push({
            instruction: finished.parts.join(''),
            instrSpans: finished.spans,
          });
        }
      }
    } else if (match[2] !== undefined && match[3] !== undefined) {
      if (stack.length > 0 && stack[stack.length - 1].inInstruction) {
        const tagStart = match.index;
        const tagEnd = tokenRegex.lastIndex;
        const openTagEnd = xml.indexOf('>', tagStart) + 1;
        const innerStart = openTagEnd;
        const innerEnd = tagEnd - '</w:instrText>'.length;
        const top = stack[stack.length - 1];
        top.parts.push(decodeXmlEntities(match[3]));
        top.spans.push({
          tagStart,
          tagEnd,
          innerStart,
          innerEnd,
          openTagEnd,
        });
      }
    }
  }

  return results;
}
