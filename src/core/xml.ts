/**
 * Lightweight, zero-DOM-dependency XML helpers tailored for surgical OOXML editing.
 * Preserves XML declarations, namespaces, formatting, and untouched nodes verbatim.
 */

export function decodeXmlEntities(text: string): string {
  if (!text || !text.includes('&')) return text;
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, entity: string) => {
    switch (entity) {
      case 'amp':
        return '&';
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
      default:
        if (entity.startsWith('#x') || entity.startsWith('#X')) {
          const code = Number.parseInt(entity.slice(2), 16);
          return Number.isNaN(code) || code < 0 || code > 0x10ffff
            ? `&${entity};`
            : String.fromCodePoint(code);
        }
        if (entity.startsWith('#')) {
          const code = Number.parseInt(entity.slice(1), 10);
          return Number.isNaN(code) || code < 0 || code > 0x10ffff
            ? `&${entity};`
            : String.fromCodePoint(code);
        }
        return `&${entity};`;
    }
  });
}

export function encodeXmlText(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function encodeXmlAttr(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Parse XML tag attributes from an opening tag's attribute substring.
 */
export function parseAttributes(attrString: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const regex = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let match: RegExpExecArray | null;
  while ((match = regex.exec(attrString)) !== null) {
    const key = match[1];
    const rawVal = match[2] !== undefined ? match[2] : (match[3] ?? '');
    attrs[key] = decodeXmlEntities(rawVal);
  }
  return attrs;
}

export interface XmlElementMatch {
  /** Full tag name including optional namespace prefix, e.g. 'definedName' or 'c:f' */
  tagName: string;
  /** Local name without prefix */
  localName: string;
  /** Raw attribute string */
  attrString: string;
  attrs: Record<string, string>;
  /** Start offset of '<' in the source XML */
  start: number;
  /** End offset right after '>' of closing tag (or '/>') */
  end: number;
  /** Inner XML start offset (for non-self-closing tags) */
  innerStart: number;
  /** Inner XML end offset (for non-self-closing tags) */
  innerEnd: number;
  /** Raw inner XML (not entity-decoded) */
  innerXml: string;
  selfClosing: boolean;
}

/**
 * Find all non-nested elements matching a local tag name (with any optional namespace prefix).
 * Properly skips XML comments and CDATA blocks.
 */
export function findElementsByLocalName(
  xml: string,
  localName: string,
): XmlElementMatch[] {
  const results: XmlElementMatch[] = [];
  const escaped = localName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // Match comments, CDATA, or an opening tag whose local name matches.
  // Quoted attribute values may legally contain '>' or '/', so match them explicitly.
  const tokenRegex = new RegExp(
    `<!--([\\s\\S]*?)-->|<!\\[CDATA\\[([\\s\\S]*?)\\]\\]>|<((?:[A-Za-z_][\\w.-]*:)?${escaped})(?=[\\s/>])((?:[^>"']|"[^"]*"|'[^']*')*?)(\\/?)>`,
    'g',
  );

  let match: RegExpExecArray | null;
  while ((match = tokenRegex.exec(xml)) !== null) {
    if (match[1] !== undefined || match[2] !== undefined) {
      // Comment or CDATA — skipped automatically
      continue;
    }

    const fullTagName = match[3];
    const attrString = match[4] ?? '';
    const isSelfClosing = match[5] === '/';
    const start = match.index;
    const openEnd = tokenRegex.lastIndex;

    if (isSelfClosing) {
      results.push({
        tagName: fullTagName,
        localName,
        attrString,
        attrs: parseAttributes(attrString),
        start,
        end: openEnd,
        innerStart: openEnd,
        innerEnd: openEnd,
        innerXml: '',
        selfClosing: true,
      });
      continue;
    }

    const closeTag = `</${fullTagName}>`;
    const closeIdx = xml.indexOf(closeTag, openEnd);
    if (closeIdx === -1) {
      // Malformed/unclosed tag — stop searching this tag
      continue;
    }

    const end = closeIdx + closeTag.length;
    results.push({
      tagName: fullTagName,
      localName,
      attrString,
      attrs: parseAttributes(attrString),
      start,
      end,
      innerStart: openEnd,
      innerEnd: closeIdx,
      innerXml: xml.slice(openEnd, closeIdx),
      selfClosing: false,
    });

    tokenRegex.lastIndex = end;
  }

  return results;
}

export interface TextReplacement {
  start: number;
  end: number;
  replacement: string;
}

/**
 * Apply non-overlapping text replacements in reverse offset order to preserve indices.
 */
export function applyTextReplacements(source: string, replacements: TextReplacement[]): string {
  if (replacements.length === 0) return source;
  const sorted = [...replacements].sort((a, b) => b.start - a.start || b.end - a.end);
  let prevStart = source.length;
  for (const r of sorted) {
    if (r.start < 0 || r.end < r.start || r.end > source.length) {
      throw new Error(`Invalid text replacement span [${r.start}, ${r.end}] for length ${source.length}`);
    }
    if (r.end > prevStart) {
      throw new Error(`Overlapping text replacement span [${r.start}, ${r.end}] overlaps previous start ${prevStart}`);
    }
    prevStart = r.start;
  }
  let out = source;
  for (const r of sorted) {
    out = out.slice(0, r.start) + r.replacement + out.slice(r.end);
  }
  return out;
}

/**
 * Resolve a relative OOXML target path from a base directory inside the zip archive.
 * e.g., resolveOoxmlPath('xl', 'worksheets/sheet1.xml') -> 'xl/worksheets/sheet1.xml'
 *       resolveOoxmlPath('xl', '/xl/worksheets/sheet1.xml') -> 'xl/worksheets/sheet1.xml'
 */
export function resolveOoxmlPath(baseDir: string, target: string): string {
  const cleaned = target.replace(/\\/g, '/');
  if (cleaned.startsWith('/')) {
    return cleaned.slice(1);
  }
  const baseParts = baseDir ? baseDir.split('/').filter(Boolean) : [];
  const targetParts = cleaned.split('/').filter(Boolean);
  const stack = [...baseParts];
  for (const part of targetParts) {
    if (part === '.') continue;
    if (part === '..') {
      stack.pop();
    } else {
      stack.push(part);
    }
  }
  return stack.join('/');
}
