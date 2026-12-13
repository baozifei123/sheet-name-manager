import { isCellReferenceLike } from './nameValidation';
import { applyTextReplacements, type TextReplacement } from './xml';

export type TokenType =
  | 'string'
  | 'quotedSheet'
  | 'error'
  | 'bracket'
  | 'number'
  | 'identifier'
  | 'operator'
  | 'whitespace'
  | 'other';

export interface FormulaToken {
  type: TokenType;
  value: string;
  start: number;
  end: number;
}

const EXCEL_ERRORS = [
  '#DIV/0!',
  '#VALUE!',
  '#NAME?',
  '#NUM!',
  '#REF!',
  '#NULL!',
  '#N/A',
  '#SPILL!',
  '#CALC!',
  '#GETTING_DATA',
  '#FIELD!',
  '#CONNECT!',
  '#BLOCKED!',
  '#UNKNOWN!',
];

const IDENT_START = /[\p{L}_\\$]/u;
const IDENT_CONT = /[\p{L}\p{N}_.$?\\]/u;

/**
 * Tokenize an Excel formula string while preserving exact character offsets.
 * Handles double-quoted strings, single-quoted sheet names, error literals,
 * bracketed external/structured refs, numbers, identifiers, and operators.
 */
export function tokenizeExcelFormula(formula: string): FormulaToken[] {
  const tokens: FormulaToken[] = [];
  const len = formula.length;
  let i = 0;

  while (i < len) {
    const ch = formula[i];

    // 1. Whitespace
    if (/\s/.test(ch)) {
      const start = i;
      while (i < len && /\s/.test(formula[i])) i++;
      tokens.push({ type: 'whitespace', value: formula.slice(start, i), start, end: i });
      continue;
    }

    // 2. String literal "..." with "" escape
    if (ch === '"') {
      const start = i;
      i++;
      while (i < len) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      tokens.push({ type: 'string', value: formula.slice(start, i), start, end: i });
      continue;
    }

    // 3. Single-quoted sheet/workbook prefix '...' with '' escape
    if (ch === "'") {
      const start = i;
      i++;
      while (i < len) {
        if (formula[i] === "'") {
          if (formula[i + 1] === "'") {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      tokens.push({ type: 'quotedSheet', value: formula.slice(start, i), start, end: i });
      continue;
    }

    // 4. Error literal (#REF!, #NAME?, #N/A, etc.)
    if (ch === '#') {
      const upperRest = formula.slice(i, i + 16).toUpperCase();
      const matchedErr = EXCEL_ERRORS.find((e) => upperRest.startsWith(e));
      if (matchedErr) {
        const start = i;
        i += matchedErr.length;
        tokens.push({ type: 'error', value: formula.slice(start, i), start, end: i });
        continue;
      }
    }

    // 5. Bracket block [...] (external workbook index [1] or structured table ref [@Col] / [[#Headers],[Col]])
    // Inside structured refs, Excel escapes special characters with a leading single quote (e.g. '[ ']).
    if (ch === '[') {
      const start = i;
      let depth = 0;
      while (i < len) {
        if (formula[i] === "'" && i + 1 < len) {
          i += 2;
          continue;
        }
        if (formula[i] === '[') depth++;
        else if (formula[i] === ']') {
          depth--;
          if (depth === 0) {
            i++;
            break;
          }
        }
        i++;
      }
      tokens.push({ type: 'bracket', value: formula.slice(start, i), start, end: i });
      continue;
    }

    // 6. Number literal (digits, optional decimal, optional scientific notation)
    if (/\d/.test(ch) || (ch === '.' && i + 1 < len && /\d/.test(formula[i + 1]))) {
      const start = i;
      while (i < len && /\d/.test(formula[i])) i++;
      if (i < len && formula[i] === '.') {
        i++;
        while (i < len && /\d/.test(formula[i])) i++;
      }
      if (i < len && (formula[i] === 'e' || formula[i] === 'E')) {
        const expStart = i;
        i++;
        if (i < len && (formula[i] === '+' || formula[i] === '-')) i++;
        if (i < len && /\d/.test(formula[i])) {
          while (i < len && /\d/.test(formula[i])) i++;
        } else {
          i = expStart;
        }
      }
      tokens.push({ type: 'number', value: formula.slice(start, i), start, end: i });
      continue;
    }

    // 7. Identifier (defined name, function name, sheet name, cell reference)
    if (IDENT_START.test(ch)) {
      const start = i;
      i++;
      while (i < len && IDENT_CONT.test(formula[i])) i++;
      tokens.push({ type: 'identifier', value: formula.slice(start, i), start, end: i });
      continue;
    }

    // 8. Operators & punctuation
    if ('+-*/^&=<>(),:;!%@{}~'.includes(ch)) {
      tokens.push({ type: 'operator', value: ch, start: i, end: i + 1 });
      i++;
      continue;
    }

    // 9. Fallback single char
    tokens.push({ type: 'other', value: ch, start: i, end: i + 1 });
    i++;
  }

  return tokens;
}

/**
 * Extract all Excel error literals (e.g. #REF!, #NAME?) outside strings and quoted sheet names.
 */
export function extractErrorTokens(formula: string): string[] {
  const tokens = tokenizeExcelFormula(formula);
  const found = new Set<string>();
  for (const t of tokens) {
    if (t.type === 'error') {
      found.add(t.value.toUpperCase());
    }
  }
  return Array.from(found);
}

/**
 * Extract external workbook references from a formula.
 * Detects:
 * - Numeric external link indices like [1]Sheet1!A1 or '[1]Sheet 1'!A1
 * - Direct file references like [Budget.xlsx]Sheet1!A1 or 'C:\path\[Budget.xlsx]Sheet1'!A1
 */
export function extractExternalRefs(
  formula: string,
  prebuiltTokens?: FormulaToken[],
): {
  indices: number[];
  rawRefs: string[];
} {
  const tokens = prebuiltTokens ?? tokenizeExcelFormula(formula);
  const indices = new Set<number>();
  const rawRefs = new Set<string>();

  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.type === 'quotedSheet') {
      // Quoted sheet name may contain [1] or [book.xlsx] before the sheet name
      const inner = t.value.slice(1, -1).replace(/''/g, "'");
      const m = /\[([^\]]+)\]/.exec(inner);
      if (m) {
        const ref = m[1];
        rawRefs.add(`[${ref}]`);
        if (/^\d+$/.test(ref)) {
          indices.add(Number.parseInt(ref, 10));
        }
      }
    } else if (t.type === 'bracket') {
      // Distinguish external book [1]Sheet! or [Book.xlsx]Sheet! from Table1[Col]
      const prevNonWs = findPrevNonWs(tokens, i);
      const isStructuredRef =
        prevNonWs &&
        (prevNonWs.type === 'identifier' || prevNonWs.type === 'bracket');
      if (!isStructuredRef) {
        const inner = t.value.slice(1, -1);
        if (/^\d+$/.test(inner)) {
          indices.add(Number.parseInt(inner, 10));
          rawRefs.add(`[${inner}]`);
        } else if (/\.(xlsx|xlsm|xls|xlsb|xltx|xltm|csv)$/i.test(inner) || inner.includes('\\') || inner.includes('/')) {
          rawRefs.add(`[${inner}]`);
        }
      }
    }
  }

  return {
    indices: Array.from(indices).sort((a, b) => a - b),
    rawRefs: Array.from(rawRefs),
  };
}

function findPrevNonWsIdx(tokens: FormulaToken[], idx: number): number {
  for (let i = idx - 1; i >= 0; i--) {
    if (tokens[i].type !== 'whitespace') return i;
  }
  return -1;
}

function findNextNonWsIdx(tokens: FormulaToken[], idx: number): number {
  for (let i = idx + 1; i < tokens.length; i++) {
    if (tokens[i].type !== 'whitespace') return i;
  }
  return -1;
}

function findPrevNonWs(tokens: FormulaToken[], idx: number): FormulaToken | undefined {
  const found = findPrevNonWsIdx(tokens, idx);
  return found >= 0 ? tokens[found] : undefined;
}

export function buildTargetsByLowerName(
  targets: ResolvableNameTarget[],
): Map<string, ResolvableNameTarget[]> {
  const byLowerName = new Map<string, ResolvableNameTarget[]>();
  for (const t of targets) {
    const key = t.name.toLowerCase();
    const list = byLowerName.get(key);
    if (list) list.push(t);
    else byLowerName.set(key, [t]);
  }
  return byLowerName;
}

export interface ResolvableNameTarget {
  id: string;
  name: string;
  localSheetId: number | null;
}

export interface FormulaNameHit {
  targetId: string;
  start: number;
  end: number;
  matchedText: string;
  /** If preceded by a local sheet qualifier like 'Sheet2'!, start offset of the qualifier token */
  qualifierStart?: number;
  /** Sheet index of the qualifier if present */
  qualifierSheetIndex?: number;
}

/**
 * Unquote a sheet token like "'My ''Sheet'''" -> "My 'Sheet'"
 */
function parseSheetQualifier(token: FormulaToken): { sheetName: string; isExternal: boolean } | null {
  if (token.type === 'quotedSheet') {
    const inner = token.value.slice(1, -1).replace(/''/g, "'");
    if (/\[[^\]]+\]/.test(inner)) {
      return { sheetName: inner, isExternal: true };
    }
    return { sheetName: inner, isExternal: false };
  }
  if (token.type === 'identifier') {
    return { sheetName: token.value, isExternal: false };
  }
  return null;
}

function stripXlfnPrefix(name: string): { stripped: string; offset: number } {
  if (name.toLowerCase().startsWith('_xlfn.')) {
    return { stripped: name.slice(6), offset: 6 };
  }
  return { stripped: name, offset: 0 };
}

/**
 * Compute token indices shadowed by local LET(...) / LAMBDA(...) parameter bindings.
 * Respects:
 * - LET(name1, val1, [name2, val2, ...], body): `name1` is a declaration (shadowed),
 *   NOT yet shadowed inside `val1` (so `LET(x, x + 1, x * 2)` resolves outer `x` in `val1`),
 *   and shadowed in subsequent values and `body`.
 * - LAMBDA(p1, ..., body): all params except the final body are declarations and shadowed in `body`.
 * - Sheet-qualified references (`Sheet1!x`), sheet prefixes (`x!A1`), and table names (`x[Col]`)
 *   are never shadowed by local variables.
 */
function computeLocalShadowedTokenIndices(tokens: FormulaToken[]): Set<number> {
  const shadowed = new Set<number>();

  // Precompute matching ')' index for every '(' token in O(N)
  const matchClose = new Map<number, number>();
  const stack: number[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.type === 'operator' && t.value === '(') {
      stack.push(i);
    } else if (t.type === 'operator' && t.value === ')') {
      const openIdx = stack.pop();
      if (openIdx !== undefined) {
        matchClose.set(openIdx, i);
      }
    }
  }

  const splitTopLevelArgs = (openIdx: number, closeIdx: number): Array<[number, number]> => {
    const args: Array<[number, number]> = [];
    let argStart = openIdx + 1;
    let depth = 0;
    for (let i = openIdx + 1; i < closeIdx; i++) {
      const t = tokens[i];
      if (t.type === 'operator') {
        if (t.value === '(') depth++;
        else if (t.value === ')') depth = Math.max(0, depth - 1);
        else if (t.value === ',' && depth === 0) {
          args.push([argStart, i]);
          argStart = i + 1;
        }
      }
    }
    args.push([argStart, closeIdx]);
    return args;
  };

  const singleUnqualifiedIdent = (start: number, end: number): number | null => {
    let found: number | null = null;
    for (let i = start; i < end; i++) {
      if (tokens[i].type === 'whitespace') continue;
      if (found !== null) return null;
      if (tokens[i].type !== 'identifier' || tokens[i].value.includes('$')) return null;
      found = i;
    }
    return found;
  };

  const walk = (start: number, end: number, activeShadows: Set<string>): void => {
    let i = start;
    while (i < end) {
      const tok = tokens[i];
      if (tok.type === 'identifier') {
        const { stripped } = stripXlfnPrefix(tok.value);
        const lower = stripped.toLowerCase();
        const nextIdx = findNextNonWsIdx(tokens, i);
        const next = nextIdx >= 0 && nextIdx < end ? tokens[nextIdx] : undefined;

        if (
          (lower === 'let' || lower === 'lambda') &&
          next &&
          next.type === 'operator' &&
          next.value === '('
        ) {
          const closeIdx = matchClose.get(nextIdx);
          if (closeIdx !== undefined && closeIdx < end) {
            const args = splitTopLevelArgs(nextIdx, closeIdx);
            if (lower === 'let' && args.length >= 3) {
              const localShadows = new Set(activeShadows);
              const pairCount = Math.floor((args.length - 1) / 2);
              for (let p = 0; p < pairCount; p++) {
                const [nameStart, nameEnd] = args[p * 2];
                const [valStart, valEnd] = args[p * 2 + 1];
                const declIdx = singleUnqualifiedIdent(nameStart, nameEnd);
                if (declIdx !== null) {
                  shadowed.add(declIdx);
                  // Evaluate value expression BEFORE binding declName into localShadows
                  walk(valStart, valEnd, localShadows);
                  localShadows.add(stripXlfnPrefix(tokens[declIdx].value).stripped.toLowerCase());
                } else {
                  walk(nameStart, nameEnd, localShadows);
                  walk(valStart, valEnd, localShadows);
                }
              }
              for (let r = pairCount * 2; r < args.length; r++) {
                walk(args[r][0], args[r][1], localShadows);
              }
              i = closeIdx + 1;
              continue;
            }
            if (lower === 'lambda' && args.length >= 2) {
              const localShadows = new Set(activeShadows);
              for (let p = 0; p < args.length - 1; p++) {
                const [pStart, pEnd] = args[p];
                const declIdx = singleUnqualifiedIdent(pStart, pEnd);
                if (declIdx !== null) {
                  shadowed.add(declIdx);
                  localShadows.add(stripXlfnPrefix(tokens[declIdx].value).stripped.toLowerCase());
                } else {
                  walk(pStart, pEnd, localShadows);
                }
              }
              const [bodyStart, bodyEnd] = args[args.length - 1];
              walk(bodyStart, bodyEnd, localShadows);
              i = closeIdx + 1;
              continue;
            }
          }
        }

        if (activeShadows.size > 0 && activeShadows.has(lower)) {
          const prev = findPrevNonWs(tokens, i);
          const precededByBang = prev?.type === 'operator' && prev.value === '!';
          const followedByBang = next?.type === 'operator' && next.value === '!';
          const followedByBracket = next?.type === 'bracket';
          if (!precededByBang && !followedByBang && !followedByBracket) {
            shadowed.add(i);
          }
        }
      }
      i++;
    }
  };

  walk(0, tokens.length, new Set());
  return shadowed;
}

/**
 * Locate all defined name usages in an Excel formula, respecting:
 * - String literals & quoted sheet names (never matched)
 * - Sheet qualification: Sheet2!LocalName matches Sheet2's local name only
 * - External workbook qualification: [1]Sheet1!SomeName is NOT a local defined name
 * - Scope shadowing: unqualified name in Sheet1 binds Sheet1's local name before Workbook global name
 * - Local LET(...) and LAMBDA(...) parameter shadowing
 * - Cell addresses (A1, $B$5) and structured table refs (Table1[Col]) are skipped
 * - LAMBDA named functions (MyFunc(...)) ARE matched if present in defined names
 */
export function findDefinedNamesInFormula(
  formula: string,
  targets: ResolvableNameTarget[],
  sheetNameToIndex: Map<string, number>,
  currentSheetIndex: number | null,
  prebuiltByLowerName?: Map<string, ResolvableNameTarget[]>,
  prebuiltTokens?: FormulaToken[],
): FormulaNameHit[] {
  if (!formula || targets.length === 0) return [];

  const byLowerName = prebuiltByLowerName ?? buildTargetsByLowerName(targets);
  const tokens = prebuiltTokens ?? tokenizeExcelFormula(formula);
  const lowerFormula = formula.toLowerCase();
  const localShadowed =
    lowerFormula.includes('let') || lowerFormula.includes('lambda')
      ? computeLocalShadowedTokenIndices(tokens)
      : null;
  const hits: FormulaNameHit[] = [];

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.type !== 'identifier') continue;
    if (localShadowed?.has(i)) continue;

    // Skip cell references with '$' (defined names cannot contain '$')
    if (tok.value.includes('$')) continue;

    // Skip sheet name prefixes before '!' (e.g. Sheet1 in Sheet1!A1)
    // and first sheet in a 3D sheet range (e.g. Sheet1 in Sheet1:Sheet3!A1)
    const nextIdx = findNextNonWsIdx(tokens, i);
    const next = nextIdx >= 0 ? tokens[nextIdx] : undefined;
    if (next && next.type === 'operator' && next.value === '!') {
      continue;
    }
    if (next && next.type === 'operator' && next.value === ':') {
      const sheet2Idx = findNextNonWsIdx(tokens, nextIdx);
      const sheet2 = sheet2Idx >= 0 ? tokens[sheet2Idx] : undefined;
      if (sheet2 && (sheet2.type === 'identifier' || sheet2.type === 'quotedSheet')) {
        const afterSheet2Idx = findNextNonWsIdx(tokens, sheet2Idx);
        const afterSheet2 = afterSheet2Idx >= 0 ? tokens[afterSheet2Idx] : undefined;
        if (afterSheet2 && afterSheet2.type === 'operator' && afterSheet2.value === '!') {
          continue;
        }
      }
    }

    // Skip structured table name right before '[' (e.g. Table1[Col])
    if (next && next.type === 'bracket') {
      continue;
    }

    // Handle _xlfn. prefix for LAMBDA/modern named functions
    let lookupName = tok.value;
    let matchStart = tok.start;
    if (lookupName.toLowerCase().startsWith('_xlfn.')) {
      lookupName = lookupName.slice(6);
      matchStart = tok.start + 6;
    }

    const candidates = byLowerName.get(lookupName.toLowerCase());
    if (!candidates || candidates.length === 0) continue;

    // Double check it's not a plain cell address (defined names can't be cell addresses anyway,
    // except legacy edge cases)
    if (isCellReferenceLike(lookupName)) continue;

    // Check if preceded by '!' (qualified reference like Sheet2!TaxRate or [1]Sheet1!TaxRate)
    const prevIdx = findPrevNonWsIdx(tokens, i);
    const prev = prevIdx >= 0 ? tokens[prevIdx] : undefined;
    if (prev && prev.type === 'operator' && prev.value === '!') {
      const qualIdx = findPrevNonWsIdx(tokens, prevIdx);
      if (qualIdx < 0) continue;
      const qualTok = tokens[qualIdx];

      // Check if there is a bracket token right before an unquoted sheet name: [1]Sheet1!Name
      const beforeQual = findPrevNonWs(tokens, qualIdx);
      if (beforeQual && beforeQual.type === 'bracket') {
        // External workbook reference — do not treat as local defined name
        continue;
      }

      const parsed = parseSheetQualifier(qualTok);
      if (!parsed || parsed.isExternal) continue;

      const qualifiedSheetIdx = sheetNameToIndex.get(parsed.sheetName.toLowerCase());
      if (qualifiedSheetIdx === undefined) continue;

      // Look for local name on that specific sheet first, then fallback to workbook-global
      const localMatch = candidates.find((c) => c.localSheetId === qualifiedSheetIdx);
      const matched = localMatch ?? candidates.find((c) => c.localSheetId === null);
      if (matched) {
        hits.push({
          targetId: matched.id,
          start: matchStart,
          end: tok.end,
          matchedText: formula.slice(matchStart, tok.end),
          qualifierStart: qualTok.start,
          qualifierSheetIndex: qualifiedSheetIdx,
        });
      }
      continue;
    }

    // Unqualified identifier: check current sheet local scope first (shadowing), then workbook scope
    let matched: ResolvableNameTarget | undefined;
    if (currentSheetIndex !== null) {
      matched = candidates.find((c) => c.localSheetId === currentSheetIndex);
    }
    if (!matched) {
      matched = candidates.find((c) => c.localSheetId === null);
    }

    if (matched) {
      hits.push({
        targetId: matched.id,
        start: matchStart,
        end: tok.end,
        matchedText: formula.slice(matchStart, tok.end),
      });
    }
  }

  return hits;
}

export interface NameRewriteSpec {
  newName: string;
  /** Present whenever scope changed (null = widened to Workbook, number = narrowed/moved to Sheet) */
  scopeChanged?: boolean;
  oldLocalSheetId?: number | null;
  newLocalSheetId?: number | null;
  /** When set, replaces the entire name reference (including any sheet qualifier) with this inlined expression */
  inlineFormula?: string;
}

/**
 * Format a defined name's RefersTo formula for safe inlining into another formula.
 * Wraps compound expressions (with top-level binary operators like +, -, *, /, &, =, <, >, ,)
 * in parentheses to preserve operator precedence, while keeping atomic ranges/literals/calls clean.
 */
export function formatInlineExpression(refersTo: string): string {
  const trimmed = refersTo.trim();
  const body = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
  if (!body) return '""';

  const tokens = tokenizeExcelFormula(body);
  let parenDepth = 0;
  let hasTopLevelOperator = false;

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.type === 'operator') {
      if (tok.value === '(') {
        parenDepth++;
      } else if (tok.value === ')') {
        parenDepth = Math.max(0, parenDepth - 1);
      } else if (
        parenDepth === 0 &&
        '+-*/^&=<>'.includes(tok.value)
      ) {
        // Ignore leading unary +/- at index 0
        if (!(i === 0 && (tok.value === '+' || tok.value === '-'))) {
          hasTopLevelOperator = true;
          break;
        }
      } else if (parenDepth === 0 && tok.value === ',') {
        hasTopLevelOperator = true;
        break;
      }
    } else if (tok.type === 'whitespace' && parenDepth === 0) {
      // Excel range intersection operator: space between two range expressions (e.g. A1:C5 B2:D6)
      const prev = findPrevNonWs(tokens, i);
      const nextIdx = findNextNonWsIdx(tokens, i);
      const next = nextIdx >= 0 ? tokens[nextIdx] : undefined;
      const prevEndsExpr =
        prev !== undefined &&
        (prev.type === 'identifier' ||
          prev.type === 'bracket' ||
          (prev.type === 'operator' && (prev.value === ')' || prev.value === '%')));
      const nextStartsExpr =
        next !== undefined &&
        (next.type === 'identifier' ||
          next.type === 'quotedSheet' ||
          next.type === 'bracket' ||
          (next.type === 'operator' && next.value === '('));
      if (prevEndsExpr && nextStartsExpr) {
        hasTopLevelOperator = true;
        break;
      }
    }
  }

  return hasTopLevelOperator ? `(${body})` : body;
}

export function formatExcelSheetPrefix(sheetName: string): string {
  const needsQuote =
    !sheetName ||
    !/^[\p{L}_][\p{L}\p{N}_]*$/u.test(sheetName) ||
    isCellReferenceLike(sheetName);
  return needsQuote ? `'${sheetName.replace(/'/g, "''")}'` : sheetName;
}

/**
 * Rewrite defined name occurrences in a formula according to a targetId -> newName (or scope change) map.
 * Properly handles all three scope transitions:
 * 1. Workbook -> Sheet: adds 'TargetSheet'! prefix for unqualified refs on other sheets
 * 2. Sheet -> Workbook: strips redundant/invalid 'OldSheet'! prefix
 * 3. SheetA -> SheetB: replaces 'SheetA'! with 'SheetB'! (or strips inside SheetB, adds inside SheetA)
 */
export function rewriteFormulaDefinedNames(
  formula: string,
  targets: ResolvableNameTarget[],
  renameById: Map<string, string | NameRewriteSpec>,
  sheetNameToIndex: Map<string, number>,
  currentSheetIndex: number | null,
  sheetIndexToName?: Map<number, string>,
  skipTargetId?: string,
  prebuiltByLowerName?: Map<string, ResolvableNameTarget[]>,
): { formula: string; count: number } {
  if (!formula || renameById.size === 0) {
    return { formula, count: 0 };
  }

  const hits = findDefinedNamesInFormula(
    formula,
    targets,
    sheetNameToIndex,
    currentSheetIndex,
    prebuiltByLowerName,
  );
  const replacements: TextReplacement[] = [];

  for (const hit of hits) {
    if (skipTargetId && hit.targetId === skipTargetId) continue;
    const rawSpec = renameById.get(hit.targetId);
    if (!rawSpec) continue;
    const spec: NameRewriteSpec =
      typeof rawSpec === 'string' ? { newName: rawSpec } : rawSpec;

    const hasQualifier = hit.qualifierStart !== undefined;

    // Inline Replacement: substitute entire reference (including any 'Sheet'! qualifier)
    if (spec.inlineFormula !== undefined) {
      const replaceStart = hasQualifier ? hit.qualifierStart! : hit.start;
      const inlined = formatInlineExpression(spec.inlineFormula);
      replacements.push({
        start: replaceStart,
        end: hit.end,
        replacement: inlined,
      });
      continue;
    }

    if (spec.scopeChanged && sheetIndexToName) {
      const nextScope = spec.newLocalSheetId ?? null;
      let replaceStart = hasQualifier ? hit.qualifierStart! : hit.start;
      let replacement: string;

      if (nextScope === null) {
        // Widened to Workbook scope: strip old sheet qualifier so 'OldSheet'!Name -> NewName
        replacement = spec.newName;
      } else if (nextScope === currentSheetIndex) {
        // Now local to current sheet: no sheet qualifier needed
        replacement = spec.newName;
      } else {
        // Local to another sheet: always qualify with 'NewTargetSheet'!NewName
        const targetSheetName = sheetIndexToName.get(nextScope);
        replacement = targetSheetName
          ? `${formatExcelSheetPrefix(targetSheetName)}!${spec.newName}`
          : spec.newName;
      }

      const originalSlice = formula.slice(replaceStart, hit.end);
      if (replacement !== originalSlice) {
        replacements.push({
          start: replaceStart,
          end: hit.end,
          replacement,
        });
      }
      continue;
    }

    // Plain rename without scope change
    if (spec.newName !== hit.matchedText) {
      replacements.push({
        start: hit.start,
        end: hit.end,
        replacement: spec.newName,
      });
    }
  }

  if (replacements.length === 0) {
    return { formula, count: 0 };
  }

  return {
    formula: applyTextReplacements(formula, replacements),
    count: replacements.length,
  };
}

/**
 * Remap 1-based external link indices inside a formula (e.g., [2] -> [1])
 * after orphaned externalLink entries have been deleted from workbook.xml.
 */
export function remapExternalLinkIndicesInFormula(
  formula: string,
  indexMap: Map<number, number>,
): { formula: string; count: number } {
  if (!formula || indexMap.size === 0) {
    return { formula, count: 0 };
  }

  const tokens = tokenizeExcelFormula(formula);
  const replacements: TextReplacement[] = [];

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.type === 'bracket') {
      const prev = findPrevNonWs(tokens, i);
      const isStructuredRef =
        prev && (prev.type === 'identifier' || prev.type === 'bracket');
      if (isStructuredRef) continue;

      const m = /^\[(\d+)\]$/.exec(tok.value);
      if (m) {
        const oldIdx = Number.parseInt(m[1], 10);
        const newIdx = indexMap.get(oldIdx);
        if (newIdx !== undefined && newIdx !== oldIdx) {
          replacements.push({
            start: tok.start,
            end: tok.end,
            replacement: `[${newIdx}]`,
          });
        }
      }
    } else if (tok.type === 'quotedSheet') {
      // Replace [N] inside quoted sheet name like '[2]Sheet 1' -> '[1]Sheet 1'
      let changed = false;
      const updated = tok.value.replace(/\[(\d+)\]/g, (full, numStr: string) => {
        const oldIdx = Number.parseInt(numStr, 10);
        const newIdx = indexMap.get(oldIdx);
        if (newIdx !== undefined && newIdx !== oldIdx) {
          changed = true;
          return `[${newIdx}]`;
        }
        return full;
      });
      if (changed) {
        replacements.push({
          start: tok.start,
          end: tok.end,
          replacement: updated,
        });
      }
    }
  }

  if (replacements.length === 0) {
    return { formula, count: 0 };
  }

  return {
    formula: applyTextReplacements(formula, replacements),
    count: replacements.length,
  };
}

export interface IndirectNameHit {
  targetId: string;
  start: number;
  end: number;
  matchKind: 'exact' | 'prefix';
}

/**
 * Scan INDIRECT(...) calls inside an Excel formula for string literals that reference
 * defined names either directly (`INDIRECT("TotalRevenue")`, `INDIRECT("Sheet1!LocalRev")`)
 * or via dynamic prefix concatenation (`INDIRECT("Rev_" & $B$1)`).
 * These references are non-rewritable safety hints to prevent accidental deletion.
 */
export function findIndirectNameRefsInFormula(
  formula: string,
  targets: ResolvableNameTarget[],
  sheetNameToIndex: Map<string, number>,
  currentSheetIndex: number | null,
  prebuiltByLowerName?: Map<string, ResolvableNameTarget[]>,
  prebuiltTokens?: FormulaToken[],
): IndirectNameHit[] {
  if (!formula || targets.length === 0) return [];
  if (!formula.toLowerCase().includes('indirect')) return [];

  const byLowerName = prebuiltByLowerName ?? buildTargetsByLowerName(targets);
  const tokens = prebuiltTokens ?? tokenizeExcelFormula(formula);
  const hits: IndirectNameHit[] = [];
  const seenTargets = new Set<string>();

  const parseQuotedSheetAndName = (raw: string): { sheetIdx: number | null | 'missing'; namePart: string } => {
    const trimmed = raw.trim();
    const quotedMatch = /^'((?:[^']|'')+)'!(.+)$/.exec(trimmed);
    if (quotedMatch) {
      const sheetRaw = quotedMatch[1].replace(/''/g, "'");
      if (sheetRaw.includes('[')) return { sheetIdx: 'missing', namePart: '' };
      const idx = sheetNameToIndex.get(sheetRaw.toLowerCase());
      return { sheetIdx: idx ?? 'missing', namePart: quotedMatch[2].trim() };
    }
    const bangIdx = trimmed.indexOf('!');
    if (bangIdx > 0) {
      const sheetRaw = trimmed.slice(0, bangIdx).trim();
      if (sheetRaw.includes('[')) return { sheetIdx: 'missing', namePart: '' };
      const idx = sheetNameToIndex.get(sheetRaw.toLowerCase());
      return { sheetIdx: idx ?? 'missing', namePart: trimmed.slice(bangIdx + 1).trim() };
    }
    return { sheetIdx: null, namePart: trimmed };
  };

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.type !== 'identifier') continue;
    const { stripped } = stripXlfnPrefix(tok.value);
    if (stripped.toLowerCase() !== 'indirect') continue;

    const openIdx = findNextNonWsIdx(tokens, i);
    if (openIdx < 0 || tokens[openIdx].type !== 'operator' || tokens[openIdx].value !== '(') {
      continue;
    }

    // Find end of first argument (comma at depth 0 or matching ')')
    let depth = 0;
    let firstArgEnd = -1;
    for (let j = openIdx + 1; j < tokens.length; j++) {
      const t = tokens[j];
      if (t.type === 'operator') {
        if (t.value === '(') depth++;
        else if (t.value === ')') {
          if (depth === 0) {
            firstArgEnd = j;
            break;
          }
          depth--;
        } else if (t.value === ',' && depth === 0) {
          firstArgEnd = j;
          break;
        }
      }
    }
    if (firstArgEnd < 0) continue;

    let isDynamicConcat = false;
    const stringTokens: FormulaToken[] = [];
    for (let j = openIdx + 1; j < firstArgEnd; j++) {
      const t = tokens[j];
      if (t.type === 'string') {
        stringTokens.push(t);
      } else if (t.type === 'operator' && t.value === '&') {
        isDynamicConcat = true;
      } else if (t.type === 'identifier') {
        const sLower = stripXlfnPrefix(t.value).stripped.toLowerCase();
        if (sLower === 'concat' || sLower === 'concatenate' || sLower === 'textjoin') {
          isDynamicConcat = true;
        }
      }
    }

    for (const strTok of stringTokens) {
      const unescaped = strTok.value.slice(1, -1).replace(/""/g, '"');
      const { sheetIdx, namePart } = parseQuotedSheetAndName(unescaped);
      if (sheetIdx === 'missing' || !namePart) continue;
      if (isCellReferenceLike(namePart)) continue;

      const lowerPart = namePart.toLowerCase();

      // 1. Exact match
      const exactGroup = byLowerName.get(lowerPart);
      if (exactGroup && exactGroup.length > 0) {
        const resolved =
          sheetIdx !== null
            ? (exactGroup.find((c) => c.localSheetId === sheetIdx) ??
              exactGroup.find((c) => c.localSheetId === null))
            : (currentSheetIndex !== null
                ? exactGroup.find((c) => c.localSheetId === currentSheetIndex)
                : undefined) ?? exactGroup.find((c) => c.localSheetId === null);
        if (resolved && !seenTargets.has(resolved.id)) {
          seenTargets.add(resolved.id);
          hits.push({
            targetId: resolved.id,
            start: strTok.start,
            end: strTok.end,
            matchKind: 'exact',
          });
        }
      }

      // 2. Dynamic prefix match (e.g. INDIRECT("Rev_" & $B$1))
      if (
        isDynamicConcat &&
        namePart.length >= 2 &&
        !/[!:[\]\s]/.test(namePart)
      ) {
        for (const t of targets) {
          if (seenTargets.has(t.id)) continue;
          if (!t.name.toLowerCase().startsWith(lowerPart)) continue;
          const scopeMatches =
            sheetIdx !== null
              ? t.localSheetId === sheetIdx || t.localSheetId === null
              : t.localSheetId === null || t.localSheetId === currentSheetIndex;
          if (!scopeMatches) continue;
          seenTargets.add(t.id);
          hits.push({
            targetId: t.id,
            start: strTok.start,
            end: strTok.end,
            matchKind: 'prefix',
          });
        }
      }
    }
  }

  return hits;
}

function parseExcelColNumber(col: string): number {
  let num = 0;
  const upper = col.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num;
}

/**
 * Compute how many cells an OOXML A1 range string (e.g. "D2:D5000" or "A1:C10") covers.
 * Supports space-separated multi-area refs; returns at least 1.
 */
export function countA1RangeCells(ref: string): number {
  const trimmed = ref.trim();
  if (!trimmed) return 1;
  let total = 0;
  for (const part of trimmed.split(/\s+/)) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(part);
    if (!m) continue;
    const c1 = parseExcelColNumber(m[1]);
    const r1 = Number.parseInt(m[2], 10);
    if (m[3] && m[4]) {
      const c2 = parseExcelColNumber(m[3]);
      const r2 = Number.parseInt(m[4], 10);
      total += (Math.abs(c2 - c1) + 1) * (Math.abs(r2 - r1) + 1);
    } else {
      total += 1;
    }
  }
  return Math.max(1, total);
}
