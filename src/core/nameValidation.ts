/**
 * Validation rules for Excel / WPS Defined Names (OOXML ST_Xstring / Excel naming spec).
 */

const BUILTIN_PREFIXES = ['_xlnm.', '_xlfn.', '_xlpm.', '_xlws.'];
const BUILTIN_EXACT_NAMES = new Set([
  'print_area',
  'print_titles',
  '_filterdatabase',
  'criteria',
  'extract',
  'database',
]);

const RESERVED_SINGLE_NAMES = new Set(['c', 'r', 'true', 'false']);

// Max Excel column is XFD (16384), max row is 1048576
const A1_COORD_REGEX = /^([A-Za-z]{1,3})(\d{1,7})$/;
const R1C1_COORD_REGEX = /^[Rr]\d*[Cc]\d*$/;

function columnLettersToNumber(letters: string): number {
  let num = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num;
}

export function isCellReferenceLike(name: string): boolean {
  const a1 = A1_COORD_REGEX.exec(name);
  if (a1) {
    const col = columnLettersToNumber(a1[1]);
    const row = Number.parseInt(a1[2], 10);
    if (col >= 1 && col <= 16384 && row >= 1 && row <= 1048576) {
      return true;
    }
  }
  if (R1C1_COORD_REGEX.test(name)) {
    return true;
  }
  return false;
}

export function isBuiltInName(name: string): boolean {
  const lower = name.toLowerCase();
  return BUILTIN_PREFIXES.some((p) => lower.startsWith(p)) || BUILTIN_EXACT_NAMES.has(lower);
}

export interface NameValidationResult {
  valid: boolean;
  errorCode?:
    | 'empty'
    | 'tooLong'
    | 'invalidStart'
    | 'invalidChars'
    | 'reservedWord'
    | 'cellAddress'
    | 'duplicate';
}

/**
 * Validate a user-defined Excel/WPS name.
 */
export function validateDefinedName(
  rawName: string,
  existingKeys: Set<string>,
  localSheetId: number | null,
  ignoreKey?: string,
): NameValidationResult {
  const name = rawName.trim();
  if (!name) {
    return { valid: false, errorCode: 'empty' };
  }
  if (name.length > 255) {
    return { valid: false, errorCode: 'tooLong' };
  }

  // First character must be a Unicode letter, underscore, or backslash
  if (!/^[\p{L}_\\]/u.test(name)) {
    return { valid: false, errorCode: 'invalidStart' };
  }

  // Remaining characters can be Unicode letters, digits, underscore, period, question mark, or backslash
  if (!/^[\p{L}_\\][\p{L}\p{N}_.?\\]*$/u.test(name)) {
    return { valid: false, errorCode: 'invalidChars' };
  }

  if (RESERVED_SINGLE_NAMES.has(name.toLowerCase())) {
    return { valid: false, errorCode: 'reservedWord' };
  }

  if (isCellReferenceLike(name)) {
    return { valid: false, errorCode: 'cellAddress' };
  }

  const key = makeScopeKey(name, localSheetId);
  if (key !== ignoreKey && existingKeys.has(key)) {
    return { valid: false, errorCode: 'duplicate' };
  }

  return { valid: true };
}

/**
 * Excel name matching is case-insensitive within the same scope.
 */
export function makeScopeKey(name: string, localSheetId: number | null): string {
  const scopePart = localSheetId === null ? '__WB__' : `__SH_${localSheetId}__`;
  return `${scopePart}:${name.toLowerCase()}`;
}
