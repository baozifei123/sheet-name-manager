/**
 * Validation & classification rules for Word / WPS Writer Bookmarks.
 */

const PROTECTED_PREFIXES = ['_toc', '_ref', '_hlt'];
const JUNK_PREFIXES = ['_hlk', 'ole_link'];
const JUNK_EXACT = new Set(['_goback']);

export function isHiddenBookmarkName(name: string): boolean {
  return name.startsWith('_');
}

export function isProtectedBookmarkName(name: string): boolean {
  const lower = name.toLowerCase();
  return PROTECTED_PREFIXES.some((p) => lower.startsWith(p));
}

export function isJunkBookmarkName(name: string): boolean {
  const lower = name.toLowerCase();
  if (JUNK_EXACT.has(lower)) return true;
  return JUNK_PREFIXES.some((p) => lower.startsWith(p));
}

export interface BookmarkValidationResult {
  valid: boolean;
  errorCode?: 'empty' | 'tooLong' | 'invalidStart' | 'invalidChars' | 'duplicate';
}

/**
 * Word / WPS Bookmark naming rules:
 * - 1 to 40 characters
 * - Must start with a Unicode letter or underscore
 * - Remaining characters: Unicode letters, digits, or underscore (no spaces, hyphens, or dots)
 * - Case-insensitive uniqueness per document
 */
export function validateBookmarkName(
  rawName: string,
  existingLowerNames: Set<string>,
  ignoreLowerName?: string,
): BookmarkValidationResult {
  const name = rawName.trim();
  if (!name) {
    return { valid: false, errorCode: 'empty' };
  }
  if (name.length > 40) {
    return { valid: false, errorCode: 'tooLong' };
  }
  if (!/^[\p{L}_]/u.test(name)) {
    return { valid: false, errorCode: 'invalidStart' };
  }
  if (!/^[\p{L}_][\p{L}\p{N}_]*$/u.test(name)) {
    return { valid: false, errorCode: 'invalidChars' };
  }
  const lower = name.toLowerCase();
  if (lower !== ignoreLowerName?.toLowerCase() && existingLowerNames.has(lower)) {
    return { valid: false, errorCode: 'duplicate' };
  }
  return { valid: true };
}
