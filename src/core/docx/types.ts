export type DocxDiagnosticCategory =
  | 'junk'
  | 'protected'
  | 'hidden'
  | 'empty'
  | 'unused'
  | 'crossStructure'
  | 'unpaired';

export type DocxReferenceSourceType =
  | 'hyperlink'
  | 'ref'
  | 'pageref'
  | 'noteref'
  | 'hyperlinkField';

export interface DocxBookmarkReference {
  sourceType: DocxReferenceSourceType;
  partPath: string;
  partLabel: string;
  instruction: string;
  targetName: string;
  matchStart: number;
  matchEnd: number;
}

export interface DocxDanglingReference {
  sourceType: DocxReferenceSourceType;
  partPath: string;
  partLabel: string;
  instruction: string;
  missingBookmarkName: string;
}

export interface DocxBookmarkEntry {
  id: string;
  xmlId: string;
  name: string;
  partPath: string;
  partLabel: string;
  /** Trimmed single-line preview (up to 160 chars) */
  textPreview: string;
  /** Full extracted text between bookmarkStart and bookmarkEnd */
  fullText: string;
  isEmpty: boolean;
  isHidden: boolean;
  isProtected: boolean;
  isJunk: boolean;
  isCrossStructure: boolean;
  /** True if offline surgical text fill is safe (single-paragraph plain runs or empty anchor) */
  isTextEditable: boolean;
  hasEndMarker: boolean;
  categories: DocxDiagnosticCategory[];
  references: DocxBookmarkReference[];
}

export interface DocxDiagnosticSummary {
  total: number;
  protected: number;
  junk: number;
  hidden: number;
  empty: number;
  unused: number;
  crossStructure: number;
  danglingRefs: number;
  healthy: number;
}

export interface DocxAnalysis {
  fileName: string;
  filePath?: string;
  fileSize: number;
  hasMacros: boolean;
  scannedParts: string[];
  bookmarks: DocxBookmarkEntry[];
  danglingReferences: DocxDanglingReference[];
  summary: DocxDiagnosticSummary;
  healthScore: number;
  warnings: string[];
}

export interface DocxBookmarkDraft {
  id: string;
  xmlId: string;
  partPath: string;
  originalName: string;
  name: string;
  originalText: string;
  text: string;
  isTextEditable: boolean;
  isProtected: boolean;
}

export interface DocxCleanupRule {
  removeJunk: boolean;
  removeEmpty: boolean;
  removeHidden: boolean;
  removeUnused: boolean;
  protectSystemBookmarks: boolean;
  protectReferenced: boolean;
}

export const DEFAULT_DOCX_CLEANUP_RULE: DocxCleanupRule = {
  removeJunk: true,
  removeEmpty: false,
  removeHidden: false,
  removeUnused: false,
  protectSystemBookmarks: true,
  protectReferenced: true,
};

export interface DocxWritePlan {
  drafts: DocxBookmarkDraft[];
}

export interface DocxWriteSummary {
  originalCount: number;
  finalCount: number;
  removedCount: number;
  renamedCount: number;
  textFilledCount: number;
  rewrittenRefCount: number;
  rewrittenPartCount: number;
  setUpdateFields: boolean;
}

export interface DocxWriteResult {
  bytes: Uint8Array;
  summary: DocxWriteSummary;
}

export interface ImportedBookmarkFillRow {
  name: string;
  newName?: string;
  text?: string;
}
