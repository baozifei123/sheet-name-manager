export type DiagnosticCategory =
  | 'error'
  | 'external'
  | 'hidden'
  | 'unused'
  | 'conflict'
  | 'builtin'
  | 'dynamicRef';

export type ReferenceSourceType =
  | 'cell'
  | 'definedName'
  | 'dataValidation'
  | 'conditionalFormatting'
  | 'table'
  | 'chart'
  | 'pivotTable'
  | 'sparkline'
  | 'control'
  | 'queryTable'
  | 'indirect';

export interface SheetInfo {
  /** 0-based index matching OOXML localSheetId */
  index: number;
  sheetId: string;
  name: string;
  rId: string;
  /** Normalized zip entry path, e.g. xl/worksheets/sheet1.xml */
  path: string;
  state: 'visible' | 'hidden' | 'veryHidden';
}

export interface ExternalLinkInfo {
  /** 1-based index used inside formulas like [1]Sheet1!A1 */
  index: number;
  rId: string;
  /** Zip path, e.g. xl/externalLinks/externalLink1.xml */
  path: string;
  /** Target file path/name resolved from externalLink*.xml.rels if available */
  target: string;
  /** Where this external link is still referenced (excluding definedNames being deleted) */
  referenceCount: number;
}

export interface NameReference {
  sourceType: ReferenceSourceType;
  filePath: string;
  sheetName?: string;
  /** Cell coord (e.g. B5 or B2 (shared B2:B100)), defined name, sqref, chart title/file, or pivot cache */
  location: string;
  formula: string;
  matchStart: number;
  matchEnd: number;
  /** True for L1 + chart formulas; false for pivotTable/control/indirect data sources (highlight only) */
  rewritable: boolean;
  /** Target defined name id if sourceType === 'definedName' */
  sourceNameId?: string;
  /** Shared/array formula range (e.g. D2:D5000) when the formula spans multiple cells */
  sharedRange?: string;
  /** Real number of cells covered by this reference (1 for normal formulas, N for shared/array) */
  affectedCellCount?: number;
}

export interface UpstreamDependency {
  targetId: string;
  targetName: string;
  scopeName: string;
}

export interface DefinedNameEntry {
  /** Stable key for UI tracking */
  id: string;
  name: string;
  /** Formula body without leading '=' (as stored in OOXML) */
  refersTo: string;
  /** null = workbook scope; 0-based sheet index = worksheet scope */
  localSheetId: number | null;
  scopeName: string;
  hidden: boolean;
  comment: string;
  /** Extra XML attributes preserved verbatim (e.g., customMenu, description, help, statusBar, xlm, vbProcedure) */
  extraAttributes: Record<string, string>;
  isBuiltIn: boolean;
  categories: DiagnosticCategory[];
  /** Specific error tokens found in refersTo, e.g. ['#REF!'] */
  errorTokens: string[];
  /** External link indices referenced in refersTo (1-based) or raw external book names */
  externalRefs: string[];
  references: NameReference[];
  /** Other defined names that this name's refersTo formula depends on */
  dependencies: UpstreamDependency[];
}

export interface DiagnosticSummary {
  total: number;
  builtIn: number;
  error: number;
  external: number;
  hidden: number;
  unused: number;
  conflict: number;
  dynamicRef: number;
  healthy: number;
}

export interface WorkbookAnalysis {
  fileName: string;
  filePath?: string;
  fileSize: number;
  hasMacros: boolean;
  sheets: SheetInfo[];
  externalLinks: ExternalLinkInfo[];
  names: DefinedNameEntry[];
  summary: DiagnosticSummary;
  /** 0 - 100 health score */
  healthScore: number;
  warnings: string[];
}

export interface DefinedNameDraft {
  id: string;
  /** Original name before edit (undefined for newly created names) */
  originalName?: string;
  /** Original localSheetId before edit */
  originalLocalSheetId?: number | null;
  name: string;
  refersTo: string;
  localSheetId: number | null;
  hidden: boolean;
  comment: string;
  extraAttributes: Record<string, string>;
}

export interface CleanupRule {
  removeErrors: boolean;
  removeExternal: boolean;
  removeHidden: boolean;
  removeUnused: boolean;
  /** Always keep _xlnm.* built-in names unless explicitly unchecked */
  protectBuiltIn: boolean;
  /** Protect names that still have active formula/chart/pivot references */
  protectReferenced: boolean;
  /** Protect names potentially referenced dynamically via INDIRECT(...) */
  protectDynamicRefs: boolean;
  /** Also remove orphaned xl/externalLinks/externalLink*.xml registrations */
  removeOrphanExternalLinks: boolean;
}

export const DEFAULT_CLEANUP_RULE: CleanupRule = {
  removeErrors: true,
  removeExternal: true,
  removeHidden: false,
  removeUnused: false,
  protectBuiltIn: true,
  protectReferenced: true,
  protectDynamicRefs: true,
  removeOrphanExternalLinks: true,
};

export interface WritePlan {
  drafts: DefinedNameDraft[];
  /** Original defined name IDs deleted with Inline Replacement (formulas expanded before deletion) */
  inlineDeletedIds?: string[];
  removeOrphanExternalLinks: boolean;
}

export interface WriteSummary {
  originalNameCount: number;
  finalNameCount: number;
  addedCount: number;
  removedCount: number;
  inlinedCount: number;
  modifiedCount: number;
  renamedCount: number;
  rewrittenFormulaCount: number;
  rewrittenFileCount: number;
  removedExternalLinkCount: number;
  remappedExternalLinkCount: number;
  pivotWarnings: Array<{
    oldName: string;
    newName: string;
    filePath: string;
    location: string;
  }>;
  setFullCalcOnLoad: boolean;
}

export interface WriteResult {
  bytes: Uint8Array;
  summary: WriteSummary;
}

export interface ImportedNameRow {
  name: string;
  refersTo: string;
  scope: string; // 'Workbook' or sheet name
  hidden: boolean;
  comment: string;
}
