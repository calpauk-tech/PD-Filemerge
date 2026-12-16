export type AppStep = 'upload' | 'master_format' | 'map_outliers' | 'review_export';

export type CellPrimitive = string | number | boolean | null;

/**
 * Preserves the exact cell type, raw value, Excel number/date format, and display text
 * exactly as entered by the customer without reformatting, trimming, or coercing values.
 */
export interface RawCellValue {
  readonly t: 's' | 'n' | 'b' | 'e' | 'd';
  readonly v: string | number | boolean | Date;
  readonly z?: string;
  readonly w?: string;
}

/**
 * Anchors every parsed column to its immutable numeric column index in the source sheet.
 * Prevents duplicate headers within the same file from colliding or overwriting values.
 */
export interface ParsedColumn {
  index: number;
  rawHeader: string;
  uniqueHeader: string;
  normalizedHeader: string;
  sampleValues: string[];
  nonEmptyCount: number;
}

/**
 * Atomic, immutable unit of employee data.
 * Every cell value is locked strictly to this row and its source column index so
 * values can never shift or leak between employees.
 */
export interface EmployeeRowRecord {
  readonly recordId: string;
  readonly fileId: string;
  readonly fileName: string;
  readonly sheetName: string;
  readonly originalRowNumber: number; // 1-based Excel row number (row 1 = headers, row 2+ = data)
  readonly cellsByColIndex: Readonly<Record<number, RawCellValue | null>>;
}

export interface UploadedSpreadsheet {
  id: string;
  fileName: string;
  fileSize: number;
  fileType: 'xlsx' | 'xls' | 'csv';
  sheetName: string;
  totalSheets: number;
  columns: ParsedColumn[];
  rows: EmployeeRowRecord[];
  skippedBlankRows: number;
  skippedHiddenRows: number;
  /** Order-sensitive normalized header signature */
  headerSignature: string;
  /** Order-insensitive normalized header set signature */
  headerSetSignature: string;
  parseError?: string;
}

/**
 * Master column definition keyed by stable `id`.
 * Renaming `name` (in Step 2 or right before export in Step 4) never breaks existing mappings.
 */
export interface MasterColumn {
  id: string;
  name: string;
}

export interface FormatCluster {
  signature: string;
  headers: string[];
  fileIds: string[];
  fileNames: string[];
  totalRows: number;
  isRecommended: boolean;
}

export type MappingMatchKind = 'exact' | 'auto' | 'manual' | 'unmapped';

export const IGNORE_COLUMN_TARGET = '__IGNORE__';

export interface FileColumnMapping {
  fileId: string;
  /** Maps source column index -> MasterColumn.id or IGNORE_COLUMN_TARGET */
  colIndexToMasterId: Record<number, string>;
  /** Tracks how each column was mapped for visual clarity */
  matchKinds: Record<number, MappingMatchKind>;
  /** Optional static value for master columns missing in this file (defaults to empty string '') */
  missingColumnDefaults: Record<string, string>;
}

export type FileAlignmentStatus =
  | 'exact_match'       // Same columns in the exact same order
  | 'reordered_match'   // Same columns, different order (auto-aligned)
  | 'outlier_resolved'  // Outlier schema where all columns are explicitly handled/auto-mapped with no collisions
  | 'outlier_attention'; // Outlier with unmapped source columns, missing master columns, or target collisions

export interface FileAlignmentSummary {
  fileId: string;
  status: FileAlignmentStatus;
  exactCount: number;
  autoMatchedCount: number;
  manualMappedCount: number;
  unmappedSourceCols: ParsedColumn[];
  missingMasterCols: MasterColumn[];
  /** Master column IDs that have >1 source column mapped to them in this file */
  duplicateMasterTargetIds: string[];
  isReorderedOnly: boolean;
}

export interface OutlierSchemaGroup {
  signature: string;
  files: UploadedSpreadsheet[];
  representativeFile: UploadedSpreadsheet;
  hasIndividualDivergence: boolean;
  hasCollisions: boolean;
  unmappedCount: number;
  missingMasterCount: number;
}

export interface MergedRowWithLineage {
  readonly recordId: string;
  readonly mergedRowNumber: number; // 1-based data index (1, 2, 3...)
  readonly fileId: string;
  readonly fileName: string;
  readonly sheetName: string;
  readonly originalRowNumber: number;
  readonly fileAlignmentLabel: string;
  /** Exact verbatim display text keyed by MasterColumn.id (for preview, search, and duplicate review) */
  readonly valuesByMasterId: Readonly<Record<string, string>>;
  /** Exact untouched original cell objects keyed by MasterColumn.id (for lossless Excel export) */
  readonly rawCellsByMasterId: Readonly<Record<string, RawCellValue | null>>;
}

export type DuplicateMatchKind = 'column' | 'full_name';

export interface DuplicateDetectionConfig {
  /** Master column IDs actively checked for duplicates (Email auto-selected by default when detected) */
  checkedColumnIds: string[];
  /** Optional combined First + Last Name (or Full Name) duplicate check */
  checkFullName: boolean;
  /** Helper auto-detected IDs for identity previews and Full Name checks */
  emailColumnId: string | null;
  firstNameColumnId: string | null;
  lastNameColumnId: string | null;
  fullNameColumnId: string | null;
}

export interface DuplicateGroup {
  groupId: string;
  kind: DuplicateMatchKind;
  /** Master column IDs whose values caused this duplicate match (used to highlight offending cells) */
  columnIds: string[];
  /** Display name of the field, e.g. "Email", "S.ID", "Full Name" */
  fieldName: string;
  /** Concise label shown in Review UI & Excluded Employees sheet, e.g. "Duplicate Email", "Duplicate S.ID" */
  reasonLabel: string;
  matchValue: string;
  records: MergedRowWithLineage[];
}

/**
 * Strictly locks any inline cell edit to an immutable source record identity
 * (recordId + fileId + originalRowNumber) and MasterColumn.id so edits can
 * never drift or apply to another employee row.
 */
export interface CellEditTarget {
  readonly recordId: string;
  readonly fileId: string;
  readonly originalRowNumber: number;
  readonly masterColId: string;
}

export interface CellEditOverride extends CellEditTarget {
  readonly value: string;
}

