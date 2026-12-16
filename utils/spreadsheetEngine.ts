import * as XLSX from 'xlsx-js-style';
import JSZip from 'jszip';
import {
  IGNORE_COLUMN_TARGET,
  type CellEditOverride,
  type DuplicateDetectionConfig,
  type DuplicateGroup,
  type EmployeeRowRecord,
  type FileAlignmentSummary,
  type FileColumnMapping,
  type FormatCluster,
  type MappingMatchKind,
  type MasterColumn,
  type MergedRowWithLineage,
  type OutlierSchemaGroup,
  type ParsedColumn,
  type RawCellValue,
  type UploadedSpreadsheet,
} from '../types';

let idCounter = 0;
export const createLocalId = (prefix: string): string => {
  idCounter += 1;
  return `${prefix}_${Date.now().toString(36)}_${idCounter.toString(36)}`;
};

/**
 * Normalizes a column header for case/whitespace/punctuation-insensitive comparison.
 */
export const normalizeHeader = (header: string): string =>
  header
    .trim()
    .toLowerCase()
    .replace(/[_\-\/]+/g, ' ')
    .replace(/\s+/g, ' ');

/**
 * Computes a canonical order-sensitive signature for an array of column headers.
 */
export const computeHeaderSignature = (headers: string[]): string =>
  headers.map(normalizeHeader).join('||');

/**
 * Computes a canonical order-insensitive set signature for column headers.
 */
export const computeHeaderSetSignature = (headers: string[]): string =>
  [...headers].map(normalizeHeader).sort().join('||');

const isExcelDateFormat = (fmt: string | undefined): boolean => {
  if (!fmt) return false;
  const cleaned = fmt.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
  if (!cleaned || /^general$/i.test(cleaned.trim())) return false;
  if (/[0#]/.test(cleaned)) return false;
  return /[dmy]/i.test(cleaned);
};

/**
 * SheetJS SSF fails to format date strings containing unescaped dots (e.g. "dd.mm.yyyy")
 * because it treats "." as a decimal point. Escaping "." to "\." lets SSF render "30.05.2004".
 */
const escapeSsfDateDots = (fmt: string): string =>
  fmt.replace(/(\\.|\.)/g, (match) => (match === '.' ? '\\.' : match));

const localeToShortDateFormat = (locale: string): string | null => {
  try {
    const parts = new Intl.DateTimeFormat(locale, {
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
    }).formatToParts(new Date(2004, 4, 30));

    const pattern = parts
      .map((p) => {
        if (p.type === 'day') return 'dd';
        if (p.type === 'month') return 'mm';
        if (p.type === 'year') return 'yyyy';
        if (p.type === 'literal') return p.value.replace(/[\u200E\u200F\u202A-\u202E]/g, '');
        return '';
      })
      .join('')
      .trim();

    if (pattern.includes('dd') && pattern.includes('mm') && pattern.includes('yyyy')) {
      return pattern;
    }
  } catch {
    // Ignore invalid locale strings
  }
  return null;
};

/**
 * Resolves the user's local Short Date format for rendering Excel's built-in locale-dependent
 * Short Date format (numFmtId=14, which SheetJS otherwise hardcodes to US "m/d/yy" -> "5/30/04").
 */
const detectBrowserShortDateFormat = (): string => {
  try {
    const navLangs: string[] =
      typeof navigator !== 'undefined'
        ? Array.from(new Set([...(navigator.languages || []), navigator.language].filter(Boolean)))
        : [];
    const primary = navLangs[0] || '';
    const primaryLower = primary.toLowerCase();

    // Many European/UK/Nordic users run Chrome with default "en-US" UI language while their OS & Excel
    // use dd/mm/yyyy. Check secondary browser languages and timezone before assuming US mm/dd/yyyy.
    if (!primary || primaryLower === 'en-us' || primaryLower === 'en') {
      const secondaryRegional = navLangs.find((l) => {
        const low = l.toLowerCase();
        return low !== 'en-us' && low !== 'en' && low.includes('-');
      });
      if (secondaryRegional) {
        const fmt = localeToShortDateFormat(secondaryRegional);
        if (fmt) return fmt;
      }

      const tz = Intl.DateTimeFormat().resolvedOptions().timeZone || '';
      if (
        tz.startsWith('Europe/') ||
        tz.startsWith('Australia/') ||
        tz.startsWith('Africa/') ||
        tz.startsWith('Atlantic/') ||
        tz === 'Pacific/Auckland'
      ) {
        return 'dd/mm/yyyy';
      }
      return 'mm/dd/yyyy';
    }

    return localeToShortDateFormat(primary) || 'dd/mm/yyyy';
  } catch {
    return 'dd/mm/yyyy';
  }
};

/**
 * Scans a worksheet for explicit custom date formats or unambiguous text dates (e.g. "30/05/2004")
 * so Excel's built-in locale-dependent Short Date cells (numFmtId=14) display consistently with the file.
 */
const inferWorkbookShortDateFormat = (sheet: XLSX.WorkSheet, fallbackNF: string): string => {
  const counts = new Map<string, number>();
  const bump = (fmt: string, weight = 1) => {
    counts.set(fmt, (counts.get(fmt) || 0) + weight);
  };

  for (const key of Object.keys(sheet)) {
    if (key.startsWith('!')) continue;
    const cell = sheet[key] as XLSX.CellObject | undefined;
    if (!cell || cell.v === undefined || cell.v === null) continue;

    // 1. Explicit custom date number formats in the same workbook
    if (cell.t === 'n' && typeof cell.z === 'string') {
      const z = cell.z.trim();
      if (z && z !== 'm/d/yy' && z !== 'm/d/yy h:mm' && isExcelDateFormat(z)) {
        const base = z
          .split(';')[0]
          .replace(/\[[^\]]*\]/g, '')
          .replace(/\\([\/\-.])/g, '$1')
          .trim();
        if (
          /^(d{1,2}|m{1,2}|y{4})([\/\-.])(d{1,2}|m{1,2})\2(d{1,2}|y{4})$/i.test(base)
        ) {
          bump(base, 2);
        }
      }
    }

    // 2. Unambiguous text date strings (e.g. "30/05/2004" where first part > 12 proves dd/mm/yyyy)
    if (cell.t === 's' && typeof cell.v === 'string') {
      const trimmed = cell.v.trim();
      const dmyOrMdy = trimmed.match(/^(\d{1,2})([\/\-.])(\d{1,2})\2(\d{4})$/);
      if (dmyOrMdy) {
        const p1 = Number(dmyOrMdy[1]);
        const sep = dmyOrMdy[2];
        const p2 = Number(dmyOrMdy[3]);
        if (p1 > 12 && p1 <= 31 && p2 >= 1 && p2 <= 12) {
          bump(`dd${sep}mm${sep}yyyy`, 2);
        } else if (p2 > 12 && p2 <= 31 && p1 >= 1 && p1 <= 12) {
          bump(`mm${sep}dd${sep}yyyy`, 2);
        }
      } else {
        const ymd = trimmed.match(/^(\d{4})([\/\-.])(\d{1,2})\2(\d{1,2})$/);
        if (ymd) {
          bump(`yyyy${ymd[2]}mm${ymd[2]}dd`, 2);
        }
      }
    }
  }

  let bestFmt = fallbackNF;
  let bestCount = 0;
  for (const [fmt, count] of counts.entries()) {
    if (count > bestCount) {
      bestCount = count;
      bestFmt = fmt;
    }
  }
  return bestFmt;
};

/**
 * Extracts an untouched RawCellValue directly from a SheetJS cell object.
 * - Text cells (CSV or Excel string cells) are preserved 100% character-for-character.
 * - Excel numeric cells keep their exact raw serial value and number format (z) untouched for lossless export,
 *   while fixing SheetJS's US "m/d/yy" default on built-in numFmtId=14/22 and dotted "dd.mm.yyyy" display text.
 */
const extractRawCell = (
  cell: XLSX.CellObject | undefined,
  options?: { shortDateNF?: string; isDate1904?: boolean }
): RawCellValue | null => {
  if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null) return null;
  if (cell.t === 's' && cell.v === '') return null;

  const t = (cell.t as RawCellValue['t']) || 's';
  let v = cell.v as RawCellValue['v'];
  const z = cell.z !== undefined ? String(cell.z) : undefined;
  let w = cell.w !== undefined ? String(cell.w) : undefined;

  if (t === 'n' && typeof v === 'number' && z) {
    const isDate1904 = Boolean(options?.isDate1904);
    const shortDateNF = options?.shortDateNF || 'dd/mm/yyyy';

    if (z === 'm/d/yy') {
      // Built-in Excel numFmtId=14 (locale-dependent Short Date): format display text using the
      // resolved local/in-file Short Date format while keeping z="m/d/yy" (numFmtId=14) untouched for export
      try {
        w = XLSX.SSF.format(escapeSsfDateDots(shortDateNF), v, { date1904: isDate1904 });
      } catch {
        // Keep existing w if SSF throws
      }
    } else if (z === 'm/d/yy h:mm') {
      // Built-in Excel numFmtId=22 (locale-dependent Short Date + Time)
      try {
        w = XLSX.SSF.format(escapeSsfDateDots(`${shortDateNF} hh:mm`), v, { date1904: isDate1904 });
      } catch {
        // Keep existing w if SSF throws
      }
    } else if (w === undefined && isExcelDateFormat(z)) {
      // Fix SheetJS bug where dotted formats like "dd.mm.yyyy" leave cell.w undefined (falling back to serial number)
      try {
        w = XLSX.SSF.format(escapeSsfDateDots(z), v, { date1904: isDate1904 });
      } catch {
        // Fallback to raw serial string if unparseable custom format
      }
    }

    // If source workbook uses Mac Excel's 1904 epoch, normalize date serials to standard 1900 epoch
    // so merging a 1904 workbook with 1900 workbooks outputs the exact same calendar date in Excel
    if (isDate1904 && isExcelDateFormat(z)) {
      v = v + 1462;
    }
  }

  const raw: RawCellValue = {
    t,
    v,
    ...(z !== undefined ? { z } : {}),
    ...(w !== undefined ? { w } : {}),
  };
  return Object.freeze(raw);
};

/**
 * Returns the exact verbatim display text for a RawCellValue without trimming or reformatting.
 */
export const rawCellToDisplayString = (cell: RawCellValue | null | undefined): string => {
  if (!cell) return '';
  if (cell.w !== undefined) return cell.w;
  if (cell.v === undefined || cell.v === null) return '';
  return String(cell.v);
};

/**
 * Checks whether a display string contains any leading or trailing whitespace characters.
 */
export const hasOuterWhitespace = (value: string): boolean =>
  value.length > 0 && (/^\s/.test(value) || /\s$/.test(value));

/**
 * Splits a string into leading whitespace, core text, and trailing whitespace for visual highlighting.
 */
export const splitOuterWhitespace = (
  value: string
): { leading: string; core: string; trailing: string } => {
  const match = value.match(/^(\s*)([\s\S]*?)(\s*)$/);
  if (!match) return { leading: '', core: value, trailing: '' };
  return {
    leading: match[1] || '',
    core: match[2] || '',
    trailing: match[3] || '',
  };
};

/**
 * Counts cells and rows containing leading or trailing whitespace across merged rows.
 */
export const analyzeMergedOuterWhitespace = (
  rows: MergedRowWithLineage[],
  masterColumns: MasterColumn[]
): { cellCount: number; rowIds: Set<string> } => {
  let cellCount = 0;
  const rowIds = new Set<string>();

  for (const row of rows) {
    for (const col of masterColumns) {
      const val = row.valuesByMasterId[col.id] || '';
      if (hasOuterWhitespace(val)) {
        cellCount += 1;
        rowIds.add(row.recordId);
      }
    }
  }

  return { cellCount, rowIds };
};

/**
 * Opt-in quick fix: trims ONLY leading and trailing whitespace on string cells while leaving
 * dates, numbers, booleans, error cells, and internal spaces 100% untouched.
 */
export const trimOuterWhitespaceInMergedRows = (
  rows: MergedRowWithLineage[],
  masterColumns: MasterColumn[]
): { rows: MergedRowWithLineage[]; trimmedCellCount: number } => {
  let trimmedCellCount = 0;

  const cleanedRows = rows.map((row) => {
    let rowChanged = false;
    const nextValues: Record<string, string> = { ...row.valuesByMasterId };
    const nextRawCells: Record<string, RawCellValue | null> = { ...row.rawCellsByMasterId };

    for (const col of masterColumns) {
      const rawCell = row.rawCellsByMasterId[col.id];
      const displayVal = row.valuesByMasterId[col.id] || '';

      if (!hasOuterWhitespace(displayVal)) continue;

      if (rawCell && rawCell.t === 's' && typeof rawCell.v === 'string') {
        const trimmed = rawCell.v.trim();
        trimmedCellCount += 1;
        rowChanged = true;
        nextValues[col.id] = trimmed;
        nextRawCells[col.id] =
          trimmed === ''
            ? null
            : Object.freeze({
                ...rawCell,
                v: trimmed,
                w: trimmed,
              });
      }
    }

    if (!rowChanged) return row;

    return Object.freeze({
      ...row,
      valuesByMasterId: Object.freeze(nextValues),
      rawCellsByMasterId: Object.freeze(nextRawCells),
    });
  });

  return { rows: cleanedRows, trimmedCellCount };
};

/**
 * Applies inline user cell edits strictly locked to each employee's immutable identity
 * (recordId + fileId + originalRowNumber + masterColId). Edits are stored verbatim as
 * string cells with zero date/number reformatting, and mismatched overrides are ignored.
 */
export const applyCellEditsToMergedRows = (
  rows: MergedRowWithLineage[],
  masterColumns: MasterColumn[],
  cellEditsByRecordId: Readonly<Record<string, Readonly<Record<string, CellEditOverride>>>>
): {
  rows: MergedRowWithLineage[];
  appliedEditCount: number;
  editedCellKeys: Set<string>;
  originalValueByEditedKey: Map<string, string>;
} => {
  const editedCellKeys = new Set<string>();
  const originalValueByEditedKey = new Map<string, string>();

  if (Object.keys(cellEditsByRecordId).length === 0) {
    return { rows, appliedEditCount: 0, editedCellKeys, originalValueByEditedKey };
  }

  let appliedEditCount = 0;

  const updatedRows = rows.map((row) => {
    const recordEdits = cellEditsByRecordId[row.recordId];
    if (!recordEdits) return row;

    let rowChanged = false;
    const nextValues: Record<string, string> = { ...row.valuesByMasterId };
    const nextRawCells: Record<string, RawCellValue | null> = { ...row.rawCellsByMasterId };

    for (const col of masterColumns) {
      const override = recordEdits[col.id];
      if (!override) continue;

      // Strict 4-part row-identity lock: never allow an override to apply to a different row/file/column
      if (
        override.recordId !== row.recordId ||
        override.fileId !== row.fileId ||
        override.originalRowNumber !== row.originalRowNumber ||
        override.masterColId !== col.id
      ) {
        continue;
      }

      const originalDisplay = row.valuesByMasterId[col.id] ?? '';
      const editedVal = override.value;

      if (editedVal === originalDisplay) {
        continue;
      }

      rowChanged = true;
      appliedEditCount += 1;
      const cellKey = `${row.recordId}::${col.id}`;
      editedCellKeys.add(cellKey);
      originalValueByEditedKey.set(cellKey, originalDisplay);

      nextValues[col.id] = editedVal;
      nextRawCells[col.id] =
        editedVal === ''
          ? null
          : Object.freeze({
              t: 's',
              v: editedVal,
              w: editedVal,
            });
    }

    if (!rowChanged) return row;

    return Object.freeze({
      ...row,
      valuesByMasterId: Object.freeze(nextValues),
      rawCellsByMasterId: Object.freeze(nextRawCells),
    });
  });

  return {
    rows: updatedRows,
    appliedEditCount,
    editedCellKeys,
    originalValueByEditedKey,
  };
};


/**
 * Detects the most likely CSV delimiter (comma, semicolon, or tab) on the header line,
 * respecting quoted segments. Critical for European/Nordic HR exports.
 */
const detectCsvDelimiter = (text: string): string => {
  const firstNewline = text.search(/\r?\n/);
  const firstLine = firstNewline === -1 ? text : text.slice(0, firstNewline);
  const counts: Record<string, number> = { ',': 0, ';': 0, '\t': 0 };
  let inQuotes = false;

  for (let i = 0; i < firstLine.length; i++) {
    const ch = firstLine[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
    } else if (!inQuotes && ch in counts) {
      counts[ch] += 1;
    }
  }

  if (counts[';'] > counts[','] && counts[';'] >= counts['\t']) return ';';
  if (counts['\t'] > counts[','] && counts['\t'] > counts[';']) return '\t';
  return ',';
};

/**
 * Parses a single Excel (.xlsx, .xls) or CSV (.csv) file 100% locally in the browser.
 * - Reads ONLY the first worksheet for multi-sheet Excel workbooks.
 * - Auto-skips completely blank rows while preserving exact 1-based original row numbers.
 * - Binds every cell strictly to its EmployeeRowRecord by immutable column index.
 */
export const parseSpreadsheetFile = async (file: File): Promise<UploadedSpreadsheet> => {
  const fileId = createLocalId('file');
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  const fileType: 'xlsx' | 'xls' | 'csv' =
    ext === 'csv' ? 'csv' : ext === 'xls' ? 'xls' : 'xlsx';

  try {
    let workbook: XLSX.WorkBook;

    if (fileType === 'csv') {
      const rawText = await file.text();
      const cleanedText = rawText.replace(/^\uFEFF/, '');
      const delimiter = detectCsvDelimiter(cleanedText);
      // raw: true ensures SheetJS does NOT reparse dates, numbers, leading zeros, or booleans in CSV
      workbook = XLSX.read(cleanedText, {
        type: 'string',
        FS: delimiter,
        raw: true,
      });
    } else {
      const buffer = await file.arrayBuffer();
      // cellDates: false + cellNF: true + cellText: true + cellStyles: true preserves exact original
      // cell types, raw values, Excel number/date formats (z), formatted text (w), and hidden rows (!rows)
      workbook = XLSX.read(buffer, {
        type: 'array',
        cellDates: false,
        cellNF: true,
        cellText: true,
        cellStyles: true,
      });
    }

    const totalSheets = workbook.SheetNames.length;
    if (totalSheets === 0) {
      return {
        id: fileId,
        fileName: file.name,
        fileSize: file.size,
        fileType,
        sheetName: '',
        totalSheets: 0,
        columns: [],
        rows: [],
        skippedBlankRows: 0,
        skippedHiddenRows: 0,
        headerSignature: '',
        headerSetSignature: '',
        parseError: 'Workbook contains no worksheets.',
      };
    }

    // Strictly read first sheet only per user requirement
    const firstSheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[firstSheetName];
    const rowMetadata = sheet['!rows'] || [];
    const sheetRange = sheet['!ref'] ? XLSX.utils.decode_range(sheet['!ref']) : null;
    const isDate1904 = Boolean((workbook.Workbook?.WBProps as { date1904?: boolean } | undefined)?.date1904);
    const resolvedShortDateNF =
      fileType === 'csv'
        ? 'dd/mm/yyyy'
        : inferWorkbookShortDateFormat(sheet, detectBrowserShortDateFormat());

    if (!sheetRange) {
      return {
        id: fileId,
        fileName: file.name,
        fileSize: file.size,
        fileType,
        sheetName: firstSheetName,
        totalSheets,
        columns: [],
        rows: [],
        skippedBlankRows: 0,
        skippedHiddenRows: 0,
        headerSignature: '',
        headerSetSignature: '',
        parseError: 'First worksheet is empty.',
      };
    }

    const isExcelRowHidden = (excelZeroBasedRow: number): boolean => {
      const info = rowMetadata[excelZeroBasedRow];
      if (!info) return false;
      return Boolean(info.hidden || info.hpt === 0 || info.hpx === 0);
    };

    const getCellAt = (r: number, c: number): RawCellValue | null => {
      const addr = XLSX.utils.encode_cell({ r, c });
      return extractRawCell(sheet[addr], {
        shortDateNF: resolvedShortDateNF,
        isDate1904,
      });
    };

    const rangeStartRow = sheetRange.s.r;
    const rangeEndRow = sheetRange.e.r;
    const rangeStartCol = sheetRange.s.c;
    const rangeEndCol = sheetRange.e.c;

    // Find the first visible, non-empty row to treat as the header row
    let headerExcelRow = -1;
    let leadingSkippedHidden = 0;
    let leadingSkippedBlank = 0;

    for (let r = rangeStartRow; r <= rangeEndRow; r++) {
      let hasContent = false;
      for (let c = rangeStartCol; c <= rangeEndCol; c++) {
        if (rawCellToDisplayString(getCellAt(r, c)).trim() !== '') {
          hasContent = true;
          break;
        }
      }
      if (isExcelRowHidden(r)) {
        if (hasContent) leadingSkippedHidden += 1;
        else leadingSkippedBlank += 1;
        continue;
      }
      if (hasContent) {
        headerExcelRow = r;
        break;
      }
      leadingSkippedBlank += 1;
    }

    if (headerExcelRow === -1) {
      return {
        id: fileId,
        fileName: file.name,
        fileSize: file.size,
        fileType,
        sheetName: firstSheetName,
        totalSheets,
        columns: [],
        rows: [],
        skippedBlankRows: leadingSkippedBlank,
        skippedHiddenRows: leadingSkippedHidden,
        headerSignature: '',
        headerSetSignature: '',
        parseError: 'No visible header row or employee data found in first worksheet.',
      };
    }

    // Identify active columns (non-empty header OR has at least one non-empty visible data cell)
    const activeColIndices: number[] = [];
    for (let c = rangeStartCol; c <= rangeEndCol; c++) {
      const headerText = rawCellToDisplayString(getCellAt(headerExcelRow, c)).trim();
      if (headerText !== '') {
        activeColIndices.push(c);
        continue;
      }
      let hasData = false;
      for (let r = headerExcelRow + 1; r <= rangeEndRow; r++) {
        if (isExcelRowHidden(r)) continue;
        if (rawCellToDisplayString(getCellAt(r, c)).trim() !== '') {
          hasData = true;
          break;
        }
      }
      if (hasData) {
        activeColIndices.push(c);
      }
    }

    if (activeColIndices.length === 0) {
      return {
        id: fileId,
        fileName: file.name,
        fileSize: file.size,
        fileType,
        sheetName: firstSheetName,
        totalSheets,
        columns: [],
        rows: [],
        skippedBlankRows: rangeEndRow - rangeStartRow,
        skippedHiddenRows: leadingSkippedHidden,
        headerSignature: '',
        headerSetSignature: '',
        parseError: 'No populated columns found.',
      };
    }

    // Disambiguate duplicate headers within the same file while keeping immutable colIndex
    const headerCounts = new Map<string, number>();
    const sampleBuckets = new Map<number, string[]>();
    const nonEmptyCounts = new Map<number, number>();

    const columns: ParsedColumn[] = activeColIndices.map((colIndex) => {
      const rawText =
        rawCellToDisplayString(getCellAt(headerExcelRow, colIndex)).trim() ||
        `Column ${colIndex + 1}`;
      const normKey = normalizeHeader(rawText);
      const seen = headerCounts.get(normKey) || 0;
      headerCounts.set(normKey, seen + 1);
      const uniqueHeader = seen === 0 ? rawText : `${rawText} (${seen + 1})`;

      sampleBuckets.set(colIndex, []);
      nonEmptyCounts.set(colIndex, 0);

      return {
        index: colIndex,
        rawHeader: rawText,
        uniqueHeader,
        normalizedHeader: normalizeHeader(uniqueHeader),
        sampleValues: [],
        nonEmptyCount: 0,
      };
    });

    // Build strict row-locked EmployeeRowRecords, strictly excluding hidden rows and blank rows
    // and preserving EVERY cell's exact original type, raw value, and format untouched
    const rows: EmployeeRowRecord[] = [];
    let skippedBlankRows = leadingSkippedBlank;
    let skippedHiddenRows = leadingSkippedHidden;

    for (let r = headerExcelRow + 1; r <= rangeEndRow; r++) {
      const cellsByColIndex: Record<number, RawCellValue | null> = {};
      let rowHasAnyValue = false;

      for (const col of columns) {
        const rawCell = getCellAt(r, col.index);
        cellsByColIndex[col.index] = rawCell;
        if (rawCellToDisplayString(rawCell).trim() !== '') {
          rowHasAnyValue = true;
        }
      }

      if (isExcelRowHidden(r)) {
        if (rowHasAnyValue) {
          skippedHiddenRows += 1;
        } else {
          skippedBlankRows += 1;
        }
        continue;
      }

      if (!rowHasAnyValue) {
        skippedBlankRows += 1;
        continue;
      }

      // Collect up to 3 distinct non-empty verbatim sample values per column for mapping UI
      for (const col of columns) {
        const displayVal = rawCellToDisplayString(cellsByColIndex[col.index]);
        if (displayVal.trim() !== '') {
          nonEmptyCounts.set(col.index, (nonEmptyCounts.get(col.index) || 0) + 1);
          const samples = sampleBuckets.get(col.index)!;
          if (samples.length < 3 && !samples.includes(displayVal)) {
            samples.push(displayVal);
          }
        }
      }

      const trueExcelRowNumber = r + 1;
      rows.push(
        Object.freeze({
          recordId: `${fileId}_row_${trueExcelRowNumber}`,
          fileId,
          fileName: file.name,
          sheetName: firstSheetName,
          originalRowNumber: trueExcelRowNumber, // True 1-based Excel row number
          cellsByColIndex: Object.freeze(cellsByColIndex),
        })
      );
    }

    for (const col of columns) {
      col.sampleValues = sampleBuckets.get(col.index) || [];
      col.nonEmptyCount = nonEmptyCounts.get(col.index) || 0;
    }

    const uniqueHeaders = columns.map((c) => c.uniqueHeader);

    return {
      id: fileId,
      fileName: file.name,
      fileSize: file.size,
      fileType,
      sheetName: firstSheetName,
      totalSheets,
      columns,
      rows,
      skippedBlankRows,
      skippedHiddenRows,
      headerSignature: computeHeaderSignature(uniqueHeaders),
      headerSetSignature: computeHeaderSetSignature(uniqueHeaders),
    };
  } catch (err: any) {
    return {
      id: fileId,
      fileName: file.name,
      fileSize: file.size,
      fileType,
      sheetName: '',
      totalSheets: 0,
      columns: [],
      rows: [],
      skippedBlankRows: 0,
      skippedHiddenRows: 0,
      headerSignature: '',
      headerSetSignature: '',
      parseError: err?.message ? `Could not parse file: ${err.message}` : 'Could not parse spreadsheet file.',
    };
  }
};

/**
 * Groups valid uploaded files by their normalized header structure and identifies
 * the most commonly used format as the auto-suggested Master Format.
 */
export const detectFormatClusters = (files: UploadedSpreadsheet[]): FormatCluster[] => {
  const validFiles = files.filter((f) => !f.parseError && f.columns.length > 0);
  const map = new Map<string, { headers: string[]; files: UploadedSpreadsheet[] }>();

  for (const file of validFiles) {
    const existing = map.get(file.headerSignature);
    if (existing) {
      existing.files.push(file);
    } else {
      map.set(file.headerSignature, {
        headers: file.columns.map((c) => c.uniqueHeader),
        files: [file],
      });
    }
  }

  const clusters: FormatCluster[] = Array.from(map.entries()).map(([signature, group]) => ({
    signature,
    headers: group.headers,
    fileIds: group.files.map((f) => f.id),
    fileNames: group.files.map((f) => f.fileName),
    totalRows: group.files.reduce((sum, f) => sum + f.rows.length, 0),
    isRecommended: false,
  }));

  // Rank by: most files using this format -> most total employee rows -> most columns
  clusters.sort((a, b) => {
    if (b.fileIds.length !== a.fileIds.length) return b.fileIds.length - a.fileIds.length;
    if (b.totalRows !== a.totalRows) return b.totalRows - a.totalRows;
    return b.headers.length - a.headers.length;
  });

  if (clusters.length > 0) {
    clusters[0].isRecommended = true;
  }

  return clusters;
};

export const createMasterColumnsFromHeaders = (headers: string[]): MasterColumn[] =>
  headers.map((name) => ({
    id: createLocalId('mc'),
    name: name.trim() || 'Untitled Column',
  }));

// --- HR & Planday Alias Dictionary for Smart Auto-Matching ---
const CANONICAL_ALIAS_GROUPS: string[][] = [
  ['first name', 'firstname', 'given name', 'fname', 'fornavn', 'förnamn', 'vorname', 'prénom', 'prenom', 'nombre'],
  ['last name', 'lastname', 'surname', 'family name', 'lname', 'efternavn', 'efternamn', 'nachname', 'nom', 'apellido'],
  ['full name', 'fullname', 'employee name', 'name', 'navn', 'namn', 'staff name'],
  ['email', 'e mail', 'email address', 'username', 'user name', 'username email', 'mail', 'work email', 'brugernavn', 'e post', 'epost', 'användarnamn', 'benutzername'],
  ['cell phone', 'cellphone', 'mobile', 'mobile phone', 'mobile number', 'phone', 'phone number', 'telephone', 'tel', 'mobil', 'mobilnummer', 'telefon', 'telefonnummer', 'handy'],
  ['department', 'departments', 'all departments', 'primary department', 'main department', 'location', 'site', 'store', 'branch', 'afdeling', 'avdeling', 'abteilung', 'avdelning'],
  ['employee group', 'employee groups', 'all employee groups', 'group', 'role', 'position', 'job title', 'title', 'personalegruppe', 'personalgruppe', 'personalegrupper'],
  ['hired date', 'hire date', 'start date', 'employment date', 'date hired', 'joining date', 'ansættelsesdato', 'anställningsdatum', 'eintrittsdatum'],
  ['birth date', 'birthdate', 'date of birth', 'dob', 'birthday', 'fødselsdato', 'födelsedatum', 'geburtsdatum'],
  ['salary identifier', 'payroll id', 'salary id', 'employee id', 'emp id', 'staff id', 'worker id', 'lønnummer', 'lönenummer', 'personalnummer', 'employee number', 'emp no'],
  ['street 1', 'street', 'address', 'street address', 'address 1', 'adresse', 'gatuadress', 'straße', 'strasse'],
  ['street 2', 'address 2', 'apt', 'suite', 'floor'],
  ['zip', 'zip code', 'zipcode', 'postal code', 'postcode', 'postnummer', 'plz'],
  ['city', 'town', 'by', 'ort', 'stadt', 'stad'],
  ['country', 'land', 'nation'],
  ['ssn', 'cpr', 'social security number', 'social security', 'national id', 'personnummer', 'ni number'],
  ['bank account', 'bank account number', 'account number', 'iban', 'kontonummer', 'bankkonto'],
  ['hourly rate', 'wage', 'wage rate', 'pay rate', 'rate', 'hourly wage', 'timeløn', 'timlön', 'stundenlohn'],
  ['fixed salary', 'monthly salary', 'salary', 'salary amount', 'base salary', 'fast løn', 'månadslön', 'gehalt'],
  ['contract rule', 'contract', 'contract type', 'kontrakt', 'arbejdskontrakt'],
  ['gender', 'sex', 'køn', 'kön', 'geschlecht'],
  ['skill', 'skills', 'competencies', 'kompetencer', 'färdigheter'],
  ['supervisor', 'manager', 'reports to', 'leder', 'chef'],
];

const ALIAS_LOOKUP = new Map<string, number>();
CANONICAL_ALIAS_GROUPS.forEach((group, groupIdx) => {
  group.forEach((term) => {
    ALIAS_LOOKUP.set(normalizeHeader(term), groupIdx);
  });
});

const getBigrams = (str: string): string[] => {
  const s = str.replace(/\s+/g, '');
  if (s.length < 2) return s ? [s] : [];
  const bigrams: string[] = [];
  for (let i = 0; i < s.length - 1; i++) {
    bigrams.push(s.slice(i, i + 2));
  }
  return bigrams;
};

/**
 * Sørensen–Dice string similarity between 0 and 1.
 */
export const calculateHeaderSimilarity = (a: string, b: string): number => {
  const normA = normalizeHeader(a);
  const normB = normalizeHeader(b);
  if (!normA || !normB) return 0;
  if (normA === normB) return 1;

  const groupA = ALIAS_LOOKUP.get(normA);
  const groupB = ALIAS_LOOKUP.get(normB);
  if (groupA !== undefined && groupA === groupB) return 0.94;

  const bigramsA = getBigrams(normA);
  const bigramsB = getBigrams(normB);
  if (bigramsA.length === 0 || bigramsB.length === 0) return 0;

  const mapB = new Map<string, number>();
  for (const bg of bigramsB) {
    mapB.set(bg, (mapB.get(bg) || 0) + 1);
  }

  let intersection = 0;
  for (const bg of bigramsA) {
    const count = mapB.get(bg) || 0;
    if (count > 0) {
      intersection += 1;
      mapB.set(bg, count - 1);
    }
  }

  return (2 * intersection) / (bigramsA.length + bigramsB.length);
};

/**
 * Generates an intelligent initial mapping for a single file against the current Master Columns.
 * Can optionally preserve previous manual selections keyed by valid MasterColumn IDs.
 */
export const suggestColumnMapping = (
  file: UploadedSpreadsheet,
  masterColumns: MasterColumn[],
  existingMapping?: FileColumnMapping
): FileColumnMapping => {
  const validMasterIds = new Set(masterColumns.map((m) => m.id));
  const colIndexToMasterId: Record<number, string> = {};
  const matchKinds: Record<number, MappingMatchKind> = {};
  const usedMasterIds = new Set<string>();

  // 1. Preserve explicit manual mappings if the target master column still exists
  if (existingMapping) {
    for (const col of file.columns) {
      const prevKind = existingMapping.matchKinds[col.index];
      const prevTarget = existingMapping.colIndexToMasterId[col.index];
      if (
        prevKind === 'manual' &&
        (prevTarget === IGNORE_COLUMN_TARGET || validMasterIds.has(prevTarget))
      ) {
        colIndexToMasterId[col.index] = prevTarget;
        matchKinds[col.index] = 'manual';
        if (prevTarget !== IGNORE_COLUMN_TARGET) {
          usedMasterIds.add(prevTarget);
        }
      }
    }
  }

  // 2. Exact normalized header matches
  for (const col of file.columns) {
    if (colIndexToMasterId[col.index] !== undefined) continue;
    const exactMatch = masterColumns.find(
      (m) => !usedMasterIds.has(m.id) && normalizeHeader(m.name) === col.normalizedHeader
    );
    if (exactMatch) {
      colIndexToMasterId[col.index] = exactMatch.id;
      matchKinds[col.index] = 'exact';
      usedMasterIds.add(exactMatch.id);
    }
  }

  // 3. Smart alias & fuzzy similarity matches (greedy highest score first to avoid conflicts)
  interface Candidate {
    colIndex: number;
    masterId: string;
    score: number;
  }
  const candidates: Candidate[] = [];
  for (const col of file.columns) {
    if (colIndexToMasterId[col.index] !== undefined) continue;
    for (const m of masterColumns) {
      if (usedMasterIds.has(m.id)) continue;
      const score = calculateHeaderSimilarity(col.uniqueHeader, m.name);
      if (score >= 0.72) {
        candidates.push({ colIndex: col.index, masterId: m.id, score });
      }
    }
  }

  candidates.sort((a, b) => b.score - a.score);
  const assignedCols = new Set<number>();
  for (const cand of candidates) {
    if (assignedCols.has(cand.colIndex) || usedMasterIds.has(cand.masterId)) continue;
    colIndexToMasterId[cand.colIndex] = cand.masterId;
    matchKinds[cand.colIndex] = 'auto';
    assignedCols.add(cand.colIndex);
    usedMasterIds.add(cand.masterId);
  }

  // 4. Mark remaining unmapped columns as IGNORE (unmapped)
  for (const col of file.columns) {
    if (colIndexToMasterId[col.index] === undefined) {
      colIndexToMasterId[col.index] = IGNORE_COLUMN_TARGET;
      matchKinds[col.index] = 'unmapped';
    }
  }

  // Preserve any existing missing column defaults for still-valid master IDs
  const missingColumnDefaults: Record<string, string> = {};
  if (existingMapping?.missingColumnDefaults) {
    for (const [mId, val] of Object.entries(existingMapping.missingColumnDefaults)) {
      if (validMasterIds.has(mId)) {
        missingColumnDefaults[mId] = val;
      }
    }
  }

  return {
    fileId: file.id,
    colIndexToMasterId,
    matchKinds,
    missingColumnDefaults,
  };
};

/**
 * Evaluates how well a file aligns with the Master Column Format under its current mapping.
 */
export const classifyFileAlignment = (
  file: UploadedSpreadsheet,
  masterColumns: MasterColumn[],
  mapping: FileColumnMapping | undefined
): FileAlignmentSummary => {
  const effectiveMapping = mapping || suggestColumnMapping(file, masterColumns);
  const masterHeaderSig = computeHeaderSignature(masterColumns.map((m) => m.name));
  const masterSetSig = computeHeaderSetSignature(masterColumns.map((m) => m.name));

  let exactCount = 0;
  let autoMatchedCount = 0;
  let manualMappedCount = 0;
  const unmappedSourceCols: ParsedColumn[] = [];
  const targetUsageCounts = new Map<string, number>();

  for (const col of file.columns) {
    const targetId = effectiveMapping.colIndexToMasterId[col.index] || IGNORE_COLUMN_TARGET;
    const kind = effectiveMapping.matchKinds[col.index] || 'unmapped';

    if (targetId === IGNORE_COLUMN_TARGET) {
      if (kind === 'unmapped') {
        unmappedSourceCols.push(col);
      } else {
        // Explicitly ignored by user
        manualMappedCount += 1;
      }
    } else {
      targetUsageCounts.set(targetId, (targetUsageCounts.get(targetId) || 0) + 1);
      if (kind === 'exact') exactCount += 1;
      else if (kind === 'auto') autoMatchedCount += 1;
      else manualMappedCount += 1;
    }
  }

  const duplicateMasterTargetIds = Array.from(targetUsageCounts.entries())
    .filter(([, count]) => count > 1)
    .map(([mId]) => mId);

  const missingMasterCols = masterColumns.filter((m) => !targetUsageCounts.has(m.id));

  const isExactSchemaAndOrder =
    file.columns.length === masterColumns.length &&
    file.headerSignature === masterHeaderSig &&
    duplicateMasterTargetIds.length === 0 &&
    missingMasterCols.length === 0 &&
    file.columns.every((col, idx) => effectiveMapping.colIndexToMasterId[col.index] === masterColumns[idx]?.id);

  const isReorderedOnly =
    !isExactSchemaAndOrder &&
    file.columns.length === masterColumns.length &&
    file.headerSetSignature === masterSetSig &&
    duplicateMasterTargetIds.length === 0 &&
    missingMasterCols.length === 0 &&
    unmappedSourceCols.length === 0;

  let status: FileAlignmentSummary['status'];
  if (isExactSchemaAndOrder) {
    status = 'exact_match';
  } else if (isReorderedOnly) {
    status = 'reordered_match';
  } else if (duplicateMasterTargetIds.length > 0 || unmappedSourceCols.length > 0) {
    status = 'outlier_attention';
  } else {
    status = 'outlier_resolved';
  }

  return {
    fileId: file.id,
    status,
    exactCount,
    autoMatchedCount,
    manualMappedCount,
    unmappedSourceCols,
    missingMasterCols,
    duplicateMasterTargetIds,
    isReorderedOnly,
  };
};

/**
 * Groups outlier files sharing the exact same header signature so users can map recurring
 * regional/store formats in a single step while still supporting per-file overrides.
 */
export const buildOutlierSchemaGroups = (
  outlierFiles: UploadedSpreadsheet[],
  masterColumns: MasterColumn[],
  mappings: Record<string, FileColumnMapping>,
  alignments: Record<string, FileAlignmentSummary>
): OutlierSchemaGroup[] => {
  const bySignature = new Map<string, UploadedSpreadsheet[]>();
  for (const file of outlierFiles) {
    const list = bySignature.get(file.headerSignature) || [];
    list.push(file);
    bySignature.set(file.headerSignature, list);
  }

  return Array.from(bySignature.entries())
    .map(([signature, files]) => {
      const representativeFile = files[0];
      const repMap = mappings[representativeFile.id];
      let hasIndividualDivergence = false;

      if (files.length > 1 && repMap) {
        for (let i = 1; i < files.length; i++) {
          const otherFile = files[i];
          const otherMap = mappings[otherFile.id];
          if (!otherMap) continue;
          const differs = representativeFile.columns.some((col, pos) => {
            const otherCol = otherFile.columns[pos];
            if (!otherCol) return true;
            return (
              repMap.colIndexToMasterId[col.index] !== otherMap.colIndexToMasterId[otherCol.index]
            );
          });
          if (differs) {
            hasIndividualDivergence = true;
            break;
          }
        }
      }

      const hasCollisions = files.some(
        (f) => (alignments[f.id]?.duplicateMasterTargetIds.length || 0) > 0
      );
      const repAlignment = alignments[representativeFile.id];

      return {
        signature,
        files,
        representativeFile,
        hasIndividualDivergence,
        hasCollisions,
        unmappedCount: repAlignment?.unmappedSourceCols.length || 0,
        missingMasterCount: repAlignment?.missingMasterCols.length || 0,
      };
    })
    .sort((a, b) => {
      if (a.hasCollisions !== b.hasCollisions) return a.hasCollisions ? -1 : 1;
      if (b.unmappedCount !== a.unmappedCount) return b.unmappedCount - a.unmappedCount;
      return b.files.length - a.files.length;
    });
};

/**
 * STRICT ROW-LOCKED MERGE ENGINE.
 * Transforms each EmployeeRowRecord independently into a MergedRowWithLineage.
 * Never constructs or concatenates loose column arrays — every cell is read directly from
 * `record.cellsByColIndex[sourceColIndex]` bound to that exact employee row.
 */
export const mergeRowsStrictly = (
  files: UploadedSpreadsheet[],
  masterColumns: MasterColumn[],
  mappings: Record<string, FileColumnMapping>,
  alignments: Record<string, FileAlignmentSummary>
): MergedRowWithLineage[] => {
  const validFiles = files.filter((f) => !f.parseError && f.columns.length > 0);
  const merged: MergedRowWithLineage[] = [];
  let runningRowNumber = 0;

  for (const file of validFiles) {
    const mapping = mappings[file.id] || suggestColumnMapping(file, masterColumns);
    const alignment = alignments[file.id] || classifyFileAlignment(file, masterColumns, mapping);

    // Pre-build a deterministic masterId -> sourceColIndex lookup strictly for THIS file
    const masterIdToSourceColIndex = new Map<string, number>();
    for (const col of file.columns) {
      const targetId = mapping.colIndexToMasterId[col.index];
      if (targetId && targetId !== IGNORE_COLUMN_TARGET && !masterIdToSourceColIndex.has(targetId)) {
        masterIdToSourceColIndex.set(targetId, col.index);
      }
    }

    const fileAlignmentLabel =
      alignment.status === 'exact_match'
        ? 'Exact Match'
        : alignment.status === 'reordered_match'
          ? 'Reordered (Auto-Aligned)'
          : 'Outlier (Mapped)';

    // Iterate strictly row-by-row over immutable EmployeeRowRecords
    for (const record of file.rows) {
      runningRowNumber += 1;
      const valuesByMasterId: Record<string, string> = {};
      const rawCellsByMasterId: Record<string, RawCellValue | null> = {};

      for (const masterCol of masterColumns) {
        const sourceColIndex = masterIdToSourceColIndex.get(masterCol.id);
        if (sourceColIndex !== undefined) {
          const rawCell = record.cellsByColIndex[sourceColIndex] ?? null;
          rawCellsByMasterId[masterCol.id] = rawCell;
          valuesByMasterId[masterCol.id] = rawCellToDisplayString(rawCell);
        } else {
          // Missing master column in this file: default to configured static value or blank
          const fallbackVal = mapping.missingColumnDefaults[masterCol.id] ?? '';
          if (fallbackVal !== '') {
            rawCellsByMasterId[masterCol.id] = Object.freeze({
              t: 's',
              v: fallbackVal,
              w: fallbackVal,
            });
            valuesByMasterId[masterCol.id] = fallbackVal;
          } else {
            rawCellsByMasterId[masterCol.id] = null;
            valuesByMasterId[masterCol.id] = '';
          }
        }
      }

      merged.push(
        Object.freeze({
          recordId: record.recordId,
          mergedRowNumber: runningRowNumber,
          fileId: record.fileId,
          fileName: record.fileName,
          sheetName: record.sheetName,
          originalRowNumber: record.originalRowNumber,
          fileAlignmentLabel,
          valuesByMasterId: Object.freeze(valuesByMasterId),
          rawCellsByMasterId: Object.freeze(rawCellsByMasterId),
        })
      );
    }
  }

  return merged;
};

/**
 * Auto-detects the default duplicate-check configuration among Master Columns.
 * Pre-selects the detected Email column by default (or falls back to Employee ID / Full Name
 * if no Email column exists), while allowing the user to toggle any additional master columns.
 */
export const detectDefaultDuplicateConfig = (
  masterColumns: MasterColumn[]
): DuplicateDetectionConfig => {
  const findByTerms = (terms: string[]): string | null => {
    const exact = masterColumns.find((m) =>
      terms.some((t) => normalizeHeader(m.name) === normalizeHeader(t))
    );
    if (exact) return exact.id;
    const partial = masterColumns.find((m) => {
      const norm = normalizeHeader(m.name);
      return terms.some((t) => norm.includes(normalizeHeader(t)));
    });
    return partial ? partial.id : null;
  };

  const emailColumnId = findByTerms([
    'email',
    'e-mail',
    'username',
    'user name',
    'mail',
    'brugernavn',
    'e-post',
  ]);
  const employeeIdColumnId = findByTerms([
    'salary identifier',
    'payroll id',
    'employee id',
    'salary id',
    's.id',
    'sid',
    'staff id',
    'emp id',
    'lønnummer',
    'personalnummer',
  ]);
  const firstNameColumnId = findByTerms([
    'first name',
    'firstname',
    'fornavn',
    'förnamn',
    'vorname',
    'given name',
  ]);
  const lastNameColumnId = findByTerms([
    'last name',
    'lastname',
    'surname',
    'efternavn',
    'efternamn',
    'nachname',
    'family name',
  ]);
  const fullNameColumnId = findByTerms(['full name', 'fullname', 'employee name', 'name', 'navn']);

  const checkedColumnIds: string[] = [];
  if (emailColumnId) {
    checkedColumnIds.push(emailColumnId);
  } else if (employeeIdColumnId) {
    checkedColumnIds.push(employeeIdColumnId);
  }

  return {
    checkedColumnIds,
    checkFullName:
      checkedColumnIds.length === 0 &&
      Boolean(fullNameColumnId || (firstNameColumnId && lastNameColumnId)),
    emailColumnId,
    firstNameColumnId,
    lastNameColumnId,
    fullNameColumnId,
  };
};

/**
 * Flags potential duplicate employee records across or within files for every active
 * user-selected field without suppressing multi-field overlaps or altering cell values.
 */
export const detectDuplicateGroups = (
  mergedRows: MergedRowWithLineage[],
  masterColumns: MasterColumn[],
  config: DuplicateDetectionConfig
): DuplicateGroup[] => {
  const groups: DuplicateGroup[] = [];
  const masterColById = new Map<string, MasterColumn>(masterColumns.map((c) => [c.id, c]));

  const collectByRule = (
    ruleKey: string,
    kind: DuplicateGroup['kind'],
    columnIds: string[],
    fieldName: string,
    reasonLabel: string,
    extractKey: (row: MergedRowWithLineage) => { normKey: string; displayValue: string } | null
  ) => {
    const bucket = new Map<string, { displayValue: string; rows: MergedRowWithLineage[] }>();
    for (const row of mergedRows) {
      const extracted = extractKey(row);
      if (!extracted || !extracted.normKey) continue;
      const existing = bucket.get(extracted.normKey);
      if (existing) {
        existing.rows.push(row);
      } else {
        bucket.set(extracted.normKey, {
          displayValue: extracted.displayValue,
          rows: [row],
        });
      }
    }

    for (const [normKey, entry] of bucket.entries()) {
      if (entry.rows.length < 2) continue;

      groups.push({
        groupId: `${ruleKey}_${normKey}`,
        kind,
        columnIds,
        fieldName,
        reasonLabel,
        matchValue: entry.displayValue,
        records: entry.rows,
      });
    }
  };

  // 1. Check every user-selected master column independently
  for (const colId of config.checkedColumnIds) {
    const col = masterColById.get(colId);
    if (!col) continue;
    const fieldName = col.name.trim() || 'Column';
    collectByRule(
      `col_${col.id}`,
      'column',
      [col.id],
      fieldName,
      `Duplicate ${fieldName}`,
      (row) => {
        const val = (row.valuesByMasterId[col.id] || '').trim();
        if (!val) return null;
        return { normKey: val.toLowerCase(), displayValue: val };
      }
    );
  }

  // 2. Optional combined Full Name (First + Last Name) duplicate check
  if (config.checkFullName) {
    if (
      config.firstNameColumnId &&
      config.lastNameColumnId &&
      masterColById.has(config.firstNameColumnId) &&
      masterColById.has(config.lastNameColumnId)
    ) {
      const fnId = config.firstNameColumnId;
      const lnId = config.lastNameColumnId;
      collectByRule(
        'full_name',
        'full_name',
        [fnId, lnId],
        'Full Name',
        'Duplicate Full Name',
        (row) => {
          const fn = (row.valuesByMasterId[fnId] || '').trim();
          const ln = (row.valuesByMasterId[lnId] || '').trim();
          if (!fn || !ln) return null;
          const combined = `${fn} ${ln}`;
          return { normKey: combined.toLowerCase().replace(/\s+/g, ' '), displayValue: combined };
        }
      );
    } else if (config.fullNameColumnId && masterColById.has(config.fullNameColumnId)) {
      const fullId = config.fullNameColumnId;
      if (!config.checkedColumnIds.includes(fullId)) {
        const colName = masterColById.get(fullId)?.name.trim() || 'Full Name';
        collectByRule(
          'full_name',
          'full_name',
          [fullId],
          colName,
          `Duplicate ${colName}`,
          (row) => {
            const val = (row.valuesByMasterId[fullId] || '').trim();
            if (!val) return null;
            return { normKey: val.toLowerCase().replace(/\s+/g, ' '), displayValue: val };
          }
        );
      }
    }
  }

  return groups;
};

/**
 * Helper to freeze top header row(s) in specified 1-based worksheet XML files via OOXML sheetViews.
 */
const freezeTopRowsInXlsx = async (
  xlsxData: ArrayBuffer,
  sheetNumbersToFreeze: number[]
): Promise<Blob> => {
  const zip = await JSZip.loadAsync(xlsxData);

  for (const sheetNum of sheetNumbersToFreeze) {
    const sheetPath = `xl/worksheets/sheet${sheetNum}.xml`;
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;

    let sheetXml = await sheetFile.async('string');
    const tabSelectedAttr = sheetNum === 1 ? ' tabSelected="1"' : '';
    const frozenViews = `<sheetViews><sheetView${tabSelectedAttr} workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>`;

    if (/<sheetViews>[\s\S]*?<\/sheetViews>/.test(sheetXml)) {
      sheetXml = sheetXml.replace(/<sheetViews>[\s\S]*?<\/sheetViews>/, frozenViews);
    } else {
      sheetXml = sheetXml.replace(/<sheetData>/, `${frozenViews}<sheetData>`);
    }
    zip.file(sheetPath, sheetXml);
  }

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
};

const computeColumnWidths = (aoa: string[][], minWidth = 12, maxWidth = 42): { wch: number }[] => {
  if (aoa.length === 0) return [];
  const colCount = Math.max(...aoa.map((r) => r.length));
  const widths: { wch: number }[] = [];
  for (let c = 0; c < colCount; c++) {
    let maxLen = minWidth;
    const sampleLimit = Math.min(aoa.length, 400);
    for (let r = 0; r < sampleLimit; r++) {
      const val = aoa[r]?.[c];
      if (val !== undefined && val !== null) {
        const len = String(val).length + 3;
        if (len > maxLen) maxLen = len;
      }
    }
    widths.push({ wch: Math.min(maxLen, maxWidth) });
  }
  return widths;
};

const buildEmployeeIdentityPreview = (
  row: MergedRowWithLineage,
  masterColumns: MasterColumn[],
  dupConfig: DuplicateDetectionConfig
): string => {
  const parts: string[] = [];
  if (dupConfig.firstNameColumnId && dupConfig.lastNameColumnId) {
    const full = `${row.valuesByMasterId[dupConfig.firstNameColumnId] || ''} ${row.valuesByMasterId[dupConfig.lastNameColumnId] || ''}`.trim();
    if (full) parts.push(full);
  } else if (dupConfig.fullNameColumnId) {
    const full = (row.valuesByMasterId[dupConfig.fullNameColumnId] || '').trim();
    if (full) parts.push(full);
  }
  if (dupConfig.emailColumnId) {
    const email = (row.valuesByMasterId[dupConfig.emailColumnId] || '').trim();
    if (email) parts.push(email);
  }
  if (parts.length === 0) {
    for (const col of masterColumns.slice(0, 2)) {
      const v = (row.valuesByMasterId[col.id] || '').trim();
      if (v) parts.push(v);
    }
  }
  return parts.join(' — ') || '-';
};

/**
 * Generates and downloads a clean, styled Excel (.xlsx) workbook entirely locally:
 * - Sheet 1 ("Employees"): Clean standardized included employee records matching finalized Master Columns.
 * - Sheet 2 ("Excluded Employees", included whenever rows are excluded): Full verbatim row info for
 *   excluded employees with source origin and highlighted duplicate error cells & reasons.
 * - Final Sheet ("Source Traceability"): Merge audit summary, per-file mapping summary, and
 *   exact 1-to-1 row-by-row source lineage for every exported employee row.
 */
export const exportMergedWorkbookXlsx = async ({
  mergedRows,
  excludedRecordIds,
  duplicateGroups,
  files,
  masterColumns,
  mappings,
  alignments,
  dupConfig,
  outputFileName,
  trimmedWhitespaceInfo,
}: {
  mergedRows: MergedRowWithLineage[];
  excludedRecordIds: Set<string>;
  duplicateGroups: DuplicateGroup[];
  files: UploadedSpreadsheet[];
  masterColumns: MasterColumn[];
  mappings: Record<string, FileColumnMapping>;
  alignments: Record<string, FileAlignmentSummary>;
  dupConfig: DuplicateDetectionConfig;
  outputFileName: string;
  trimmedWhitespaceInfo?: { applied: boolean; cellCount: number };
}): Promise<{ exportedRowCount: number; excludedRowCount: number; downloadedName: string }> => {
  const finalRows = mergedRows.filter((r) => !excludedRecordIds.has(r.recordId));
  const excludedRows = mergedRows.filter((r) => excludedRecordIds.has(r.recordId));
  const validFiles = files.filter((f) => !f.parseError && f.columns.length > 0);
  const masterNameById = new Map(masterColumns.map((c) => [c.id, c.name]));

  // Build per-record duplicate error lookup for highlighting in Excluded Employees sheet
  const duplicateInfoByRecordId = new Map<
    string,
    { details: string[]; errorMasterColIds: Set<string> }
  >();
  for (const grp of duplicateGroups) {
    const detailText = `${grp.reasonLabel} (${grp.matchValue})`;
    for (const rec of grp.records) {
      let info = duplicateInfoByRecordId.get(rec.recordId);
      if (!info) {
        info = { details: [], errorMasterColIds: new Set<string>() };
        duplicateInfoByRecordId.set(rec.recordId, info);
      }
      if (!info.details.includes(detailText)) {
        info.details.push(detailText);
      }
      for (const colId of grp.columnIds) {
        info.errorMasterColIds.add(colId);
      }
    }
  }

  // --- SHEET 1: Employees (100% clean, verbatim lossless cells for Planday import) ---
  const headers = masterColumns.map((c) => c.name);
  const employeesDisplayAoa: string[][] = [
    headers,
    ...finalRows.map((row) => masterColumns.map((col) => row.valuesByMasterId[col.id] ?? '')),
  ];

  const headerCellStyle = {
    font: { bold: true, color: { rgb: '1E3A8A' }, sz: 11 },
    fill: { fgColor: { rgb: 'EFF6FF' } },
    alignment: { vertical: 'center', horizontal: 'left' },
    border: {
      bottom: { style: 'medium', color: { rgb: '93C5FD' } },
      top: { style: 'thin', color: { rgb: 'DBEAFE' } },
      left: { style: 'thin', color: { rgb: 'DBEAFE' } },
      right: { style: 'thin', color: { rgb: 'DBEAFE' } },
    },
  };

  const employeesWs: XLSX.WorkSheet = {};

  // Write styled header row (row 0)
  for (let c = 0; c < headers.length; c++) {
    const addr = XLSX.utils.encode_cell({ r: 0, c });
    employeesWs[addr] = {
      t: 's',
      v: headers[c],
      s: headerCellStyle,
    };
  }

  // Write every data cell verbatim preserving exact original type, raw value, and number/date format
  for (let rIdx = 0; rIdx < finalRows.length; rIdx++) {
    const row = finalRows[rIdx];
    const excelRow = rIdx + 1;
    for (let c = 0; c < masterColumns.length; c++) {
      const col = masterColumns[c];
      const rawCell = row.rawCellsByMasterId[col.id];
      if (!rawCell) continue;
      const addr = XLSX.utils.encode_cell({ r: excelRow, c });
      const cellObj: XLSX.CellObject = {
        t: rawCell.t,
        v: rawCell.v,
      };
      if (rawCell.z !== undefined) {
        cellObj.z = rawCell.z;
      }
      employeesWs[addr] = cellObj;
    }
  }

  employeesWs['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: finalRows.length, c: Math.max(0, headers.length - 1) },
  });
  employeesWs['!cols'] = computeColumnWidths(employeesDisplayAoa, 14, 38);

  // --- OPTIONAL SHEET 2: Excluded Employees (full verbatim row data + highlighted duplicate errors) ---
  let excludedWs: XLSX.WorkSheet | null = null;
  if (excludedRows.length > 0) {
    const excludedMetaHeaders = ['Duplicate / Exclusion Reason', 'Source File', 'Source Row #'];
    const excludedAllHeaders = [...excludedMetaHeaders, ...headers];
    const excludedDisplayAoa: string[][] = [excludedAllHeaders];

    const excludedMetaHeaderStyle = {
      font: { bold: true, color: { rgb: '991B1B' }, sz: 11 },
      fill: { fgColor: { rgb: 'FEE2E2' } },
      alignment: { vertical: 'center', horizontal: 'left' },
      border: {
        bottom: { style: 'medium', color: { rgb: 'FCA5A5' } },
        top: { style: 'thin', color: { rgb: 'FECACA' } },
        left: { style: 'thin', color: { rgb: 'FECACA' } },
        right: { style: 'thin', color: { rgb: 'FECACA' } },
      },
    };

    const dupReasonCellStyle = {
      font: { bold: true, color: { rgb: '991B1B' }, sz: 10 },
      fill: { fgColor: { rgb: 'FEE2E2' } },
      alignment: { vertical: 'center', horizontal: 'left' },
      border: {
        top: { style: 'thin', color: { rgb: 'FCA5A5' } },
        bottom: { style: 'thin', color: { rgb: 'FCA5A5' } },
        left: { style: 'thin', color: { rgb: 'FCA5A5' } },
        right: { style: 'thin', color: { rgb: 'FCA5A5' } },
      },
    };

    const manualReasonCellStyle = {
      font: { italic: true, color: { rgb: '4B5563' }, sz: 10 },
      fill: { fgColor: { rgb: 'F3F4F6' } },
      alignment: { vertical: 'center', horizontal: 'left' },
      border: {
        top: { style: 'thin', color: { rgb: 'E5E7EB' } },
        bottom: { style: 'thin', color: { rgb: 'E5E7EB' } },
        left: { style: 'thin', color: { rgb: 'E5E7EB' } },
        right: { style: 'thin', color: { rgb: 'E5E7EB' } },
      },
    };

    const dupErrorDataCellStyle = {
      font: { bold: true, color: { rgb: '991B1B' } },
      fill: { fgColor: { rgb: 'FECACA' } },
      border: {
        top: { style: 'thin', color: { rgb: 'DC2626' } },
        bottom: { style: 'thin', color: { rgb: 'DC2626' } },
        left: { style: 'thin', color: { rgb: 'DC2626' } },
        right: { style: 'thin', color: { rgb: 'DC2626' } },
      },
    };

    const softRowTintStyle = {
      fill: { fgColor: { rgb: 'FEF2F2' } },
    };

    excludedWs = {};

    // Header row
    for (let c = 0; c < excludedAllHeaders.length; c++) {
      const addr = XLSX.utils.encode_cell({ r: 0, c });
      excludedWs[addr] = {
        t: 's',
        v: excludedAllHeaders[c],
        s: c < excludedMetaHeaders.length ? excludedMetaHeaderStyle : headerCellStyle,
      };
    }

    // Excluded employee rows with full verbatim fields & highlighted duplicate cells
    for (let rIdx = 0; rIdx < excludedRows.length; rIdx++) {
      const row = excludedRows[rIdx];
      const excelRow = rIdx + 1;
      const dupInfo = duplicateInfoByRecordId.get(row.recordId);
      const hasDupError = Boolean(dupInfo && dupInfo.details.length > 0);
      const reasonText = hasDupError
        ? dupInfo!.details.join(' | ')
        : 'Manually excluded by user';

      excludedDisplayAoa.push([
        reasonText,
        row.fileName,
        String(row.originalRowNumber),
        ...masterColumns.map((col) => row.valuesByMasterId[col.id] ?? ''),
      ]);

      // Col 0: Duplicate / Exclusion Reason
      excludedWs[XLSX.utils.encode_cell({ r: excelRow, c: 0 })] = {
        t: 's',
        v: reasonText,
        s: hasDupError ? dupReasonCellStyle : manualReasonCellStyle,
      };

      // Col 1: Source File
      excludedWs[XLSX.utils.encode_cell({ r: excelRow, c: 1 })] = {
        t: 's',
        v: row.fileName,
        ...(hasDupError ? { s: softRowTintStyle } : {}),
      };

      // Col 2: Source Row #
      excludedWs[XLSX.utils.encode_cell({ r: excelRow, c: 2 })] = {
        t: 'n',
        v: row.originalRowNumber,
        ...(hasDupError ? { s: softRowTintStyle } : {}),
      };

      // Cols 3..N: Full master row information (verbatim) + duplicate cell error highlighting
      for (let c = 0; c < masterColumns.length; c++) {
        const col = masterColumns[c];
        const rawCell = row.rawCellsByMasterId[col.id];
        const isDuplicateErrorCell = Boolean(dupInfo?.errorMasterColIds.has(col.id));
        const addr = XLSX.utils.encode_cell({ r: excelRow, c: c + excludedMetaHeaders.length });

        if (!rawCell) {
          if (isDuplicateErrorCell) {
            excludedWs[addr] = { t: 's', v: '', s: dupErrorDataCellStyle };
          } else if (hasDupError) {
            excludedWs[addr] = { t: 's', v: '', s: softRowTintStyle };
          }
          continue;
        }

        const cellObj: XLSX.CellObject = {
          t: rawCell.t,
          v: rawCell.v,
        };
        if (rawCell.z !== undefined) {
          cellObj.z = rawCell.z;
        }
        if (isDuplicateErrorCell) {
          cellObj.s = dupErrorDataCellStyle;
        } else if (hasDupError) {
          cellObj.s = softRowTintStyle;
        }
        excludedWs[addr] = cellObj;
      }
    }

    excludedWs['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: excludedRows.length, c: Math.max(0, excludedAllHeaders.length - 1) },
    });
    excludedWs['!cols'] = computeColumnWidths(excludedDisplayAoa, 14, 48);
  }

  // --- FINAL SHEET: Source Traceability ---
  const totalBlankSkipped = validFiles.reduce((s, f) => s + f.skippedBlankRows, 0);
  const totalHiddenSkipped = validFiles.reduce((s, f) => s + f.skippedHiddenRows, 0);
  const exportedPerFile = new Map<string, number>();
  const excludedPerFile = new Map<string, number>();

  for (const row of mergedRows) {
    if (excludedRecordIds.has(row.recordId)) {
      excludedPerFile.set(row.fileId, (excludedPerFile.get(row.fileId) || 0) + 1);
    } else {
      exportedPerFile.set(row.fileId, (exportedPerFile.get(row.fileId) || 0) + 1);
    }
  }

  const activeDupFieldNames: string[] = [
    ...dupConfig.checkedColumnIds
      .map((id) => masterNameById.get(id))
      .filter((n): n is string => Boolean(n)),
    ...(dupConfig.checkFullName ? ['Full Name'] : []),
  ];

  const traceAoa: string[][] = [];
  const sectionHeaderRows: number[] = [];
  const tableHeaderRows: number[] = [];

  // Block 1: Export Summary
  sectionHeaderRows.push(traceAoa.length);
  traceAoa.push(['MERGE SUMMARY']);
  traceAoa.push(['Generated At (Local)', new Date().toLocaleString()]);
  traceAoa.push(['Source Files Merged', String(validFiles.length)]);
  traceAoa.push(['Exported Employee Rows (Employees Sheet)', String(finalRows.length)]);
  traceAoa.push([
    'Excluded Employee Rows',
    excludedRows.length > 0
      ? `${excludedRows.length} (Exported to "Excluded Employees" sheet with duplicate errors highlighted)`
      : '0',
  ]);
  traceAoa.push([
    'Duplicate Check Fields Used',
    activeDupFieldNames.length > 0 ? activeDupFieldNames.join(', ') : 'None',
  ]);
  traceAoa.push(['Hidden Rows Excluded', String(totalHiddenSkipped)]);
  traceAoa.push(['Auto-Skipped Blank Rows', String(totalBlankSkipped)]);
  traceAoa.push([
    'Leading/Trailing Spaces Fixed',
    trimmedWhitespaceInfo?.applied
      ? `Yes (${trimmedWhitespaceInfo.cellCount} text cells trimmed)`
      : 'No (Original verbatim spacing preserved)',
  ]);
  traceAoa.push(['Master Columns', String(masterColumns.length)]);
  traceAoa.push([]);

  // Block 2: Input File & Mapping Audit
  sectionHeaderRows.push(traceAoa.length);
  traceAoa.push(['INPUT FILE & COLUMN MAPPING AUDIT']);
  tableHeaderRows.push(traceAoa.length);
  traceAoa.push([
    'Source File',
    'Sheet Used',
    'Total Sheets',
    'Rows Exported',
    'Hidden Rows Excluded',
    'Blank Rows Skipped',
    'Rows Excluded (Moved to Excluded Sheet)',
    'Schema Status',
    'Column Mappings Applied',
  ]);

  for (const file of validFiles) {
    const mapping = mappings[file.id];
    const alignment = alignments[file.id];
    const statusText =
      alignment?.status === 'exact_match'
        ? 'Exact Match'
        : alignment?.status === 'reordered_match'
          ? 'Reordered (Auto-Aligned)'
          : 'Outlier (Mapped)';

    const mappingSummaryParts: string[] = [];
    if (mapping) {
      for (const col of file.columns) {
        const targetId = mapping.colIndexToMasterId[col.index];
        if (targetId && targetId !== IGNORE_COLUMN_TARGET) {
          const targetName = masterNameById.get(targetId) || targetId;
          if (normalizeHeader(col.uniqueHeader) !== normalizeHeader(targetName)) {
            mappingSummaryParts.push(`${col.uniqueHeader} -> ${targetName}`);
          }
        } else {
          mappingSummaryParts.push(`${col.uniqueHeader} (Ignored)`);
        }
      }
      for (const [mId, defaultVal] of Object.entries(mapping.missingColumnDefaults)) {
        if (defaultVal.trim()) {
          mappingSummaryParts.push(`[Default] ${masterNameById.get(mId) || mId} = "${defaultVal.trim()}"`);
        }
      }
    }

    traceAoa.push([
      file.fileName,
      file.sheetName,
      String(file.totalSheets),
      String(exportedPerFile.get(file.id) || 0),
      String(file.skippedHiddenRows),
      String(file.skippedBlankRows),
      String(excludedPerFile.get(file.id) || 0),
      statusText,
      mappingSummaryParts.length > 0 ? mappingSummaryParts.join('; ') : 'All columns matched directly',
    ]);
  }

  traceAoa.push([]);

  // Block 3: Row-by-Row Source Lineage (exact 1-to-1 map to Sheet 1 row numbers)
  sectionHeaderRows.push(traceAoa.length);
  traceAoa.push(['ROW-BY-ROW SOURCE TRACEABILITY']);
  tableHeaderRows.push(traceAoa.length);
  traceAoa.push([
    'Employees Sheet Row #',
    'Source File',
    'Source Sheet',
    'Original Row #',
    'Schema Status',
    'Employee Identifier Preview',
  ]);

  finalRows.forEach((row, idx) => {
    const excelRowNumOnEmployeesSheet = idx + 2; // Row 1 is headers, Row 2 is first employee
    traceAoa.push([
      String(excelRowNumOnEmployeesSheet),
      row.fileName,
      row.sheetName,
      String(row.originalRowNumber),
      row.fileAlignmentLabel,
      buildEmployeeIdentityPreview(row, masterColumns, dupConfig),
    ]);
  });

  const traceWs = XLSX.utils.aoa_to_sheet(traceAoa);
  traceWs['!cols'] = computeColumnWidths(traceAoa, 16, 60);

  const sectionBannerStyle = {
    font: { bold: true, color: { rgb: '111827' }, sz: 11 },
    fill: { fgColor: { rgb: 'E5E7EB' } },
  };
  const subHeaderStyle = {
    font: { bold: true, color: { rgb: '1E3A8A' }, sz: 10 },
    fill: { fgColor: { rgb: 'EFF6FF' } },
    border: { bottom: { style: 'thin', color: { rgb: '93C5FD' } } },
  };

  for (const r of sectionHeaderRows) {
    const addr = XLSX.utils.encode_cell({ r, c: 0 });
    if (traceWs[addr]) traceWs[addr].s = sectionBannerStyle;
  }
  for (const r of tableHeaderRows) {
    const rowLen = traceAoa[r]?.length || 0;
    for (let c = 0; c < rowLen; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      if (traceWs[addr]) traceWs[addr].s = subHeaderStyle;
    }
  }

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, employeesWs, 'Employees');
  const sheetsToFreeze = [1];
  if (excludedWs) {
    XLSX.utils.book_append_sheet(wb, excludedWs, 'Excluded Employees');
    sheetsToFreeze.push(2);
  }
  XLSX.utils.book_append_sheet(wb, traceWs, 'Source Traceability');

  const rawBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  const enhancedBlob = await freezeTopRowsInXlsx(rawBuffer, sheetsToFreeze);

  const cleanBase = outputFileName.trim().replace(/\.xlsx$/i, '') || 'Planday_Merged_Employees';
  const downloadedName = `${cleanBase}.xlsx`;

  const url = URL.createObjectURL(enhancedBlob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = downloadedName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1500);

  return {
    exportedRowCount: finalRows.length,
    excludedRowCount: excludedRows.length,
    downloadedName,
  };
};

/**
 * Generates a realistic 5-file local test batch purely in memory (zero network) so users
 * can explore consensus detection, grouped outlier mapping, blank-row skipping, and duplicate review.
 */
export const createSampleSpreadsheetBatch = async (): Promise<UploadedSpreadsheet[]> => {
  const buildFromCsv = async (name: string, csv: string): Promise<UploadedSpreadsheet> => {
    const file = new File([csv], name, { type: 'text/csv' });
    return parseSpreadsheetFile(file);
  };

  const standardHeader = 'First Name,Last Name,Email,Cell Phone,Primary Department,Employee Group,Hired Date,Salary Identifier';

  const file1 = await buildFromCsv(
    'Store_01_Copenhagen_Central.csv',
    [
      standardHeader,
      'Emma,Lindholm,emma.lindholm@nordicbistro.dk,+45 20 11 44 01,Kitchen,Chef,2024-03-01,EMP-1001',
      '  Lucas,Sørensen ,lucas.sorensen@nordicbistro.dk,+45 20 11 44 02,Front of House,Waiter ,2024-06-15,EMP-1002',
      ',,,,,,,',
      'Freja,Møller,freja.moller@nordicbistro.dk,+45 20 11 44 03,Bar,Bartender,2025-01-10,EMP-1003',
      'Noah,Vestergaard,noah.vestergaard@nordicbistro.dk,+45 20 11 44 04,Front of House,Shift Manager,2023-09-01,EMP-1004',
    ].join('\n')
  );

  const file2 = await buildFromCsv(
    'Store_02_Aarhus_Harbor.csv',
    [
      standardHeader,
      'Clara,Nørgaard,clara.norgaard@nordicbistro.dk,+45 31 22 55 11,Kitchen,Sous Chef,2024-02-01,EMP-2001',
      'Oliver,Bjerre,oliver.bjerre@nordicbistro.dk,+45 31 22 55 12,Bar,Bartender,2024-08-20,EMP-2002',
      'Sofia,Dahl, sofia.dahl@nordicbistro.dk ,+45 31 22 55 13,Front of House,Waiter,2025-02-01,EMP-2003',
    ].join('\n')
  );

  // Reordered columns only (auto-aligned)
  const file3 = await buildFromCsv(
    'Store_03_Odense_Square.csv',
    [
      'Email,First Name,Last Name,Primary Department,Employee Group,Cell Phone,Salary Identifier,Hired Date',
      'mikkel.holm@nordicbistro.dk,Mikkel,Holm,Kitchen,Kitchen Assistant,+45 40 33 66 21,EMP-3001,2024-05-12',
      'ida.krog@nordicbistro.dk,Ida,Krog,Front of House,Waiter,+45 40 33 66 22,EMP-3002,2024-11-01',
      'emma.lindholm@nordicbistro.dk,Emma,Lindholm,Kitchen,Chef,+45 20 11 44 01,EMP-1001,2024-03-01',
    ].join('\n')
  );

  // Outlier variant A (renamed headers, missing Salary Identifier, extra Uniform Size column)
  const outlierHeaderA = 'Fornavn;Efternavn;E-mail;Mobile;Location;Role;Start Date;Uniform Size';
  const file4 = await buildFromCsv(
    'Store_04_Aalborg_North.csv',
    [
      outlierHeaderA,
      'Alma ;Kjeldsen; alma.kjeldsen@nordicbistro.dk;+45 51 44 77 31;Front of House;Waiter;2025-01-15;M',
      'Victor;Lund;victor.lund@nordicbistro.dk;+45 51 44 77 32;Kitchen;Chef;2024-04-01;L',
      ';;;;;;;',
      'Maja;Bruun;maja.bruun@nordicbistro.dk;+45 51 44 77 33;Bar;Bartender;2024-10-01;S',
    ].join('\n')
  );

  // Outlier variant A (second store sharing exact same outlier schema so grouped mapping shines)
  const file5 = await buildFromCsv(
    'Store_05_Esbjerg_Marina.csv',
    [
      outlierHeaderA,
      'Emil;Kragh;emil.kragh@nordicbistro.dk;+45 60 55 88 41;Kitchen;Kitchen Assistant;2025-03-01;L',
      'Laura;Thomsen;laura.thomsen@nordicbistro.dk;+45 60 55 88 42;Front of House;Shift Manager;2023-11-15;M',
      'Oliver;Bjerre;oliver.bjerre@nordicbistro.dk;+45 31 22 55 12;Bar;Bartender;2024-08-20;M',
    ].join('\n')
  );

  return [file1, file2, file3, file4, file5];
};

export const formatFileSize = (bytes: number): string => {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
};
