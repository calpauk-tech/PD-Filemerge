import React, { useState, useMemo, useRef } from 'react';
import {
  ArrowLeft,
  Download,
  Search,
  AlertTriangle,
  CheckCircle2,
  Pencil,
  ChevronDown,
  ChevronUp,
  ChevronLeft,
  ChevronRight,
  FileSpreadsheet,
  Users,
  ShieldCheck,
  Wand2,
  RotateCcw,
  RefreshCw,
  Eye,
  EyeOff,
} from 'lucide-react';
import type {
  CellEditOverride,
  CellEditTarget,
  DuplicateDetectionConfig,
  DuplicateGroup,
  FileAlignmentSummary,
  FileColumnMapping,
  MasterColumn,
  MergedRowWithLineage,
  UploadedSpreadsheet,
} from '../types';
import {
  analyzeMergedOuterWhitespace,
  hasOuterWhitespace,
  normalizeHeader,
  splitOuterWhitespace,
} from '../utils/spreadsheetEngine';
import { ScrollableTableContainer } from './ScrollableTableContainer';

interface ReviewExportStepProps {
  files: UploadedSpreadsheet[];
  masterColumns: MasterColumn[];
  mappings: Record<string, FileColumnMapping>;
  alignments: Record<string, FileAlignmentSummary>;
  mergedRows: MergedRowWithLineage[];
  dupConfig: DuplicateDetectionConfig;
  duplicateGroups: DuplicateGroup[];
  excludedRecordIds: Set<string>;
  trimOuterWhitespace: boolean;
  originalWhitespaceCellCount: number;
  trimmedCellCount: number;
  editedCellCount: number;
  editedCellKeys: Set<string>;
  originalValueByEditedKey: Map<string, string>;
  onEditCellValue: (target: CellEditTarget, nextValue: string) => void;
  onCommitBatchCellEdits: (edits: CellEditOverride[]) => void;
  onRevertAllCellEdits: () => void;
  onToggleTrimOuterWhitespace: (enabled: boolean) => void;
  onUpdateDupConfig: (next: DuplicateDetectionConfig) => void;
  onToggleExcludeRecord: (recordId: string) => void;
  onSetExcludeRecords: (recordIds: string[], exclude: boolean) => void;
  onExcludeExtraDuplicates: () => void;
  onKeepAllRows: () => void;
  onRenameMasterColumn: (id: string, newName: string) => void;
  onExportXlsx: (
    outputFileName: string
  ) => Promise<{ exportedRowCount: number; excludedRowCount: number; downloadedName: string }>;
  onBack: () => void;
  onStartOver: () => void;
}

type RowsPerPageOption = 50 | 100 | 200 | 'all';
const ROWS_PER_PAGE_OPTIONS: RowsPerPageOption[] = [50, 100, 200, 'all'];

interface TablePaginationFooterProps {
  totalItems: number;
  page: number;
  rowsPerPage: RowsPerPageOption;
  unitLabel?: string;
  sizeLabel?: string;
  borderTop?: boolean;
  onPageChange: (nextPage: number) => void;
  onRowsPerPageChange: (nextSize: RowsPerPageOption) => void;
}

const TablePaginationFooter: React.FC<TablePaginationFooterProps> = ({
  totalItems,
  page,
  rowsPerPage,
  unitLabel = 'rows',
  sizeLabel = 'Rows per page:',
  borderTop = true,
  onPageChange,
  onRowsPerPageChange,
}) => {
  if (totalItems === 0) return null;

  const totalPages =
    rowsPerPage === 'all' ? 1 : Math.max(1, Math.ceil(totalItems / rowsPerPage));
  const safePage = Math.min(page, totalPages);
  const startIdx = rowsPerPage === 'all' ? 1 : (safePage - 1) * rowsPerPage + 1;
  const endIdx =
    rowsPerPage === 'all' ? totalItems : Math.min(safePage * rowsPerPage, totalItems);

  return (
    <div
      className={`px-4 py-2.5 bg-gray-50 ${
        borderTop ? 'border-t border-gray-200' : ''
      } flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 text-xs text-gray-600`}
    >
      <div className="flex flex-col gap-1.5">
        <span className="tabular-nums font-medium text-gray-700">
          Showing {startIdx.toLocaleString()}–{endIdx.toLocaleString()} of{' '}
          {totalItems.toLocaleString()} {unitLabel}
        </span>
        <div className="flex flex-wrap items-center gap-1.5">
          <span className="text-[11px] text-gray-500 mr-0.5">{sizeLabel}</span>
          {ROWS_PER_PAGE_OPTIONS.map((opt) => {
            const isActive = rowsPerPage === opt;
            return (
              <button
                key={String(opt)}
                type="button"
                onClick={() => {
                  onRowsPerPageChange(opt);
                  onPageChange(1);
                }}
                className={`px-2 py-0.5 text-[11px] rounded border transition-colors tabular-nums ${
                  isActive
                    ? 'bg-blue-600 text-white border-blue-600 font-semibold shadow-2xs'
                    : 'bg-white text-gray-700 border-gray-300 hover:bg-gray-100'
                }`}
              >
                {opt === 'all' ? 'All' : opt}
              </button>
            );
          })}
        </div>
      </div>

      {totalPages > 1 && (
        <div className="flex items-center gap-2 shrink-0 self-start sm:self-center">
          <button
            type="button"
            onClick={() => onPageChange(Math.max(1, safePage - 1))}
            disabled={safePage <= 1}
            className="inline-flex items-center gap-1 px-2.5 py-1 border border-gray-300 bg-white rounded hover:bg-gray-50 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
            Prev
          </button>
          <span className="tabular-nums font-medium">
            Page {safePage} of {totalPages}
          </span>
          <button
            type="button"
            onClick={() => onPageChange(Math.min(totalPages, safePage + 1))}
            disabled={safePage >= totalPages}
            className="inline-flex items-center gap-1 px-2.5 py-1 border border-gray-300 bg-white rounded hover:bg-gray-50 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            Next
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
        </div>
      )}
    </div>
  );
};

const renderWhitespaceTooltip = (val: string): string => {
  if (!hasOuterWhitespace(val)) return val;
  const { leading, trailing } = splitOuterWhitespace(val);
  const parts: string[] = [];
  if (leading.length > 0) parts.push(`${leading.length} leading`);
  if (trailing.length > 0) parts.push(`${trailing.length} trailing`);
  return `"${val}" (${parts.join(', ')} space${leading.length + trailing.length === 1 ? '' : 's'})`;
};

const WhitespaceHighlightedValue: React.FC<{ value: string; highlight: boolean }> = ({
  value,
  highlight,
}) => {
  if (!value) {
    return <span className="text-gray-300">—</span>;
  }
  if (!highlight || !hasOuterWhitespace(value)) {
    return <span className="whitespace-pre">{value}</span>;
  }
  const { leading, core, trailing } = splitOuterWhitespace(value);
  return (
    <span className="inline-flex items-center whitespace-pre">
      {leading.length > 0 && (
        <span
          className="bg-amber-300 text-amber-950 font-mono rounded-xs px-0.5 text-[11px] leading-tight select-none"
          title={`${leading.length} leading space${leading.length === 1 ? '' : 's'}`}
        >
          {'␣'.repeat(leading.length)}
        </span>
      )}
      <span>{core}</span>
      {trailing.length > 0 && (
        <span
          className="bg-amber-300 text-amber-950 font-mono rounded-xs px-0.5 text-[11px] leading-tight select-none"
          title={`${trailing.length} trailing space${trailing.length === 1 ? '' : 's'}`}
        >
          {'␣'.repeat(trailing.length)}
        </span>
      )}
    </span>
  );
};

interface EditableDataCellProps {
  recordId: string;
  fileId: string;
  originalRowNumber: number;
  masterColId: string;
  columnName: string;
  value: string;
  isEdited: boolean;
  isPending?: boolean;
  originalValue?: string;
  highlightSpaces: boolean;
  isDupErrorCell: boolean;
  dupLabels?: string[];
  variant: 'duplicate' | 'master';
  onCommitEdit: (target: CellEditTarget, nextValue: string) => void;
  onLiveDirtyChange?: (isDirty: boolean) => void;
}

/**
 * Self-contained, strictly row-locked inline editable cell.
 * Captures the immutable (recordId, fileId, originalRowNumber, masterColId) identity
 * when editing begins and verifies it on commit so edits can never leak to another row.
 */
const EditableDataCell: React.FC<EditableDataCellProps> = ({
  recordId,
  fileId,
  originalRowNumber,
  masterColId,
  columnName,
  value,
  isEdited,
  isPending = false,
  originalValue,
  highlightSpaces,
  isDupErrorCell,
  dupLabels,
  variant,
  onCommitEdit,
  onLiveDirtyChange,
}) => {
  const [isEditing, setIsEditing] = useState(false);
  const [draft, setDraft] = useState(value);
  const draftRef = useRef(value);
  const finishedRef = useRef(false);
  const editSessionRef = useRef<(CellEditTarget & { initialValue: string }) | null>(null);

  const startEditing = () => {
    if (isEditing) return;
    editSessionRef.current = {
      recordId,
      fileId,
      originalRowNumber,
      masterColId,
      initialValue: value,
    };
    finishedRef.current = false;
    draftRef.current = value;
    setDraft(value);
    setIsEditing(true);
    onLiveDirtyChange?.(false);
  };

  const commitEdit = () => {
    if (finishedRef.current) return;
    finishedRef.current = true;
    const session = editSessionRef.current;
    editSessionRef.current = null;
    setIsEditing(false);
    onLiveDirtyChange?.(false);

    if (!session) return;
    if (
      session.recordId !== recordId ||
      session.fileId !== fileId ||
      session.originalRowNumber !== originalRowNumber ||
      session.masterColId !== masterColId
    ) {
      return;
    }

    const finalValue = draftRef.current;
    if (finalValue !== session.initialValue) {
      onCommitEdit(
        {
          recordId: session.recordId,
          fileId: session.fileId,
          originalRowNumber: session.originalRowNumber,
          masterColId: session.masterColId,
        },
        finalValue
      );
    }
  };

  const cancelEdit = () => {
    if (finishedRef.current) return;
    finishedRef.current = true;
    editSessionRef.current = null;
    setIsEditing(false);
    onLiveDirtyChange?.(false);
  };

  const cellHasSpaces = highlightSpaces && hasOuterWhitespace(value);
  const maxWidthClass = variant === 'duplicate' ? 'max-w-[200px]' : 'max-w-[240px]';

  let cellColorClass = '';
  if (variant === 'duplicate') {
    cellColorClass = isPending
      ? 'bg-blue-100/80 text-blue-950 font-semibold ring-1 ring-inset ring-blue-400/70'
      : isDupErrorCell
        ? 'bg-red-50/90 text-red-900 font-semibold'
        : cellHasSpaces
          ? 'bg-amber-50/90 text-gray-600'
          : isEdited
            ? 'bg-blue-50/60 text-gray-900'
            : 'text-gray-600';
  } else {
    cellColorClass = isDupErrorCell
      ? 'bg-red-100/80 text-red-900 font-semibold ring-1 ring-inset ring-red-300/80'
      : cellHasSpaces
        ? 'bg-amber-100/70 ring-1 ring-inset ring-amber-300/80 text-gray-800'
        : isEdited
          ? 'bg-blue-50/60 text-gray-900'
          : 'text-gray-800';
  }

  const editedAccentClass = isPending
    ? 'border-l-2 border-l-blue-600'
    : isEdited
      ? 'border-l-2 border-l-blue-500'
      : '';

  const tooltipParts: string[] = [];
  if (isPending) {
    tooltipParts.push('Pending change — click Re-validate to apply');
  }
  if (isDupErrorCell && dupLabels && dupLabels.length > 0) {
    tooltipParts.push(dupLabels.join(', '));
  }
  const valueDesc = renderWhitespaceTooltip(value);
  if (valueDesc) tooltipParts.push(valueDesc);
  if (isEdited && !isPending) {
    tooltipParts.push(`Edited (original: "${originalValue ?? ''}")`);
  }
  tooltipParts.push('Click to edit');
  const fullTooltip = tooltipParts.join(' — ');

  if (isEditing) {
    return (
      <td
        className="py-1 px-1.5 align-middle min-w-[150px] bg-blue-50/40"
        onClick={(e) => e.stopPropagation()}
      >
        <input
          key={`${recordId}::${masterColId}`}
          type="text"
          autoFocus
          value={draft}
          aria-label={`Edit ${columnName} for Row ${originalRowNumber}`}
          onChange={(e) => {
            const nextVal = e.target.value;
            draftRef.current = nextVal;
            setDraft(nextVal);
            if (editSessionRef.current) {
              onLiveDirtyChange?.(nextVal !== editSessionRef.current.initialValue);
            }
          }}
          onBlur={commitEdit}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              commitEdit();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              cancelEdit();
            }
          }}
          onClick={(e) => e.stopPropagation()}
          className="w-full min-w-[135px] px-2 py-1 text-xs font-normal text-gray-900 bg-white border-2 border-blue-600 rounded shadow-xs focus:outline-none no-underline"
        />
      </td>
    );
  }

  return (
    <td
      onClick={startEditing}
      className={`py-2 px-3 ${maxWidthClass} truncate cursor-text transition-shadow hover:ring-1 hover:ring-inset hover:ring-blue-400/80 ${cellColorClass} ${editedAccentClass}`}
      title={fullTooltip}
    >
      <WhitespaceHighlightedValue value={value} highlight={highlightSpaces} />
    </td>
  );
};

export const ReviewExportStep: React.FC<ReviewExportStepProps> = ({
  files,
  masterColumns,
  mergedRows,
  dupConfig,
  duplicateGroups,
  excludedRecordIds,
  trimOuterWhitespace,
  originalWhitespaceCellCount,
  trimmedCellCount,
  editedCellCount,
  editedCellKeys,
  originalValueByEditedKey,
  onEditCellValue,
  onCommitBatchCellEdits,
  onRevertAllCellEdits,
  onToggleTrimOuterWhitespace,
  onUpdateDupConfig,
  onToggleExcludeRecord,
  onSetExcludeRecords,
  onExcludeExtraDuplicates,
  onKeepAllRows,
  onRenameMasterColumn,
  onExportXlsx,
  onBack,
  onStartOver,
}) => {
  const todayStr = new Date().toISOString().split('T')[0];
  const [outputFileName, setOutputFileName] = useState(`Planday_Merged_Employees_${todayStr}`);
  const [showRenamePanel, setShowRenamePanel] = useState(false);
  const [showDuplicatesPanel, setShowDuplicatesPanel] = useState(true);
  const [dupFieldSearch, setDupFieldSearch] = useState('');
  const [dupReasonFilter, setDupReasonFilter] = useState<string>('ALL');
  const [highlightSpaces, setHighlightSpaces] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');
  const [fileFilter, setFileFilter] = useState<string>('ALL');
  const [rowStatusFilter, setRowStatusFilter] = useState<'all' | 'duplicates' | 'whitespace' | 'excluded'>('all');
  const [page, setPage] = useState(1);
  const [rowsPerPage, setRowsPerPage] = useState<RowsPerPageOption>(50);
  const [dupPage, setDupPage] = useState(1);
  const [dupRowsPerPage, setDupRowsPerPage] = useState<RowsPerPageOption>(50);

  // Staged edits per duplicate table — remain local to that duplicate table until "Re-validate" is clicked
  const [pendingDupEdits, setPendingDupEdits] = useState<
    Record<string, Record<string, CellEditOverride>>
  >({});
  const pendingDupEditsRef = useRef<Record<string, Record<string, CellEditOverride>>>({});
  // Tracks if an actively focused cell in a duplicate table currently has unsaved keystrokes differing from its value
  const [liveDirtyGroupId, setLiveDirtyGroupId] = useState<string | null>(null);

  const updatePendingDupEdits = (
    updater: (
      prev: Record<string, Record<string, CellEditOverride>>
    ) => Record<string, Record<string, CellEditOverride>>
  ) => {
    const next = updater(pendingDupEditsRef.current);
    pendingDupEditsRef.current = next;
    setPendingDupEdits(next);
  };

  const stageDuplicateCellEdit = (
    groupId: string,
    target: CellEditTarget,
    nextValue: string,
    committedValue: string
  ) => {
    const cellKey = `${target.recordId}::${target.masterColId}`;
    updatePendingDupEdits((prev) => {
      const groupMap = prev[groupId] || {};
      if (nextValue === committedValue) {
        if (!(cellKey in groupMap)) return prev;
        const nextGroup = { ...groupMap };
        delete nextGroup[cellKey];
        const nextAll = { ...prev };
        if (Object.keys(nextGroup).length === 0) {
          delete nextAll[groupId];
        } else {
          nextAll[groupId] = nextGroup;
        }
        return nextAll;
      }

      const frozenOverride: CellEditOverride = Object.freeze({
        recordId: target.recordId,
        fileId: target.fileId,
        originalRowNumber: target.originalRowNumber,
        masterColId: target.masterColId,
        value: nextValue,
      });

      return {
        ...prev,
        [groupId]: {
          ...groupMap,
          [cellKey]: frozenOverride,
        },
      };
    });
  };

  const handleRevalidateGroup = (groupId: string) => {
    const groupMap = pendingDupEditsRef.current[groupId];
    if (!groupMap) return;
    const overrides = Object.values(groupMap) as CellEditOverride[];
    if (overrides.length === 0) return;

    const committedCellKeys = new Set(overrides.map((o) => `${o.recordId}::${o.masterColId}`));
    onCommitBatchCellEdits(overrides);
    setExportSuccess(null);

    updatePendingDupEdits((prev) => {
      const nextAll: Record<string, Record<string, CellEditOverride>> = {};
      for (const [gId, map] of Object.entries(prev) as [
        string,
        Record<string, CellEditOverride>,
      ][]) {
        if (gId === groupId) continue;
        const remaining: Record<string, CellEditOverride> = {};
        for (const [cKey, ov] of Object.entries(map) as [string, CellEditOverride][]) {
          if (!committedCellKeys.has(cKey)) {
            remaining[cKey] = ov;
          }
        }
        if (Object.keys(remaining).length > 0) {
          nextAll[gId] = remaining;
        }
      }
      return nextAll;
    });
    setLiveDirtyGroupId((cur) => (cur === groupId ? null : cur));
  };

  const handleDiscardGroupEdits = (groupId: string) => {
    updatePendingDupEdits((prev) => {
      if (!(groupId in prev)) return prev;
      const next = { ...prev };
      delete next[groupId];
      return next;
    });
    setLiveDirtyGroupId((cur) => (cur === groupId ? null : cur));
  };

  const clearPendingCellAcrossDuplicateTables = (target: CellEditTarget) => {
    const cellKey = `${target.recordId}::${target.masterColId}`;
    updatePendingDupEdits((prev) => {
      let changed = false;
      const nextAll: Record<string, Record<string, CellEditOverride>> = {};
      for (const [gId, map] of Object.entries(prev) as [
        string,
        Record<string, CellEditOverride>,
      ][]) {
        if (cellKey in map) {
          changed = true;
          const remaining = { ...map };
          delete remaining[cellKey];
          if (Object.keys(remaining).length > 0) {
            nextAll[gId] = remaining;
          }
        } else {
          nextAll[gId] = map;
        }
      }
      return changed ? nextAll : prev;
    });
  };

  const activeDuplicateGroupIdSet = useMemo(
    () => new Set(duplicateGroups.map((g) => g.groupId)),
    [duplicateGroups]
  );

  const totalPendingDupEdits = useMemo(() => {
    let count = 0;
    for (const [gId, map] of Object.entries(pendingDupEdits) as [
      string,
      Record<string, CellEditOverride>,
    ][]) {
      if (!activeDuplicateGroupIdSet.has(gId)) continue;
      count += Object.keys(map).length;
    }
    return count;
  }, [pendingDupEdits, activeDuplicateGroupIdSet]);

  const handleRevalidateAllGroups = () => {
    const allOverrides: CellEditOverride[] = [];
    for (const [gId, map] of Object.entries(pendingDupEditsRef.current) as [
      string,
      Record<string, CellEditOverride>,
    ][]) {
      if (!activeDuplicateGroupIdSet.has(gId)) continue;
      for (const ov of Object.values(map) as CellEditOverride[]) {
        allOverrides.push(ov);
      }
    }
    if (allOverrides.length === 0) return;
    onCommitBatchCellEdits(allOverrides);
    setExportSuccess(null);
    updatePendingDupEdits(() => ({}));
    setLiveDirtyGroupId(null);
  };

  const [isExporting, setIsExporting] = useState(false);
  const [exportSuccess, setExportSuccess] = useState<{
    downloadedName: string;
    count: number;
    excludedCount: number;
  } | null>(null);

  const validFiles = useMemo(
    () => files.filter((f) => !f.parseError && f.columns.length > 0),
    [files]
  );

  const totalSkippedBlanks = useMemo(
    () => validFiles.reduce((sum, f) => sum + f.skippedBlankRows, 0),
    [validFiles]
  );
  const totalSkippedHidden = useMemo(
    () => validFiles.reduce((sum, f) => sum + f.skippedHiddenRows, 0),
    [validFiles]
  );

  const activeWhitespaceSummary = useMemo(
    () => analyzeMergedOuterWhitespace(mergedRows, masterColumns),
    [mergedRows, masterColumns]
  );

  // Per-record duplicate metadata: exact labels ("Duplicate Email", "Duplicate S.ID") + offending column IDs
  const duplicateInfoByRecordId = useMemo(() => {
    const map = new Map<string, { labels: string[]; errorColIds: Set<string> }>();
    for (const grp of duplicateGroups) {
      for (const rec of grp.records) {
        let entry = map.get(rec.recordId);
        if (!entry) {
          entry = { labels: [], errorColIds: new Set<string>() };
          map.set(rec.recordId, entry);
        }
        if (!entry.labels.includes(grp.reasonLabel)) {
          entry.labels.push(grp.reasonLabel);
        }
        for (const colId of grp.columnIds) {
          entry.errorColIds.add(colId);
        }
      }
    }
    return map;
  }, [duplicateGroups]);

  const duplicateRecordIdSet = useMemo(
    () => new Set<string>(duplicateInfoByRecordId.keys()),
    [duplicateInfoByRecordId]
  );

  const duplicateReasonCounts = useMemo(() => {
    const counts = new Map<string, number>();
    for (const grp of duplicateGroups) {
      counts.set(grp.reasonLabel, (counts.get(grp.reasonLabel) || 0) + 1);
    }
    return Array.from(counts.entries());
  }, [duplicateGroups]);

  const visibleDuplicateGroups = useMemo(() => {
    if (dupReasonFilter === 'ALL') return duplicateGroups;
    const filtered = duplicateGroups.filter((g) => g.reasonLabel === dupReasonFilter);
    return filtered.length > 0 ? filtered : duplicateGroups;
  }, [duplicateGroups, dupReasonFilter]);

  const dupTotalPages =
    dupRowsPerPage === 'all'
      ? 1
      : Math.max(1, Math.ceil(visibleDuplicateGroups.length / dupRowsPerPage));
  const safeDupPage = Math.min(dupPage, dupTotalPages);
  const pageDuplicateGroups = useMemo(() => {
    if (dupRowsPerPage === 'all') return visibleDuplicateGroups;
    const start = (safeDupPage - 1) * dupRowsPerPage;
    return visibleDuplicateGroups.slice(start, start + dupRowsPerPage);
  }, [visibleDuplicateGroups, safeDupPage, dupRowsPerPage]);

  const activeDuplicateFieldLabels = useMemo(() => {
    const nameById = new Map<string, string>(masterColumns.map((c) => [c.id, c.name]));
    const labels: string[] = [];
    for (const id of dupConfig.checkedColumnIds) {
      const name = nameById.get(id);
      if (name) labels.push(name);
    }
    if (dupConfig.checkFullName) {
      labels.push('Full Name');
    }
    return labels;
  }, [masterColumns, dupConfig]);

  const toggleDuplicateColumn = (colId: string) => {
    const exists = dupConfig.checkedColumnIds.includes(colId);
    const nextIds = exists
      ? dupConfig.checkedColumnIds.filter((id) => id !== colId)
      : [...dupConfig.checkedColumnIds, colId];
    onUpdateDupConfig({
      ...dupConfig,
      checkedColumnIds: nextIds,
    });
    setDupReasonFilter('ALL');
    setDupPage(1);
  };

  const canCheckFullName = Boolean(
    (dupConfig.firstNameColumnId &&
      dupConfig.lastNameColumnId &&
      masterColumns.some((c) => c.id === dupConfig.firstNameColumnId) &&
      masterColumns.some((c) => c.id === dupConfig.lastNameColumnId)) ||
      (dupConfig.fullNameColumnId &&
        masterColumns.some((c) => c.id === dupConfig.fullNameColumnId))
  );

  const filteredDupFieldColumns = useMemo(() => {
    const q = dupFieldSearch.trim().toLowerCase();
    if (!q) return masterColumns;
    return masterColumns.filter((mc) => mc.name.toLowerCase().includes(q));
  }, [masterColumns, dupFieldSearch]);

  // Validate master column names before export
  const headerValidation = useMemo(() => {
    const emptyIds = new Set<string>();
    const dupIds = new Set<string>();
    const seen = new Map<string, string[]>();

    for (const col of masterColumns) {
      const trimmed = col.name.trim();
      if (!trimmed) {
        emptyIds.add(col.id);
        continue;
      }
      const norm = normalizeHeader(trimmed);
      const list = seen.get(norm) || [];
      list.push(col.id);
      seen.set(norm, list);
    }
    for (const ids of seen.values()) {
      if (ids.length > 1) ids.forEach((id) => dupIds.add(id));
    }
    return { emptyIds, dupIds, hasErrors: emptyIds.size > 0 || dupIds.size > 0 };
  }, [masterColumns]);

  const includedRows = useMemo(
    () => mergedRows.filter((r) => !excludedRecordIds.has(r.recordId)),
    [mergedRows, excludedRecordIds]
  );

  const excludedRows = useMemo(
    () => mergedRows.filter((r) => excludedRecordIds.has(r.recordId)),
    [mergedRows, excludedRecordIds]
  );

  const exportedRowCount = includedRows.length;

  // Dynamic counts strictly for INCLUDED rows in the Master Review Table
  const includedDuplicateCount = useMemo(
    () => includedRows.filter((r) => duplicateRecordIdSet.has(r.recordId)).length,
    [includedRows, duplicateRecordIdSet]
  );

  const includedWhitespaceCount = useMemo(
    () => includedRows.filter((r) => activeWhitespaceSummary.rowIds.has(r.recordId)).length,
    [includedRows, activeWhitespaceSummary]
  );

  const includedCountByFile = useMemo(() => {
    const map = new Map<string, number>();
    for (const r of includedRows) {
      map.set(r.fileId, (map.get(r.fileId) || 0) + 1);
    }
    return map;
  }, [includedRows]);

  // All record IDs across currently visible duplicate groups (for Select All / Deselect All)
  const visibleDuplicateRecordIds = useMemo(() => {
    const seen = new Set<string>();
    for (const grp of visibleDuplicateGroups) {
      for (const rec of grp.records) {
        seen.add(rec.recordId);
      }
    }
    return Array.from(seen);
  }, [visibleDuplicateGroups]);

  const allVisibleDuplicatesExcluded = useMemo(
    () =>
      visibleDuplicateRecordIds.length > 0 &&
      visibleDuplicateRecordIds.every((id) => excludedRecordIds.has(id)),
    [visibleDuplicateRecordIds, excludedRecordIds]
  );

  const allVisibleDuplicatesIncluded = useMemo(
    () =>
      visibleDuplicateRecordIds.length > 0 &&
      visibleDuplicateRecordIds.every((id) => !excludedRecordIds.has(id)),
    [visibleDuplicateRecordIds, excludedRecordIds]
  );

  // If user is on the Excluded tab and restores the last excluded row, return to Included view
  const effectiveRowStatusFilter =
    rowStatusFilter === 'excluded' && excludedRows.length === 0 ? 'all' : rowStatusFilter;

  // Filtered rows: Master Review Table strictly excludes deselected rows; Excluded tab shows only deselected rows
  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const baseRows = effectiveRowStatusFilter === 'excluded' ? excludedRows : includedRows;

    return baseRows.filter((row) => {
      if (fileFilter !== 'ALL' && row.fileId !== fileFilter) return false;
      if (
        effectiveRowStatusFilter === 'duplicates' &&
        !duplicateRecordIdSet.has(row.recordId)
      ) {
        return false;
      }
      if (
        effectiveRowStatusFilter === 'whitespace' &&
        !activeWhitespaceSummary.rowIds.has(row.recordId)
      ) {
        return false;
      }

      if (q) {
        if (row.fileName.toLowerCase().includes(q)) return true;
        return masterColumns.some((col) =>
          (row.valuesByMasterId[col.id] || '').toLowerCase().includes(q)
        );
      }
      return true;
    });
  }, [
    includedRows,
    excludedRows,
    fileFilter,
    effectiveRowStatusFilter,
    searchQuery,
    masterColumns,
    duplicateRecordIdSet,
    activeWhitespaceSummary,
  ]);

  const totalPages =
    rowsPerPage === 'all' ? 1 : Math.max(1, Math.ceil(filteredRows.length / rowsPerPage));
  const safePage = Math.min(page, totalPages);
  const pageRows = useMemo(() => {
    if (rowsPerPage === 'all') return filteredRows;
    const start = (safePage - 1) * rowsPerPage;
    return filteredRows.slice(start, start + rowsPerPage);
  }, [filteredRows, safePage, rowsPerPage]);

  const handleExportClick = async () => {
    if (headerValidation.hasErrors || (exportedRowCount === 0 && excludedRecordIds.size === 0) || isExporting) return;
    setIsExporting(true);
    setExportSuccess(null);
    try {
      const result = await onExportXlsx(outputFileName);
      setExportSuccess({
        downloadedName: result.downloadedName,
        count: result.exportedRowCount,
        excludedCount: result.excludedRowCount,
      });
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="bg-white p-6 sm:p-8 rounded-xl shadow-lg border border-gray-200 w-full mx-auto">
      {/* Header */}
      <div className="flex flex-col md:flex-row md:items-start md:justify-between gap-4 mb-6">
        <div>
          <h2 className="text-2xl font-bold text-gray-900">Review, Deduplicate &amp; Export</h2>
          <p className="text-sm text-gray-500 mt-1">
            Verify combined employee rows, review flagged duplicates, rename any output headers if needed, and download your standardized Excel file.
          </p>
        </div>
        <div className="flex items-center gap-2 text-xs text-gray-600 bg-gray-50 border border-gray-200 rounded-lg px-3 py-2 shrink-0">
          <ShieldCheck className="w-4 h-4 text-green-600 shrink-0" />
          <span>Row-locked alignment verified · Local .xlsx export</span>
        </div>
      </div>

      {/* Sanity-Check Metric Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-4 mb-6 pb-6 border-b border-gray-200">
        <div className="p-4 rounded-xl border border-gray-200 bg-gray-50/60">
          <p className="text-xs font-medium text-gray-500">Source Files Merged</p>
          <p className="text-2xl font-bold text-gray-900 mt-1 tabular-nums">{validFiles.length}</p>
          <p className="text-xs text-gray-500 mt-0.5 tabular-nums">
            {masterColumns.length} standardized columns
          </p>
        </div>

        <div className="p-4 rounded-xl border border-gray-200 bg-gray-50/60">
          <p className="text-xs font-medium text-gray-500">Employees to Export</p>
          <p className="text-2xl font-bold text-blue-700 mt-1 tabular-nums">
            {exportedRowCount.toLocaleString()}
          </p>
          <p className="text-xs text-gray-500 mt-0.5 tabular-nums">
            {excludedRecordIds.size > 0
              ? `${excludedRecordIds.size} excluded (saved to separate sheet)`
              : `From ${mergedRows.length.toLocaleString()} total rows`}
          </p>
        </div>

        <div className="p-4 rounded-xl border border-gray-200 bg-gray-50/60">
          <p className="text-xs font-medium text-gray-500">Hidden &amp; Blank Rows Excluded</p>
          <p className="text-2xl font-bold text-gray-900 mt-1 tabular-nums">
            {(totalSkippedHidden + totalSkippedBlanks).toLocaleString()}
          </p>
          <p className="text-xs text-gray-500 mt-0.5 tabular-nums">
            {totalSkippedHidden.toLocaleString()} hidden · {totalSkippedBlanks.toLocaleString()} blank
          </p>
        </div>

        <div className="p-4 rounded-xl border border-gray-200 bg-gray-50/60">
          <p className="text-xs font-medium text-gray-500">Potential Duplicate Groups</p>
          <p
            className={`text-2xl font-bold mt-1 tabular-nums ${
              duplicateGroups.length > 0 ? 'text-amber-700' : 'text-green-700'
            }`}
          >
            {duplicateGroups.length}
          </p>
          <p className="text-xs text-gray-500 mt-0.5">
            {duplicateGroups.length > 0 ? 'Flagged below for review' : 'No duplicates detected'}
          </p>
        </div>
      </div>

      {/* Collapsible Panel 1: Final Rename of Master Output Columns */}
      <div className="mb-6 border border-gray-200 rounded-xl overflow-hidden">
        <button
          type="button"
          onClick={() => setShowRenamePanel((v) => !v)}
          className="w-full px-5 py-3.5 bg-gray-50 hover:bg-gray-100/80 flex items-center justify-between text-left transition-colors"
        >
          <div className="flex items-center gap-2.5">
            <Pencil className="w-4 h-4 text-blue-600 shrink-0" />
            <span className="text-sm font-bold text-gray-900">
              Rename Output Columns Before Export
            </span>
            <span className="text-xs text-gray-500 hidden sm:inline">
              — Customize final Sheet 1 headers without breaking any file mappings
            </span>
            {headerValidation.hasErrors && (
              <span className="text-xs font-semibold text-red-600 ml-2">Fix header error</span>
            )}
          </div>
          {showRenamePanel ? (
            <ChevronUp className="w-4 h-4 text-gray-500 shrink-0" />
          ) : (
            <ChevronDown className="w-4 h-4 text-gray-500 shrink-0" />
          )}
        </button>

        {showRenamePanel && (
          <div className="p-5 border-t border-gray-200 bg-white">
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
              {masterColumns.map((col, idx) => {
                const isEmpty = headerValidation.emptyIds.has(col.id);
                const isDup = headerValidation.dupIds.has(col.id);
                return (
                  <div key={col.id} className="flex flex-col gap-1">
                    <label className="text-[11px] font-medium text-gray-500 tabular-nums">
                      Column {idx + 1}
                    </label>
                    <input
                      type="text"
                      value={col.name}
                      onChange={(e) => onRenameMasterColumn(col.id, e.target.value)}
                      className={`px-3 py-1.5 text-sm border rounded-md focus:outline-none focus:ring-2 ${
                        isEmpty || isDup
                          ? 'border-red-400 bg-red-50/40 focus:ring-red-300'
                          : 'border-gray-300 focus:ring-blue-500'
                      }`}
                    />
                    {isEmpty && <span className="text-[11px] text-red-600">Header cannot be empty</span>}
                    {isDup && <span className="text-[11px] text-red-600">Duplicate header name</span>}
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {/* Collapsible Panel 2: Potential Duplicates Review */}
      <div className="mb-6 border border-gray-200 rounded-xl overflow-hidden">
        <button
          type="button"
          onClick={() => setShowDuplicatesPanel((v) => !v)}
          className="w-full px-5 py-3.5 bg-gray-50 hover:bg-gray-100/80 flex items-center justify-between text-left transition-colors"
        >
          <div className="flex items-center gap-2.5 flex-wrap">
            <Users
              className={`w-4 h-4 shrink-0 ${
                duplicateGroups.length > 0 ? 'text-amber-600' : 'text-green-600'
              }`}
            />
            <span className="text-sm font-bold text-gray-900">
              Duplicate Employee Review ({duplicateGroups.length} flagged group{duplicateGroups.length === 1 ? '' : 's'})
            </span>
            <span className="text-xs text-gray-500">
              · Checking:{' '}
              <strong className="text-gray-700">
                {activeDuplicateFieldLabels.length > 0
                  ? activeDuplicateFieldLabels.join(', ')
                  : 'No fields selected'}
              </strong>
            </span>
            {excludedRecordIds.size > 0 && (
              <span className="text-xs font-semibold text-blue-700 tabular-nums">
                · {excludedRecordIds.size} row{excludedRecordIds.size === 1 ? '' : 's'} excluded (exported to Excluded Employees sheet)
              </span>
            )}
          </div>
          {showDuplicatesPanel ? (
            <ChevronUp className="w-4 h-4 text-gray-500 shrink-0" />
          ) : (
            <ChevronDown className="w-4 h-4 text-gray-500 shrink-0" />
          )}
        </button>

        {showDuplicatesPanel && (
          <div className="p-5 border-t border-gray-200 bg-white">
            {/* Multi-Field Duplicate Detection Selector */}
            <div className="pb-4 mb-4 border-b border-gray-100">
              <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3 mb-3">
                <div>
                  <h4 className="text-xs font-bold text-gray-800">
                    Fields to Check for Duplicates
                  </h4>
                  <p className="text-xs text-gray-500 mt-0.5">
                    Select any columns besides Email (e.g. S.ID, Payroll ID, Phone) to flag matching values across or within files. Click any cell in a duplicate table below to edit it, then click <strong className="text-blue-700">Re-validate</strong> on that table to push changes to the Master Review Table and refresh duplicates.
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  {totalPendingDupEdits > 0 && (
                    <button
                      type="button"
                      onClick={handleRevalidateAllGroups}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-700 border border-blue-700 rounded-md shadow-xs transition-colors whitespace-nowrap"
                    >
                      <RefreshCw className="w-3.5 h-3.5" />
                      Re-validate All ({totalPendingDupEdits})
                    </button>
                  )}
                  {masterColumns.length > 10 && (
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-gray-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                      <input
                        type="text"
                        value={dupFieldSearch}
                        onChange={(e) => setDupFieldSearch(e.target.value)}
                        placeholder="Filter fields..."
                        className="pl-7 pr-2.5 py-1 text-xs border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 w-40"
                      />
                    </div>
                  )}
                  {visibleDuplicateRecordIds.length > 0 && (
                    <>
                      <button
                        type="button"
                        onClick={() => onSetExcludeRecords(visibleDuplicateRecordIds, true)}
                        disabled={allVisibleDuplicatesExcluded}
                        className="px-3 py-1.5 text-xs font-semibold text-red-700 bg-red-50 border border-red-200 hover:bg-red-100 disabled:opacity-45 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap"
                      >
                        Deselect All Duplicates
                      </button>
                      <button
                        type="button"
                        onClick={() => onSetExcludeRecords(visibleDuplicateRecordIds, false)}
                        disabled={allVisibleDuplicatesIncluded}
                        className="px-3 py-1.5 text-xs font-semibold text-blue-700 bg-blue-50 border border-blue-200 hover:bg-blue-100 disabled:opacity-45 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap"
                      >
                        Select All Duplicates
                      </button>
                      <button
                        type="button"
                        onClick={onExcludeExtraDuplicates}
                        className="px-3 py-1.5 text-xs font-semibold text-amber-800 bg-amber-50 border border-amber-200 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap"
                      >
                        Keep First Copy Only
                      </button>
                    </>
                  )}
                  {excludedRecordIds.size > 0 && (
                    <button
                      type="button"
                      onClick={onKeepAllRows}
                      className="px-3 py-1.5 text-xs font-semibold text-gray-700 bg-white border border-gray-300 hover:bg-gray-50 rounded-md transition-colors whitespace-nowrap"
                    >
                      Restore All Excluded ({excludedRecordIds.size})
                    </button>
                  )}
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {filteredDupFieldColumns.map((mc) => {
                  const isChecked = dupConfig.checkedColumnIds.includes(mc.id);
                  return (
                    <label
                      key={mc.id}
                      className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-lg border text-xs font-medium cursor-pointer transition-colors select-none ${
                        isChecked
                          ? 'bg-blue-50 border-blue-400 text-blue-900 font-semibold'
                          : 'bg-white border-gray-200 text-gray-700 hover:bg-gray-50 hover:border-gray-300'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={isChecked}
                        onChange={() => toggleDuplicateColumn(mc.id)}
                        className="rounded border-gray-300 text-blue-600 focus:ring-blue-500"
                      />
                      <span>{mc.name || 'Untitled'}</span>
                    </label>
                  );
                })}

                {canCheckFullName && (
                  <label
                    className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-lg border text-xs font-medium cursor-pointer transition-colors select-none ${
                      dupConfig.checkFullName
                        ? 'bg-blue-50 border-blue-400 text-blue-900 font-semibold'
                        : 'bg-white border-gray-200 text-gray-700 hover:bg-gray-50 hover:border-gray-300'
                    }`}
                  >
                    <input
                      type="checkbox"
                      checked={dupConfig.checkFullName}
                      onChange={(e) => {
                        onUpdateDupConfig({ ...dupConfig, checkFullName: e.target.checked });
                        setDupReasonFilter('ALL');
                        setDupPage(1);
                      }}
                      className="rounded border-gray-300 text-blue-600 focus:ring-blue-500"
                    />
                    <span>Full Name (First + Last)</span>
                  </label>
                )}
              </div>
            </div>

            {/* Duplicate Type Filter Strip when multiple field types produce duplicates */}
            {duplicateReasonCounts.length > 1 && (
              <div className="flex flex-wrap items-center gap-2 mb-4">
                <span className="text-xs font-semibold text-gray-500">Filter flagged type:</span>
                <button
                  type="button"
                  onClick={() => {
                    setDupReasonFilter('ALL');
                    setDupPage(1);
                  }}
                  className={`px-2.5 py-1 text-xs font-semibold rounded-md border transition-colors ${
                    dupReasonFilter === 'ALL'
                      ? 'bg-gray-900 text-white border-gray-900'
                      : 'bg-white text-gray-700 border-gray-200 hover:bg-gray-50'
                  }`}
                >
                  All ({duplicateGroups.length})
                </button>
                {duplicateReasonCounts.map(([reasonLabel, count]) => (
                  <button
                    key={reasonLabel}
                    type="button"
                    onClick={() => {
                      setDupReasonFilter(reasonLabel);
                      setDupPage(1);
                    }}
                    className={`px-2.5 py-1 text-xs font-semibold rounded-md border transition-colors tabular-nums ${
                      dupReasonFilter === reasonLabel
                        ? 'bg-red-600 text-white border-red-600'
                        : 'bg-red-50/70 text-red-800 border-red-200 hover:bg-red-50'
                    }`}
                  >
                    {reasonLabel} ({count})
                  </button>
                ))}
              </div>
            )}

            {duplicateGroups.length === 0 ? (
              <div className="py-4 text-center text-sm text-gray-500">
                {activeDuplicateFieldLabels.length === 0
                  ? 'Select at least one column above to scan for duplicate employees.'
                  : `No duplicates found across ${activeDuplicateFieldLabels.join(', ')}.`}
              </div>
            ) : (
              <div>
                <div className="space-y-4 max-h-[460px] overflow-y-auto pr-1">
                  {pageDuplicateGroups.map((group) => {
                  // Show duplicate column(s) first, followed by ALL other master columns so users can compare every detail
                  const groupColIdSet = new Set(group.columnIds);
                  const priorityCols = masterColumns.filter((c) => groupColIdSet.has(c.id));
                  const otherCols = masterColumns.filter((c) => !groupColIdSet.has(c.id));
                  const previewCols = [...priorityCols, ...otherCols];

                  const groupRecordIds = group.records.map((r) => r.recordId);
                  const includedInGroupCount = groupRecordIds.filter(
                    (id) => !excludedRecordIds.has(id)
                  ).length;
                  const allInGroupIncluded = includedInGroupCount === groupRecordIds.length;
                  const allInGroupExcluded = includedInGroupCount === 0;
                  const groupPendingMap = pendingDupEdits[group.groupId] || {};
                  const groupPendingCount = Object.keys(groupPendingMap).length;
                  const hasGroupChanges =
                    groupPendingCount > 0 || liveDirtyGroupId === group.groupId;

                  return (
                    <div
                      key={group.groupId}
                      className={`border rounded-lg overflow-hidden transition-colors ${
                        hasGroupChanges
                          ? 'border-blue-400 ring-1 ring-blue-200'
                          : 'border-red-200'
                      }`}
                    >
                      <div
                        className={`px-4 py-2.5 border-b flex flex-wrap items-center justify-between gap-2 text-xs ${
                          hasGroupChanges
                            ? 'bg-blue-50/60 border-blue-200'
                            : 'bg-red-50/60 border-red-200'
                        }`}
                      >
                        <div className="flex flex-wrap items-center gap-2">
                          <span className="inline-flex items-center px-2 py-0.5 rounded bg-red-100 text-red-800 font-bold border border-red-200">
                            {group.reasonLabel}
                          </span>
                          <span className="font-bold text-gray-900 font-mono">
                            {group.matchValue}
                          </span>
                          <span className="text-gray-400">·</span>
                          <span className="text-red-800 font-medium tabular-nums">
                            All {group.records.length} instances shown
                          </span>
                          <span className="text-gray-400">·</span>
                          <span className="text-gray-600 tabular-nums">
                            {includedInGroupCount} of {group.records.length} included in master
                          </span>
                          {hasGroupChanges && (
                            <>
                              <span className="text-gray-400">·</span>
                              <span className="text-blue-700 font-semibold tabular-nums">
                                {Math.max(1, groupPendingCount)} pending change
                                {groupPendingCount > 1 ? 's' : ''}
                              </span>
                            </>
                          )}
                        </div>

                        <div className="flex items-center gap-2 shrink-0">
                          {hasGroupChanges && (
                            <>
                              <button
                                type="button"
                                onClick={() => handleRevalidateGroup(group.groupId)}
                                className="inline-flex items-center gap-1.5 px-3 py-1 text-[11px] font-semibold text-white bg-blue-600 hover:bg-blue-700 border border-blue-700 rounded shadow-xs transition-colors whitespace-nowrap"
                              >
                                <RefreshCw className="w-3 h-3" />
                                Re-validate
                              </button>
                              {groupPendingCount > 0 && (
                                <button
                                  type="button"
                                  onClick={() => handleDiscardGroupEdits(group.groupId)}
                                  className="px-2 py-1 text-[11px] font-medium text-gray-600 hover:text-gray-900 bg-white border border-gray-200 hover:bg-gray-50 rounded transition-colors whitespace-nowrap"
                                >
                                  Discard
                                </button>
                              )}
                            </>
                          )}
                          <button
                            type="button"
                            onClick={() => onSetExcludeRecords(groupRecordIds, true)}
                            disabled={allInGroupExcluded}
                            className="px-2.5 py-1 text-[11px] font-semibold text-red-700 bg-white border border-red-200 hover:bg-red-50 disabled:opacity-40 disabled:cursor-not-allowed rounded transition-colors whitespace-nowrap"
                          >
                            Deselect All
                          </button>
                          <button
                            type="button"
                            onClick={() => onSetExcludeRecords(groupRecordIds, false)}
                            disabled={allInGroupIncluded}
                            className="px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-white border border-blue-200 hover:bg-blue-50 disabled:opacity-40 disabled:cursor-not-allowed rounded transition-colors whitespace-nowrap"
                          >
                            Select All
                          </button>
                        </div>
                      </div>
                      <ScrollableTableContainer>
                        <table className="w-full min-w-[760px] text-left text-xs">
                          <thead className="bg-gray-50 border-b border-gray-100">
                            <tr>
                              <th className="py-2 px-3 font-semibold text-gray-600 w-32 whitespace-nowrap">
                                <label className="inline-flex items-center gap-2 cursor-pointer select-none">
                                  <input
                                    type="checkbox"
                                    checked={allInGroupIncluded}
                                    ref={(el) => {
                                      if (el) {
                                        el.indeterminate =
                                          !allInGroupIncluded && !allInGroupExcluded;
                                      }
                                    }}
                                    onChange={() =>
                                      onSetExcludeRecords(groupRecordIds, allInGroupIncluded)
                                    }
                                    title={
                                      allInGroupIncluded
                                        ? 'Deselect all instances in this duplicate group'
                                        : 'Select all instances in this duplicate group'
                                    }
                                  />
                                  <span>Master Export</span>
                                </label>
                              </th>
                              <th className="py-2 px-3 font-semibold text-gray-600 whitespace-nowrap">
                                Instance
                              </th>
                              <th className="py-2 px-3 font-semibold text-gray-600 whitespace-nowrap">
                                Source File &amp; Row
                              </th>
                              {previewCols.map((col) => {
                                const isErrorCol = groupColIdSet.has(col.id);
                                return (
                                  <th
                                    key={col.id}
                                    className={`py-2 px-3 font-semibold whitespace-nowrap ${
                                      isErrorCol
                                        ? 'text-red-800 bg-red-50/70'
                                        : 'text-gray-600'
                                    }`}
                                  >
                                    {col.name}
                                  </th>
                                );
                              })}
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-gray-100">
                            {group.records.map((rec, instIdx) => {
                              const isExcluded = excludedRecordIds.has(rec.recordId);
                              return (
                                <tr
                                  key={`${group.groupId}::${rec.recordId}`}
                                  className={
                                    isExcluded
                                      ? 'bg-gray-50 text-gray-400 line-through'
                                      : 'hover:bg-gray-50/80'
                                  }
                                >
                                  <td className="py-2 px-3 whitespace-nowrap">
                                    <label className="inline-flex items-center gap-2 cursor-pointer">
                                      <input
                                        type="checkbox"
                                        checked={!isExcluded}
                                        onChange={() => onToggleExcludeRecord(rec.recordId)}
                                      />
                                      <span
                                        className={`no-underline text-[11px] font-semibold ${
                                          isExcluded ? 'text-red-600' : 'text-gray-700'
                                        }`}
                                      >
                                        {isExcluded ? 'Excluded' : 'Include'}
                                      </span>
                                    </label>
                                  </td>
                                  <td className="py-2 px-3 font-mono text-[11px] text-gray-500 whitespace-nowrap tabular-nums">
                                    #{instIdx + 1} of {group.records.length}
                                  </td>
                                  <td className="py-2 px-3 font-medium text-gray-700 whitespace-nowrap">
                                    {rec.fileName}{' '}
                                    <span className="text-gray-400 font-mono tabular-nums">
                                      (Row {rec.originalRowNumber})
                                    </span>
                                  </td>
                                  {previewCols.map((col) => {
                                    const committedVal = rec.valuesByMasterId[col.id] || '';
                                    const isErrorCol = groupColIdSet.has(col.id);
                                    const cellKey = `${rec.recordId}::${col.id}`;
                                    const pendingOverride = groupPendingMap[cellKey];
                                    const displayVal = pendingOverride
                                      ? pendingOverride.value
                                      : committedVal;
                                    const isEdited = editedCellKeys.has(cellKey);
                                    return (
                                      <EditableDataCell
                                        key={`${group.groupId}::${rec.recordId}::${col.id}`}
                                        recordId={rec.recordId}
                                        fileId={rec.fileId}
                                        originalRowNumber={rec.originalRowNumber}
                                        masterColId={col.id}
                                        columnName={col.name}
                                        value={displayVal}
                                        isEdited={isEdited}
                                        isPending={Boolean(pendingOverride)}
                                        originalValue={originalValueByEditedKey.get(cellKey)}
                                        highlightSpaces={highlightSpaces}
                                        isDupErrorCell={isErrorCol}
                                        dupLabels={isErrorCol ? [group.reasonLabel] : undefined}
                                        variant="duplicate"
                                        onLiveDirtyChange={(isDirty) => {
                                          setLiveDirtyGroupId((cur) => {
                                            if (isDirty) return group.groupId;
                                            return cur === group.groupId ? null : cur;
                                          });
                                        }}
                                        onCommitEdit={(target, nextVal) => {
                                          stageDuplicateCellEdit(
                                            group.groupId,
                                            target,
                                            nextVal,
                                            committedVal
                                          );
                                        }}
                                      />
                                    );
                                  })}
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </ScrollableTableContainer>
                    </div>
                  );
                  })}
                </div>
                <div className="mt-3 border border-gray-200 rounded-lg overflow-hidden">
                  <TablePaginationFooter
                    totalItems={visibleDuplicateGroups.length}
                    page={safeDupPage}
                    rowsPerPage={dupRowsPerPage}
                    unitLabel={visibleDuplicateGroups.length === 1 ? 'duplicate group' : 'duplicate groups'}
                    sizeLabel="Groups per page:"
                    borderTop={false}
                    onPageChange={setDupPage}
                    onRowsPerPageChange={setDupRowsPerPage}
                  />
                </div>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Leading / Trailing Whitespace Highlighter & Quick-Fix Bar */}
      {originalWhitespaceCellCount > 0 && (
        <div
          className={`mb-6 px-5 py-3.5 rounded-xl border flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${
            trimOuterWhitespace
              ? 'bg-green-50/70 border-green-200'
              : 'bg-amber-50/70 border-amber-200'
          }`}
        >
          <div className="flex items-start sm:items-center gap-2.5 text-xs">
            {trimOuterWhitespace ? (
              <CheckCircle2 className="w-4 h-4 text-green-600 shrink-0 mt-0.5 sm:mt-0" />
            ) : (
              <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5 sm:mt-0" />
            )}
            <div>
              {trimOuterWhitespace ? (
                <p className="text-green-900">
                  <strong>Fixed leading &amp; trailing spaces in {trimmedCellCount.toLocaleString()} cell{trimmedCellCount === 1 ? '' : 's'}.</strong>{' '}
                  Only outer whitespace on text cells was trimmed — dates, numbers, and internal spaces remain untouched.
                </p>
              ) : (
                <p className="text-amber-950">
                  <strong className="tabular-nums">
                    {activeWhitespaceSummary.cellCount.toLocaleString()} cell{activeWhitespaceSummary.cellCount === 1 ? '' : 's'} across{' '}
                    {activeWhitespaceSummary.rowIds.size.toLocaleString()} row{activeWhitespaceSummary.rowIds.size === 1 ? '' : 's'}
                  </strong>{' '}
                  contain leading or trailing spaces (shown as <span className="bg-amber-300 text-amber-950 font-mono rounded-xs px-1">␣</span>). Values are kept verbatim unless you choose to fix them.
                </p>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {!trimOuterWhitespace ? (
              <>
                <button
                  type="button"
                  onClick={() => setHighlightSpaces((v) => !v)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-900 bg-white border border-amber-300 hover:bg-amber-50 rounded-lg transition-colors whitespace-nowrap"
                >
                  {highlightSpaces ? <Eye className="w-3.5 h-3.5" /> : <EyeOff className="w-3.5 h-3.5" />}
                  {highlightSpaces ? 'Highlight: On' : 'Highlight: Off'}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onToggleTrimOuterWhitespace(true);
                    if (rowStatusFilter === 'whitespace') {
                      setRowStatusFilter('all');
                    }
                    setExportSuccess(null);
                  }}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow-xs transition-colors whitespace-nowrap"
                >
                  <Wand2 className="w-3.5 h-3.5" />
                  Fix All Leading/Trailing Spaces
                </button>
              </>
            ) : (
              <button
                type="button"
                onClick={() => {
                  onToggleTrimOuterWhitespace(false);
                  setExportSuccess(null);
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-green-900 bg-white border border-green-300 hover:bg-green-50 rounded-lg transition-colors whitespace-nowrap"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Undo Trim (Restore Verbatim)
              </button>
            )}
          </div>
        </div>
      )}

      {/* Combined Data Preview / Master Review Table */}
      <div className="mb-8">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3 mb-3">
          <div>
            <h3 className="text-base font-bold text-gray-900">
              {effectiveRowStatusFilter === 'excluded'
                ? 'Excluded Employees Preview'
                : 'Master Review Table'}{' '}
              <span className="text-sm font-normal text-gray-500 tabular-nums">
                {effectiveRowStatusFilter === 'excluded'
                  ? `(${filteredRows.length.toLocaleString()} excluded — exported to separate sheet)`
                  : `(${filteredRows.length.toLocaleString()} of ${exportedRowCount.toLocaleString()} included employees)`}
              </span>
            </h3>
            <p className="text-xs text-gray-500">
              {effectiveRowStatusFilter === 'excluded'
                ? 'These deselected employees will NOT appear in Sheet 1 (Employees). Click any cell to edit directly, or re-check any row to move it back.'
                : 'Only included employees appear here and in Sheet 1 (Employees). Click any cell to edit directly (Enter or click outside to save, Esc to cancel) — edits stay strictly locked to that employee row and refresh duplicates automatically.'}
            </p>
            {editedCellCount > 0 && (
              <div className="mt-2 inline-flex items-center gap-2 px-2.5 py-1 rounded-md bg-blue-50 border border-blue-200 text-xs text-blue-900">
                <Pencil className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                <span className="font-medium tabular-nums">
                  {editedCellCount.toLocaleString()} cell{editedCellCount === 1 ? '' : 's'} edited inline
                </span>
                <button
                  type="button"
                  onClick={() => {
                    onRevertAllCellEdits();
                    setExportSuccess(null);
                  }}
                  className="inline-flex items-center gap-1 ml-1 font-semibold text-blue-700 hover:text-blue-900 underline"
                >
                  <RotateCcw className="w-3 h-3" />
                  Undo All Edits
                </button>
              </div>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-gray-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  setPage(1);
                }}
                placeholder="Search employees..."
                className="pl-8 pr-3 py-1.5 text-xs border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500 w-48"
              />
            </div>

            <select
              value={fileFilter}
              onChange={(e) => {
                setFileFilter(e.target.value);
                setPage(1);
              }}
              className="text-xs border border-gray-300 rounded-lg px-2.5 py-1.5 bg-white text-gray-700 focus:outline-none focus:ring-2 focus:ring-blue-500 max-w-[220px]"
            >
              <option value="ALL">All Source Files ({validFiles.length})</option>
              {validFiles.map((f) => (
                <option key={f.id} value={f.id}>
                  {f.fileName} ({includedCountByFile.get(f.id) || 0} included)
                </option>
              ))}
            </select>

            <div className="inline-flex items-center gap-1 p-0.5 bg-gray-100 rounded-lg text-xs">
              <button
                type="button"
                onClick={() => {
                  setRowStatusFilter('all');
                  setPage(1);
                }}
                className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap tabular-nums ${
                  effectiveRowStatusFilter === 'all'
                    ? 'bg-white text-gray-900 shadow-xs'
                    : 'text-gray-600'
                }`}
              >
                Included ({exportedRowCount})
              </button>
              <button
                type="button"
                onClick={() => {
                  setRowStatusFilter('duplicates');
                  setPage(1);
                }}
                className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap tabular-nums ${
                  effectiveRowStatusFilter === 'duplicates'
                    ? 'bg-white text-red-700 shadow-xs'
                    : 'text-gray-600'
                }`}
              >
                Duplicates ({includedDuplicateCount})
              </button>
              {includedWhitespaceCount > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setRowStatusFilter('whitespace');
                    setPage(1);
                  }}
                  className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap tabular-nums ${
                    effectiveRowStatusFilter === 'whitespace'
                      ? 'bg-white text-amber-800 shadow-xs'
                      : 'text-gray-600'
                  }`}
                >
                  Spaces ({includedWhitespaceCount})
                </button>
              )}
              {excludedRows.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setRowStatusFilter('excluded');
                    setPage(1);
                  }}
                  className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap tabular-nums ${
                    effectiveRowStatusFilter === 'excluded'
                      ? 'bg-red-600 text-white shadow-xs'
                      : 'text-red-700 hover:bg-red-50'
                  }`}
                >
                  Excluded Sheet ({excludedRows.length})
                </button>
              )}
            </div>
          </div>
        </div>

        <div className="border border-gray-200 rounded-xl overflow-hidden">
          {effectiveRowStatusFilter === 'excluded' && (
            <div className="px-4 py-2.5 bg-red-50/70 border-b border-red-200 flex flex-wrap items-center justify-between gap-2 text-xs text-red-900">
              <span>
                <strong>Excluded Employees ({excludedRows.length}):</strong> All rows shown below (including rows deselected from Duplicates or the Master Review Table) will be exported to a separate <strong>Excluded Employees</strong> sheet with duplicate errors highlighted.
              </span>
              <button
                type="button"
                onClick={() => {
                  onKeepAllRows();
                  setRowStatusFilter('all');
                }}
                className="font-semibold text-red-800 hover:text-red-950 underline whitespace-nowrap"
              >
                Restore All to Master
              </button>
            </div>
          )}

          <ScrollableTableContainer maxHeightClass="max-h-[460px] overflow-y-auto">
            <table className="w-full text-left text-xs border-collapse">
              <thead className="bg-gray-50 sticky top-0 border-b border-gray-200 z-10">
                <tr>
                  <th className="py-2.5 px-3 font-semibold text-gray-600 w-16 text-center whitespace-nowrap">
                    Include
                  </th>
                  <th className="py-2.5 px-3 font-semibold text-gray-500 w-12 text-right">#</th>
                  <th className="py-2.5 px-3 font-semibold text-gray-600 bg-gray-100/70 border-r border-gray-200 whitespace-nowrap">
                    Source Origin &amp; Flags
                  </th>
                  {masterColumns.map((col) => (
                    <th
                      key={col.id}
                      className="py-2.5 px-3 font-semibold text-gray-800 whitespace-nowrap"
                    >
                      {col.name || <span className="text-red-500 italic">Untitled</span>}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-100">
                {pageRows.map((row, idxOnPage) => {
                  const isExcluded = excludedRecordIds.has(row.recordId);
                  const dupInfo = duplicateInfoByRecordId.get(row.recordId);
                  const isDuplicate = Boolean(dupInfo && dupInfo.labels.length > 0);
                  const rowHasSpaces = activeWhitespaceSummary.rowIds.has(row.recordId);
                  const displayRowNum =
                    rowsPerPage === 'all'
                      ? idxOnPage + 1
                      : (safePage - 1) * rowsPerPage + idxOnPage + 1;
                  return (
                    <tr
                      key={row.recordId}
                      className={
                        isExcluded
                          ? 'bg-red-50/20 hover:bg-red-50/40 text-gray-600'
                          : isDuplicate
                            ? 'bg-red-50/30 hover:bg-red-50/60'
                            : 'hover:bg-gray-50/80'
                      }
                    >
                      <td className="py-2 px-3 text-center">
                        <input
                          type="checkbox"
                          checked={!isExcluded}
                          onChange={() => onToggleExcludeRecord(row.recordId)}
                          title={
                            isExcluded
                              ? 'Excluded from Sheet 1 (saved in Excluded Employees sheet) — click to restore to Master'
                              : 'Included in Master Export — uncheck to remove from Master and move to Excluded Employees sheet'
                          }
                          className="cursor-pointer"
                        />
                      </td>
                      <td className="py-2 px-3 text-right font-mono text-gray-400 tabular-nums">
                        {displayRowNum}
                      </td>
                      <td className="py-2 px-3 bg-gray-50/50 border-r border-gray-200 whitespace-nowrap">
                        <div className="flex items-center gap-1.5 flex-wrap">
                          <span
                            className="font-medium text-gray-700"
                            title={row.fileName}
                          >
                            {row.fileName.length > 26
                              ? `${row.fileName.slice(0, 24)}…`
                              : row.fileName}
                          </span>
                          <span className="text-gray-400 font-mono tabular-nums">
                            R{row.originalRowNumber}
                          </span>
                          {isExcluded && (
                            <span className="px-1.5 py-0.5 rounded bg-gray-200 text-gray-700 text-[10px] font-semibold">
                              Excluded
                            </span>
                          )}
                          {isDuplicate &&
                            dupInfo!.labels.map((label) => (
                              <span
                                key={label}
                                className="px-1.5 py-0.5 rounded bg-red-100 text-red-800 border border-red-200 text-[10px] font-semibold"
                              >
                                {label}
                              </span>
                            ))}
                          {highlightSpaces && rowHasSpaces && !isExcluded && (
                            <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 text-[10px] font-semibold">
                              Spaces
                            </span>
                          )}
                        </div>
                      </td>
                      {masterColumns.map((col) => {
                        const val = row.valuesByMasterId[col.id] || '';
                        const isDupErrorCell = Boolean(dupInfo?.errorColIds.has(col.id));
                        const cellKey = `${row.recordId}::${col.id}`;
                        const isEdited = editedCellKeys.has(cellKey);
                        return (
                          <EditableDataCell
                            key={`${row.recordId}::${col.id}`}
                            recordId={row.recordId}
                            fileId={row.fileId}
                            originalRowNumber={row.originalRowNumber}
                            masterColId={col.id}
                            columnName={col.name}
                            value={val}
                            isEdited={isEdited}
                            originalValue={originalValueByEditedKey.get(cellKey)}
                            highlightSpaces={highlightSpaces}
                            isDupErrorCell={isDupErrorCell}
                            dupLabels={dupInfo?.labels}
                            variant="master"
                            onCommitEdit={(target, nextVal) => {
                              clearPendingCellAcrossDuplicateTables(target);
                              onEditCellValue(target, nextVal);
                              setExportSuccess(null);
                            }}
                          />
                        );
                      })}
                    </tr>
                  );
                })}
                {pageRows.length === 0 && (
                  <tr>
                    <td
                      colSpan={masterColumns.length + 3}
                      className="py-10 text-center text-sm text-gray-400"
                    >
                      No employee rows match the current filter.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </ScrollableTableContainer>

          {/* Pagination & Rows-Per-Page Footer */}
          <TablePaginationFooter
            totalItems={filteredRows.length}
            page={safePage}
            rowsPerPage={rowsPerPage}
            unitLabel={filteredRows.length === 1 ? 'row' : 'rows'}
            onPageChange={setPage}
            onRowsPerPageChange={setRowsPerPage}
          />
        </div>
      </div>

      {/* Export Action Box */}
      <div className="p-6 rounded-xl border border-blue-200 bg-blue-50/40">
        <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
          <div className="flex-1">
            <div className="flex items-center gap-2 mb-1">
              <FileSpreadsheet className="w-5 h-5 text-blue-600 shrink-0" />
              <h3 className="text-base font-bold text-gray-900">Export Standardized Excel Workbook (.xlsx)</h3>
            </div>
            <p className="text-xs text-gray-600 mb-3 leading-relaxed">
              Sheet 1 (<strong>Employees</strong>): {exportedRowCount.toLocaleString()} clean employee rows across {masterColumns.length} finalized columns.
              {excludedRecordIds.size > 0 && (
                <>
                  <span className="mx-1.5 text-gray-300">·</span>
                  Sheet 2 (<strong>Excluded Employees</strong>): {excludedRecordIds.size.toLocaleString()} excluded employee row{excludedRecordIds.size === 1 ? '' : 's'} with full row info &amp; highlighted duplicate errors.
                </>
              )}
              <span className="mx-1.5 text-gray-300">·</span>
              Sheet {excludedRecordIds.size > 0 ? '3' : '2'} (<strong>Source Traceability</strong>): Per-file mapping summary &amp; exact row-by-row source file lineage.
            </p>
            {totalPendingDupEdits > 0 && (
              <div className="mb-3 px-3 py-2 rounded-lg bg-blue-100/70 border border-blue-300 text-xs text-blue-950 flex flex-wrap items-center justify-between gap-2">
                <span>
                  You have <strong className="tabular-nums">{totalPendingDupEdits}</strong> unvalidated edit{totalPendingDupEdits === 1 ? '' : 's'} in Duplicate Employee Review tables that have not been pushed to the Master Review Table yet.
                </span>
                <button
                  type="button"
                  onClick={handleRevalidateAllGroups}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-blue-600 hover:bg-blue-700 rounded transition-colors whitespace-nowrap"
                >
                  <RefreshCw className="w-3 h-3" />
                  Re-validate Now
                </button>
              </div>
            )}
            <div className="flex items-center gap-2 max-w-md">
              <label htmlFor="export-filename" className="text-xs font-semibold text-gray-700 whitespace-nowrap">
                File name:
              </label>
              <div className="flex items-center flex-1">
                <input
                  id="export-filename"
                  type="text"
                  value={outputFileName}
                  onChange={(e) => setOutputFileName(e.target.value)}
                  className="flex-1 px-3 py-1.5 text-sm border border-gray-300 rounded-l-lg focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
                <span className="px-3 py-1.5 text-sm font-mono text-gray-600 bg-gray-100 border border-l-0 border-gray-300 rounded-r-lg">
                  .xlsx
                </span>
              </div>
            </div>
          </div>

          <button
            type="button"
            onClick={handleExportClick}
            disabled={
              headerValidation.hasErrors ||
              (exportedRowCount === 0 && excludedRecordIds.size === 0) ||
              isExporting
            }
            className="inline-flex items-center justify-center gap-2 bg-blue-600 text-white px-7 py-3 rounded-lg font-bold text-sm hover:bg-blue-700 disabled:bg-gray-300 disabled:text-gray-500 disabled:cursor-not-allowed shadow-sm transition-colors whitespace-nowrap shrink-0"
          >
            <Download className="w-4 h-4" />
            {isExporting ? 'Generating Excel...' : 'Download Excel (.xlsx)'}
          </button>
        </div>

        {headerValidation.hasErrors && (
          <div className="mt-3 text-xs text-red-700 font-medium flex items-center gap-1.5">
            <AlertTriangle className="w-4 h-4 shrink-0" />
            <span>Fix empty or duplicate output column names before exporting.</span>
          </div>
        )}

        {exportSuccess && (
          <div className="mt-4 p-3 rounded-lg bg-green-50 border border-green-200 text-xs text-green-800 flex items-center justify-between gap-3">
            <div className="flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-green-600 shrink-0" />
              <span>
                Exported <strong>{exportSuccess.downloadedName}</strong> locally with{' '}
                <strong className="tabular-nums">{exportSuccess.count.toLocaleString()}</strong> standardized employee rows
                {exportSuccess.excludedCount > 0
                  ? `, ${exportSuccess.excludedCount.toLocaleString()} excluded employee row${exportSuccess.excludedCount === 1 ? '' : 's'} (with highlighted duplicate errors), `
                  : ' + '}
                and Source Traceability sheet.
              </span>
            </div>
            <button
              type="button"
              onClick={onStartOver}
              className="font-semibold text-green-800 hover:text-green-950 underline whitespace-nowrap"
            >
              Merge New Batch
            </button>
          </div>
        )}
      </div>

      {/* Bottom Navigation */}
      <div className="mt-8 pt-6 border-t border-gray-100 flex items-center justify-between gap-4">
        <button
          type="button"
          onClick={onBack}
          className="inline-flex items-center gap-2 text-gray-700 bg-white border border-gray-300 hover:bg-gray-50 font-medium rounded-lg text-sm px-5 py-2.5 transition-colors whitespace-nowrap"
        >
          <ArrowLeft className="w-4 h-4" />
          Back to Outlier Mapping
        </button>

        <button
          type="button"
          onClick={onStartOver}
          className="text-xs font-medium text-gray-500 hover:text-gray-800 underline transition-colors whitespace-nowrap"
        >
          Start Over with New Files
        </button>
      </div>
    </div>
  );
};
