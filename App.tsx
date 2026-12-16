import React, { useState, useMemo, useCallback } from 'react';
import { Check, Info } from 'lucide-react';
import {
  IGNORE_COLUMN_TARGET,
  type AppStep,
  type CellEditOverride,
  type CellEditTarget,
  type DuplicateDetectionConfig,
  type FileAlignmentSummary,
  type FileColumnMapping,
  type FormatCluster,
  type MasterColumn,
  type MergedRowWithLineage,
  type UploadedSpreadsheet,
} from './types';
import {
  analyzeMergedOuterWhitespace,
  applyCellEditsToMergedRows,
  classifyFileAlignment,
  createLocalId,
  createMasterColumnsFromHeaders,
  createSampleSpreadsheetBatch,
  detectDefaultDuplicateConfig,
  detectDuplicateGroups,
  detectFormatClusters,
  exportMergedWorkbookXlsx,
  mergeRowsStrictly,
  parseSpreadsheetFile,
  suggestColumnMapping,
  trimOuterWhitespaceInMergedRows,
} from './utils/spreadsheetEngine';
import { BatchUploadStep } from './components/BatchUploadStep';
import { MasterFormatStep } from './components/MasterFormatStep';
import { OutlierMappingStep } from './components/OutlierMappingStep';
import { ReviewExportStep } from './components/ReviewExportStep';

const STEPS: { key: AppStep; title: string; subtitle: string }[] = [
  { key: 'upload', title: 'Upload Files', subtitle: 'Batch CSV & Excel' },
  { key: 'master_format', title: 'Master Format', subtitle: 'Target columns' },
  { key: 'map_outliers', title: 'Map Outliers', subtitle: 'Align columns' },
  { key: 'review_export', title: 'Review & Export', subtitle: 'Verify & download' },
];

const getStepIndex = (step: AppStep): number => STEPS.findIndex((s) => s.key === step);

const PageHeader: React.FC = () => (
  <header className="text-center">
    <h1 className="text-4xl font-bold text-gray-900 tracking-tight">
      Planday Employee File Merger
    </h1>
    <p className="mt-2 text-lg text-gray-500">
      Standardize, align outliers, and merge multiple employee spreadsheets locally in your browser
    </p>
  </header>
);

const Stepper: React.FC<{
  current: number;
  maxReached: number;
  onStepClick: (index: number) => void;
}> = ({ current, maxReached, onStepClick }) => (
  <nav aria-label="Progress">
    <ol role="list" className="flex items-center">
      {STEPS.map((step, index) => {
        const isCompleted = index < current;
        const isCurrent = index === current;
        const canClick = index <= maxReached && index !== current;

        return (
          <li
            key={step.key}
            className={`relative ${index !== STEPS.length - 1 ? 'flex-1' : ''}`}
          >
            <button
              type="button"
              disabled={!canClick}
              onClick={() => canClick && onStepClick(index)}
              className={`flex items-center text-left text-sm font-medium focus:outline-none ${
                canClick ? 'cursor-pointer group' : 'cursor-default'
              }`}
            >
              <span
                className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-full transition-colors tabular-nums ${
                  isCompleted
                    ? 'bg-green-600 text-white'
                    : isCurrent
                      ? 'bg-blue-600 text-white'
                      : 'bg-gray-300 text-gray-600'
                } ${canClick ? 'group-hover:opacity-85' : ''}`}
              >
                {isCompleted ? <Check className="h-5 w-5" /> : <span>{index + 1}</span>}
              </span>
              <div className="ml-4 hidden md:block">
                <span
                  className={`block text-sm font-semibold whitespace-nowrap ${
                    isCompleted
                      ? 'text-green-600'
                      : isCurrent
                        ? 'text-blue-600'
                        : 'text-gray-500'
                  }`}
                >
                  {step.title}
                </span>
                <span className="block text-xs text-gray-500 whitespace-nowrap">
                  {step.subtitle}
                </span>
              </div>
            </button>
            {index !== STEPS.length - 1 && (
              <div
                className={`absolute top-5 left-10 -ml-px mt-px h-0.5 w-full ${
                  isCompleted ? 'bg-green-600' : 'bg-gray-300'
                }`}
                aria-hidden="true"
              />
            )}
          </li>
        );
      })}
    </ol>
  </nav>
);

const AppInfoFooter: React.FC = () => (
  <footer className="py-8 text-center text-gray-400 text-xs mt-auto">
    <div className="inline-flex justify-center items-center gap-1.5 group relative">
      <span className="font-medium text-gray-500">Privacy &amp; Local Processing</span>
      <Info className="w-4 h-4 cursor-help text-gray-400 hover:text-gray-600" />
      <div className="absolute bottom-full mb-2 w-96 p-5 bg-gray-900 text-white text-left rounded-xl text-xs shadow-2xl opacity-0 invisible group-hover:opacity-100 group-hover:visible transition-all duration-200 z-50 left-1/2 -translate-x-1/2">
        <p className="leading-relaxed mb-3">
          <strong className="text-white block mb-1">100% Client-Side &amp; Private:</strong>
          All spreadsheet parsing, format detection, column mapping, duplicate checking, and Excel workbook generation run strictly in your browser&apos;s memory. No employee data or file contents are ever transmitted to any server, backend, or external API.
        </p>
        <p className="leading-relaxed text-gray-300">
          <strong className="text-white block mb-1">Strict Row-Locked Integrity:</strong>
          Every employee row is stored as an atomic record locked to its source file and row number so values can never shift between employees during merging.
        </p>
      </div>
    </div>
  </footer>
);

const App: React.FC = () => {
  const [currentStep, setCurrentStep] = useState<AppStep>('upload');
  const [maxReachedStep, setMaxReachedStep] = useState<number>(0);

  // Uploaded files state
  const [files, setFiles] = useState<UploadedSpreadsheet[]>([]);
  const [isParsing, setIsParsing] = useState(false);
  const [parseProgress, setParseProgress] = useState<{
    current: number;
    total: number;
    fileName: string;
  } | null>(null);

  // Master format & per-file mappings
  const [selectedClusterSignature, setSelectedClusterSignature] = useState<string | null>(null);
  const [masterColumns, setMasterColumns] = useState<MasterColumn[]>([]);
  const [hasCustomizedMaster, setHasCustomizedMaster] = useState(false);
  const [mappings, setMappings] = useState<Record<string, FileColumnMapping>>({});

  // Duplicate review state
  const [dupConfig, setDupConfig] = useState<DuplicateDetectionConfig>({
    checkedColumnIds: [],
    checkFullName: false,
    emailColumnId: null,
    firstNameColumnId: null,
    lastNameColumnId: null,
    fullNameColumnId: null,
  });
  const [excludedRecordIds, setExcludedRecordIds] = useState<Set<string>>(new Set());
  const [trimOuterWhitespace, setTrimOuterWhitespace] = useState<boolean>(false);
  const [cellEditsByRecordId, setCellEditsByRecordId] = useState<
    Record<string, Record<string, CellEditOverride>>
  >({});

  const validFiles = useMemo(
    () => files.filter((f) => !f.parseError && f.columns.length > 0),
    [files]
  );

  const formatClusters = useMemo(() => detectFormatClusters(files), [files]);

  // Helper to rebuild/sync mappings for all valid files against a target master column list
  const syncMappingsForFiles = useCallback(
    (
      targetFiles: UploadedSpreadsheet[],
      targetMasterCols: MasterColumn[],
      prevMappings: Record<string, FileColumnMapping>,
      preserveManual = true
    ): Record<string, FileColumnMapping> => {
      const next: Record<string, FileColumnMapping> = {};
      for (const f of targetFiles) {
        if (f.parseError || f.columns.length === 0) continue;
        next[f.id] = suggestColumnMapping(
          f,
          targetMasterCols,
          preserveManual ? prevMappings[f.id] : undefined
        );
      }
      return next;
    },
    []
  );

  // Compute alignment summaries for every valid file
  const alignments = useMemo(() => {
    const result: Record<string, FileAlignmentSummary> = {};
    for (const f of validFiles) {
      result[f.id] = classifyFileAlignment(f, masterColumns, mappings[f.id]);
    }
    return result;
  }, [validFiles, masterColumns, mappings]);

  // Compute row-locked merged employee rows (verbatim by default)
  const rawMergedRows = useMemo(() => {
    if (masterColumns.length === 0 || validFiles.length === 0) return [];
    return mergeRowsStrictly(validFiles, masterColumns, mappings, alignments);
  }, [validFiles, masterColumns, mappings, alignments]);

  // Apply inline user edits strictly verified by (recordId + fileId + originalRowNumber + masterColId)
  const {
    rows: editedMergedRows,
    appliedEditCount: editedCellCount,
    editedCellKeys,
    originalValueByEditedKey,
  } = useMemo(
    () => applyCellEditsToMergedRows(rawMergedRows, masterColumns, cellEditsByRecordId),
    [rawMergedRows, masterColumns, cellEditsByRecordId]
  );

  const rawWhitespaceSummary = useMemo(
    () => analyzeMergedOuterWhitespace(editedMergedRows, masterColumns),
    [editedMergedRows, masterColumns]
  );

  // Only trim leading/trailing spaces if the user explicitly clicked the quick-fix button
  const { rows: mergedRows, trimmedCellCount } = useMemo(() => {
    if (!trimOuterWhitespace) {
      return { rows: editedMergedRows, trimmedCellCount: 0 };
    }
    return trimOuterWhitespaceInMergedRows(editedMergedRows, masterColumns);
  }, [editedMergedRows, masterColumns, trimOuterWhitespace]);

  const duplicateGroups = useMemo(
    () => detectDuplicateGroups(mergedRows, masterColumns, dupConfig),
    [mergedRows, masterColumns, dupConfig]
  );

  // --- Step 1 Handlers ---
  const handleFilesAdded = useCallback(async (incomingFiles: File[]) => {
    setIsParsing(true);
    const parsedBatch: UploadedSpreadsheet[] = [];

    for (let i = 0; i < incomingFiles.length; i++) {
      const file = incomingFiles[i];
      setParseProgress({
        current: i + 1,
        total: incomingFiles.length,
        fileName: file.name,
      });
      // Yield briefly to keep UI responsive when dropping 30+ files
      await new Promise((resolve) => setTimeout(resolve, 0));
      const parsed = await parseSpreadsheetFile(file);
      parsedBatch.push(parsed);
    }

    setFiles((prev) => [...prev, ...parsedBatch]);
    setIsParsing(false);
    setParseProgress(null);
  }, []);

  const handleLoadSampleBatch = useCallback(async () => {
    setIsParsing(true);
    setParseProgress({ current: 1, total: 5, fileName: 'Generating sample store files...' });
    const samples = await createSampleSpreadsheetBatch();
    setFiles(samples);
    setHasCustomizedMaster(false);
    setMasterColumns([]);
    setMappings({});
    setExcludedRecordIds(new Set());
    setTrimOuterWhitespace(false);
    setCellEditsByRecordId({});
    setIsParsing(false);
    setParseProgress(null);
  }, []);

  const handleRemoveFile = useCallback((fileId: string) => {
    setFiles((prev) => prev.filter((f) => f.id !== fileId));
    setMappings((prev) => {
      const next = { ...prev };
      delete next[fileId];
      return next;
    });
    setExcludedRecordIds((prev) => {
      const next = new Set<string>();
      prev.forEach((id) => {
        if (!id.startsWith(`${fileId}_row_`)) next.add(id);
      });
      return next;
    });
    setCellEditsByRecordId((prev) => {
      let changed = false;
      const next: Record<string, Record<string, CellEditOverride>> = {};
      for (const [recId, colEdits] of Object.entries(prev) as [
        string,
        Record<string, CellEditOverride>,
      ][]) {
        if (recId.startsWith(`${fileId}_row_`)) {
          changed = true;
          continue;
        }
        next[recId] = colEdits;
      }
      return changed ? next : prev;
    });
  }, []);

  const handleClearAll = useCallback(() => {
    setFiles([]);
    setMasterColumns([]);
    setSelectedClusterSignature(null);
    setHasCustomizedMaster(false);
    setMappings({});
    setExcludedRecordIds(new Set());
    setTrimOuterWhitespace(false);
    setCellEditsByRecordId({});
    setMaxReachedStep(0);
    setCurrentStep('upload');
  }, []);

  const handleContinueFromUpload = useCallback(() => {
    const clusters = detectFormatClusters(files);
    if (clusters.length === 0) return;

    let nextMasterCols = masterColumns;
    if (!hasCustomizedMaster || masterColumns.length === 0) {
      const recommended = clusters[0];
      nextMasterCols = createMasterColumnsFromHeaders(recommended.headers);
      setMasterColumns(nextMasterCols);
      setSelectedClusterSignature(recommended.signature);
    }

    setMappings((prev) => syncMappingsForFiles(files, nextMasterCols, prev, true));
    setCurrentStep('master_format');
    setMaxReachedStep((m) => Math.max(m, 1));
  }, [files, masterColumns, hasCustomizedMaster, syncMappingsForFiles]);

  // --- Step 2 Handlers ---
  const handleSelectCluster = useCallback(
    (cluster: FormatCluster) => {
      const nextCols = createMasterColumnsFromHeaders(cluster.headers);
      setSelectedClusterSignature(cluster.signature);
      setMasterColumns(nextCols);
      setHasCustomizedMaster(true);
      setMappings(syncMappingsForFiles(files, nextCols, {}, false));
      setExcludedRecordIds(new Set());
      setCellEditsByRecordId({});
    },
    [files, syncMappingsForFiles]
  );

  const handleSelectFileAsMaster = useCallback(
    (file: UploadedSpreadsheet) => {
      const nextCols = createMasterColumnsFromHeaders(file.columns.map((c) => c.uniqueHeader));
      setSelectedClusterSignature(file.headerSignature);
      setMasterColumns(nextCols);
      setHasCustomizedMaster(true);
      setMappings(syncMappingsForFiles(files, nextCols, {}, false));
      setExcludedRecordIds(new Set());
      setCellEditsByRecordId({});
    },
    [files, syncMappingsForFiles]
  );

  const handleRenameMasterColumn = useCallback((id: string, newName: string) => {
    setMasterColumns((prev) =>
      prev.map((col) => (col.id === id ? { ...col, name: newName } : col))
    );
    setHasCustomizedMaster(true);
  }, []);

  const handleMoveMasterColumn = useCallback((id: string, direction: 'up' | 'down') => {
    setMasterColumns((prev) => {
      const idx = prev.findIndex((c) => c.id === id);
      if (idx === -1) return prev;
      const targetIdx = direction === 'up' ? idx - 1 : idx + 1;
      if (targetIdx < 0 || targetIdx >= prev.length) return prev;
      const copy = [...prev];
      const [moved] = copy.splice(idx, 1);
      copy.splice(targetIdx, 0, moved);
      return copy;
    });
    setHasCustomizedMaster(true);
  }, []);

  const handleRemoveMasterColumn = useCallback((id: string) => {
    setMasterColumns((prev) => {
      const next = prev.filter((c) => c.id !== id);
      setMappings((prevMap) => {
        const updated: Record<string, FileColumnMapping> = {};
        for (const [fileId, m] of Object.entries(prevMap) as [string, FileColumnMapping][]) {
          const nextColMap: Record<number, string> = {};
          const nextKinds = { ...m.matchKinds };
          for (const [colIdxStr, targetId] of Object.entries(m.colIndexToMasterId) as [string, string][]) {
            const colIdx = Number(colIdxStr);
            if (targetId === id) {
              nextColMap[colIdx] = IGNORE_COLUMN_TARGET;
              nextKinds[colIdx] = 'unmapped';
            } else {
              nextColMap[colIdx] = targetId;
            }
          }
          const nextDefaults = { ...m.missingColumnDefaults };
          delete nextDefaults[id];
          updated[fileId] = {
            ...m,
            colIndexToMasterId: nextColMap,
            matchKinds: nextKinds,
            missingColumnDefaults: nextDefaults,
          };
        }
        return updated;
      });
      return next;
    });
    setCellEditsByRecordId((prev) => {
      let changed = false;
      const next: Record<string, Record<string, CellEditOverride>> = {};
      for (const [recId, colEdits] of Object.entries(prev) as [
        string,
        Record<string, CellEditOverride>,
      ][]) {
        if (id in colEdits) {
          changed = true;
          const remaining = { ...colEdits };
          delete remaining[id];
          if (Object.keys(remaining).length > 0) {
            next[recId] = remaining;
          }
        } else {
          next[recId] = colEdits;
        }
      }
      return changed ? next : prev;
    });
    setHasCustomizedMaster(true);
  }, []);

  const handleAddMasterColumn = useCallback(
    (name: string) => {
      const newCol: MasterColumn = { id: createLocalId('mc'), name: name.trim() };
      setMasterColumns((prev) => {
        const nextCols = [...prev, newCol];
        setMappings((prevMap) => syncMappingsForFiles(files, nextCols, prevMap, true));
        return nextCols;
      });
      setHasCustomizedMaster(true);
    },
    [files, syncMappingsForFiles]
  );

  const handleResetToSelectedCluster = useCallback(() => {
    const cluster =
      formatClusters.find((c) => c.signature === selectedClusterSignature) || formatClusters[0];
    if (!cluster) return;
    handleSelectCluster(cluster);
  }, [formatClusters, selectedClusterSignature, handleSelectCluster]);

  const handleContinueFromMasterFormat = useCallback(() => {
    setMappings((prev) => syncMappingsForFiles(files, masterColumns, prev, true));
    setCurrentStep('map_outliers');
    setMaxReachedStep((m) => Math.max(m, 2));
  }, [files, masterColumns, syncMappingsForFiles]);

  // --- Step 3 Handlers ---
  const handleUpdateFileMapping = useCallback(
    (fileId: string, sourceColIndex: number, targetMasterId: string) => {
      setMappings((prev) => {
        const existing = prev[fileId];
        if (!existing) return prev;
        return {
          ...prev,
          [fileId]: {
            ...existing,
            colIndexToMasterId: {
              ...existing.colIndexToMasterId,
              [sourceColIndex]: targetMasterId,
            },
            matchKinds: {
              ...existing.matchKinds,
              [sourceColIndex]: 'manual',
            },
          },
        };
      });
    },
    []
  );

  const handleUpdateGroupMapping = useCallback(
    (fileIds: string[], colPosition: number, targetMasterId: string) => {
      const fileMap = new Map<string, UploadedSpreadsheet>(files.map((f) => [f.id, f]));
      setMappings((prev) => {
        const next = { ...prev };
        for (const fId of fileIds) {
          const f = fileMap.get(fId);
          const existing = next[fId];
          if (!f || !existing) continue;
          const col = f.columns[colPosition];
          if (!col) continue;
          next[fId] = {
            ...existing,
            colIndexToMasterId: {
              ...existing.colIndexToMasterId,
              [col.index]: targetMasterId,
            },
            matchKinds: {
              ...existing.matchKinds,
              [col.index]: 'manual',
            },
          };
        }
        return next;
      });
    },
    [files]
  );

  const handleUpdateMissingDefault = useCallback(
    (fileIds: string[], masterColId: string, defaultValue: string) => {
      setMappings((prev) => {
        const next = { ...prev };
        for (const fId of fileIds) {
          const existing = next[fId];
          if (!existing) continue;
          next[fId] = {
            ...existing,
            missingColumnDefaults: {
              ...existing.missingColumnDefaults,
              [masterColId]: defaultValue,
            },
          };
        }
        return next;
      });
    },
    []
  );

  const handlePromoteColumnToMaster = useCallback(
    (fileIds: string[], colPosition: number, sourceColIndex: number, suggestedName: string) => {
      const cleanName = suggestedName.trim() || 'Extra Column';
      const newMaster: MasterColumn = { id: createLocalId('mc'), name: cleanName };
      const nextMasterCols = [...masterColumns, newMaster];
      const fileMap = new Map<string, UploadedSpreadsheet>(files.map((f) => [f.id, f]));
      const affectedSet = new Set(fileIds);

      setMasterColumns(nextMasterCols);
      setHasCustomizedMaster(true);

      setMappings((prev) => {
        const synced = syncMappingsForFiles(files, nextMasterCols, prev, true);
        for (const fId of affectedSet) {
          const f = fileMap.get(fId);
          const existing = synced[fId];
          if (!f || !existing) continue;
          const col = f.columns[colPosition] || f.columns.find((c) => c.index === sourceColIndex);
          if (!col) continue;
          synced[fId] = {
            ...existing,
            colIndexToMasterId: {
              ...existing.colIndexToMasterId,
              [col.index]: newMaster.id,
            },
            matchKinds: {
              ...existing.matchKinds,
              [col.index]: 'manual',
            },
          };
        }
        return synced;
      });
    },
    [files, masterColumns, syncMappingsForFiles]
  );

  const handleAutoRematchAll = useCallback(() => {
    setMappings(syncMappingsForFiles(files, masterColumns, {}, false));
  }, [files, masterColumns, syncMappingsForFiles]);

  const handleContinueToReview = useCallback(() => {
    setDupConfig((prev) => {
      const validIds = new Set(masterColumns.map((m) => m.id));
      const keptCheckedIds = prev.checkedColumnIds.filter((id) => validIds.has(id));
      const defaults = detectDefaultDuplicateConfig(masterColumns);
      if (keptCheckedIds.length > 0 || prev.checkFullName) {
        return {
          ...defaults,
          checkedColumnIds: keptCheckedIds,
          checkFullName: prev.checkFullName,
        };
      }
      return defaults;
    });
    setCurrentStep('review_export');
    setMaxReachedStep((m) => Math.max(m, 3));
  }, [masterColumns]);

  // --- Step 4 Handlers ---
  const handleToggleExcludeRecord = useCallback((recordId: string) => {
    setExcludedRecordIds((prev) => {
      const next = new Set(prev);
      if (next.has(recordId)) next.delete(recordId);
      else next.add(recordId);
      return next;
    });
  }, []);

  const handleSetExcludeRecords = useCallback((recordIds: string[], exclude: boolean) => {
    setExcludedRecordIds((prev) => {
      const next = new Set(prev);
      for (const id of recordIds) {
        if (exclude) next.add(id);
        else next.delete(id);
      }
      return next;
    });
  }, []);

  const handleExcludeExtraDuplicates = useCallback(() => {
    setExcludedRecordIds((prev) => {
      const next = new Set(prev);
      for (const group of duplicateGroups) {
        // Keep the first occurrence (index 0), mark subsequent copies excluded
        for (let i = 1; i < group.records.length; i++) {
          next.add(group.records[i].recordId);
        }
      }
      return next;
    });
  }, [duplicateGroups]);

  const handleKeepAllRows = useCallback(() => {
    setExcludedRecordIds(new Set());
  }, []);

  // Strictly verified row-locked inline cell edit handler
  const handleEditCellValue = useCallback(
    (target: CellEditTarget, nextValue: string) => {
      // Defensive identity lock: verify the exact target row & column exist before recording any edit
      const baseRow = rawMergedRows.find(
        (r) =>
          r.recordId === target.recordId &&
          r.fileId === target.fileId &&
          r.originalRowNumber === target.originalRowNumber
      );
      if (!baseRow) return;
      if (!masterColumns.some((c) => c.id === target.masterColId)) return;

      const originalDisplay = baseRow.valuesByMasterId[target.masterColId] ?? '';

      setCellEditsByRecordId((prev) => {
        const existingRecordEdits = prev[target.recordId];

        // If edited back to the exact original value, remove override to restore untouched RawCellValue
        if (nextValue === originalDisplay) {
          if (!existingRecordEdits || !(target.masterColId in existingRecordEdits)) {
            return prev;
          }
          const nextRecordEdits = { ...existingRecordEdits };
          delete nextRecordEdits[target.masterColId];
          const nextAll = { ...prev };
          if (Object.keys(nextRecordEdits).length === 0) {
            delete nextAll[target.recordId];
          } else {
            nextAll[target.recordId] = nextRecordEdits;
          }
          return nextAll;
        }

        const override: CellEditOverride = Object.freeze({
          recordId: baseRow.recordId,
          fileId: baseRow.fileId,
          originalRowNumber: baseRow.originalRowNumber,
          masterColId: target.masterColId,
          value: nextValue,
        });

        return {
          ...prev,
          [baseRow.recordId]: {
            ...(existingRecordEdits || {}),
            [target.masterColId]: override,
          },
        };
      });
    },
    [rawMergedRows, masterColumns]
  );

  // Strictly verified atomic batch cell edit handler (used by Duplicate table "Re-validate")
  const handleCommitBatchCellEdits = useCallback(
    (edits: CellEditOverride[]) => {
      if (edits.length === 0) return;

      const baseRowById = new Map<string, MergedRowWithLineage>(
        rawMergedRows.map((r) => [r.recordId, r])
      );
      const validColIds = new Set(masterColumns.map((c) => c.id));

      setCellEditsByRecordId((prev) => {
        let changed = false;
        const nextAll: Record<string, Record<string, CellEditOverride>> = { ...prev };

        for (const edit of edits) {
          const baseRow = baseRowById.get(edit.recordId);
          // Strict 4-part row-identity lock: refuse any edit whose file/row/column doesn't match
          if (
            !baseRow ||
            baseRow.fileId !== edit.fileId ||
            baseRow.originalRowNumber !== edit.originalRowNumber ||
            !validColIds.has(edit.masterColId)
          ) {
            continue;
          }

          const originalDisplay = baseRow.valuesByMasterId[edit.masterColId] ?? '';
          const existingRecordEdits = nextAll[baseRow.recordId];

          if (edit.value === originalDisplay) {
            if (existingRecordEdits && edit.masterColId in existingRecordEdits) {
              changed = true;
              const nextRecordEdits = { ...existingRecordEdits };
              delete nextRecordEdits[edit.masterColId];
              if (Object.keys(nextRecordEdits).length === 0) {
                delete nextAll[baseRow.recordId];
              } else {
                nextAll[baseRow.recordId] = nextRecordEdits;
              }
            }
            continue;
          }

          changed = true;
          const frozenOverride: CellEditOverride = Object.freeze({
            recordId: baseRow.recordId,
            fileId: baseRow.fileId,
            originalRowNumber: baseRow.originalRowNumber,
            masterColId: edit.masterColId,
            value: edit.value,
          });
          nextAll[baseRow.recordId] = {
            ...(existingRecordEdits || {}),
            [edit.masterColId]: frozenOverride,
          };
        }

        return changed ? nextAll : prev;
      });
    },
    [rawMergedRows, masterColumns]
  );

  const handleRevertAllCellEdits = useCallback(() => {
    setCellEditsByRecordId({});
  }, []);

  const handleExportXlsx = useCallback(
    async (outputFileName: string) => {
      return exportMergedWorkbookXlsx({
        mergedRows,
        excludedRecordIds,
        duplicateGroups,
        files,
        masterColumns,
        mappings,
        alignments,
        dupConfig,
        outputFileName,
        trimmedWhitespaceInfo: {
          applied: trimOuterWhitespace && trimmedCellCount > 0,
          cellCount: trimmedCellCount,
        },
      });
    },
    [
      mergedRows,
      excludedRecordIds,
      duplicateGroups,
      files,
      masterColumns,
      mappings,
      alignments,
      dupConfig,
      trimOuterWhitespace,
      trimmedCellCount,
    ]
  );

  const handleStepClick = useCallback(
    (index: number) => {
      const targetStep = STEPS[index]?.key;
      if (!targetStep) return;
      if (targetStep === 'review_export') {
        const hasCollisions = (Object.values(alignments) as FileAlignmentSummary[]).some(
          (a) => a.duplicateMasterTargetIds.length > 0
        );
        if (hasCollisions) return;
        setDupConfig((prev) => {
          const validIds = new Set(masterColumns.map((m) => m.id));
          const keptCheckedIds = prev.checkedColumnIds.filter((id) => validIds.has(id));
          const defaults = detectDefaultDuplicateConfig(masterColumns);
          if (keptCheckedIds.length > 0 || prev.checkFullName) {
            return {
              ...defaults,
              checkedColumnIds: keptCheckedIds,
              checkFullName: prev.checkFullName,
            };
          }
          return defaults;
        });
      }
      setCurrentStep(targetStep);
    },
    [alignments, masterColumns]
  );

  return (
    <div className="min-h-screen font-sans flex flex-col bg-gray-50 text-gray-800">
      <div className="w-full max-w-[1600px] mx-auto px-4 sm:px-6 lg:px-8 py-8 flex-grow flex flex-col">
        <PageHeader />

        <div className="my-10 max-w-6xl mx-auto w-full">
          <Stepper
            current={getStepIndex(currentStep)}
            maxReached={maxReachedStep}
            onStepClick={handleStepClick}
          />
        </div>

        <main className="w-full mx-auto flex-grow">
          {currentStep === 'upload' && (
            <BatchUploadStep
              files={files}
              isParsing={isParsing}
              parseProgress={parseProgress}
              onFilesAdded={handleFilesAdded}
              onRemoveFile={handleRemoveFile}
              onClearAll={handleClearAll}
              onLoadSampleBatch={handleLoadSampleBatch}
              onContinue={handleContinueFromUpload}
            />
          )}

          {currentStep === 'master_format' && (
            <MasterFormatStep
              files={files}
              formatClusters={formatClusters}
              selectedClusterSignature={selectedClusterSignature}
              masterColumns={masterColumns}
              onSelectCluster={handleSelectCluster}
              onSelectFileAsMaster={handleSelectFileAsMaster}
              onRenameColumn={handleRenameMasterColumn}
              onMoveColumn={handleMoveMasterColumn}
              onRemoveColumn={handleRemoveMasterColumn}
              onAddColumn={handleAddMasterColumn}
              onResetToSelectedCluster={handleResetToSelectedCluster}
              onBack={() => setCurrentStep('upload')}
              onContinue={handleContinueFromMasterFormat}
            />
          )}

          {currentStep === 'map_outliers' && (
            <OutlierMappingStep
              files={files}
              masterColumns={masterColumns}
              mappings={mappings}
              alignments={alignments}
              onUpdateFileMapping={handleUpdateFileMapping}
              onUpdateGroupMapping={handleUpdateGroupMapping}
              onUpdateMissingDefault={handleUpdateMissingDefault}
              onPromoteColumnToMaster={handlePromoteColumnToMaster}
              onAutoRematchAll={handleAutoRematchAll}
              onBack={() => setCurrentStep('master_format')}
              onContinue={handleContinueToReview}
            />
          )}

          {currentStep === 'review_export' && (
            <ReviewExportStep
              files={files}
              masterColumns={masterColumns}
              mappings={mappings}
              alignments={alignments}
              mergedRows={mergedRows}
              dupConfig={dupConfig}
              duplicateGroups={duplicateGroups}
              excludedRecordIds={excludedRecordIds}
              trimOuterWhitespace={trimOuterWhitespace}
              originalWhitespaceCellCount={rawWhitespaceSummary.cellCount}
              trimmedCellCount={trimmedCellCount}
              editedCellCount={editedCellCount}
              editedCellKeys={editedCellKeys}
              originalValueByEditedKey={originalValueByEditedKey}
              onEditCellValue={handleEditCellValue}
              onCommitBatchCellEdits={handleCommitBatchCellEdits}
              onRevertAllCellEdits={handleRevertAllCellEdits}
              onToggleTrimOuterWhitespace={setTrimOuterWhitespace}
              onUpdateDupConfig={setDupConfig}
              onToggleExcludeRecord={handleToggleExcludeRecord}
              onSetExcludeRecords={handleSetExcludeRecords}
              onExcludeExtraDuplicates={handleExcludeExtraDuplicates}
              onKeepAllRows={handleKeepAllRows}
              onRenameMasterColumn={handleRenameMasterColumn}
              onExportXlsx={handleExportXlsx}
              onBack={() => setCurrentStep('map_outliers')}
              onStartOver={handleClearAll}
            />
          )}
        </main>
      </div>

      <AppInfoFooter />
    </div>
  );
};

export default App;