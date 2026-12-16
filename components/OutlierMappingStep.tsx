import React, { useState, useMemo, useEffect } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  AlertTriangle,
  CheckCircle2,
  FileSpreadsheet,
  Filter,
  Layers,
  Plus,
  RefreshCw,
  SlidersHorizontal,
} from 'lucide-react';
import {
  IGNORE_COLUMN_TARGET,
  type FileAlignmentSummary,
  type FileColumnMapping,
  type MasterColumn,
  type UploadedSpreadsheet,
} from '../types';
import { buildOutlierSchemaGroups } from '../utils/spreadsheetEngine';
import { ScrollableTableContainer } from './ScrollableTableContainer';
import { SearchableColumnSelect } from './SearchableColumnSelect';

type MappingStatusFilter =
  | 'all'
  | 'unmapped'
  | 'auto'
  | 'manual'
  | 'exact'
  | 'ignored'
  | 'collision';

interface OutlierMappingStepProps {
  files: UploadedSpreadsheet[];
  masterColumns: MasterColumn[];
  mappings: Record<string, FileColumnMapping>;
  alignments: Record<string, FileAlignmentSummary>;
  onUpdateFileMapping: (fileId: string, sourceColIndex: number, targetMasterId: string) => void;
  onUpdateGroupMapping: (fileIds: string[], colPosition: number, targetMasterId: string) => void;
  onUpdateMissingDefault: (fileIds: string[], masterColId: string, defaultValue: string) => void;
  onPromoteColumnToMaster: (
    fileIds: string[],
    colPosition: number,
    sourceColIndex: number,
    suggestedName: string
  ) => void;
  onAutoRematchAll: () => void;
  onBack: () => void;
  onContinue: () => void;
}

export const OutlierMappingStep: React.FC<OutlierMappingStepProps> = ({
  files,
  masterColumns,
  mappings,
  alignments,
  onUpdateFileMapping,
  onUpdateGroupMapping,
  onUpdateMissingDefault,
  onPromoteColumnToMaster,
  onAutoRematchAll,
  onBack,
  onContinue,
}) => {
  const validFiles = useMemo(
    () => files.filter((f) => !f.parseError && f.columns.length > 0),
    [files]
  );

  const { outlierFiles, matchedFiles, totalCollisionFiles } = useMemo(() => {
    const outliers: UploadedSpreadsheet[] = [];
    const matched: UploadedSpreadsheet[] = [];
    let collisions = 0;

    for (const f of validFiles) {
      const summary = alignments[f.id];
      if ((summary?.duplicateMasterTargetIds.length || 0) > 0) {
        collisions += 1;
      }
      if (summary?.status === 'exact_match' || summary?.status === 'reordered_match') {
        matched.push(f);
      } else {
        outliers.push(f);
      }
    }

    return { outlierFiles: outliers, matchedFiles: matched, totalCollisionFiles: collisions };
  }, [validFiles, alignments]);

  const outlierGroups = useMemo(
    () => buildOutlierSchemaGroups(outlierFiles, masterColumns, mappings, alignments),
    [outlierFiles, masterColumns, mappings, alignments]
  );

  const [activeTab, setActiveTab] = useState<'outliers' | 'matched'>(
    outlierFiles.length > 0 ? 'outliers' : 'matched'
  );
  const [viewMode, setViewMode] = useState<'grouped' | 'individual'>('grouped');
  const [selectedGroupSig, setSelectedGroupSig] = useState<string | null>(
    outlierGroups[0]?.signature ?? null
  );
  const [selectedFileId, setSelectedFileId] = useState<string | null>(
    outlierFiles[0]?.id ?? validFiles[0]?.id ?? null
  );
  const [statusFilter, setStatusFilter] = useState<MappingStatusFilter>('all');

  // Keep selection valid if groups/files change
  useEffect(() => {
    if (outlierGroups.length > 0 && !outlierGroups.some((g) => g.signature === selectedGroupSig)) {
      setSelectedGroupSig(outlierGroups[0].signature);
    }
  }, [outlierGroups, selectedGroupSig]);

  useEffect(() => {
    if (validFiles.length > 0 && !validFiles.some((f) => f.id === selectedFileId)) {
      setSelectedFileId(outlierFiles[0]?.id ?? validFiles[0].id);
    }
  }, [validFiles, outlierFiles, selectedFileId]);

  const activeGroup = useMemo(
    () => outlierGroups.find((g) => g.signature === selectedGroupSig) || outlierGroups[0] || null,
    [outlierGroups, selectedGroupSig]
  );

  const activeIndividualFile = useMemo(
    () => validFiles.find((f) => f.id === selectedFileId) || outlierFiles[0] || validFiles[0] || null,
    [validFiles, outlierFiles, selectedFileId]
  );

  // Determine which file/group is currently rendered in the mapping editor
  const editorContext = useMemo(() => {
    if (viewMode === 'grouped' && activeGroup) {
      return {
        isGroup: true,
        representativeFile: activeGroup.representativeFile,
        affectedFiles: activeGroup.files,
        affectedFileIds: activeGroup.files.map((f) => f.id),
        hasDivergence: activeGroup.hasIndividualDivergence,
      };
    }
    if (activeIndividualFile) {
      return {
        isGroup: false,
        representativeFile: activeIndividualFile,
        affectedFiles: [activeIndividualFile],
        affectedFileIds: [activeIndividualFile.id],
        hasDivergence: false,
      };
    }
    return null;
  }, [viewMode, activeGroup, activeIndividualFile]);

  const masterNameById = useMemo(
    () => new Map(masterColumns.map((m) => [m.id, m.name])),
    [masterColumns]
  );

  const renderMappingEditor = () => {
    if (!editorContext) {
      return (
        <div className="p-10 text-center text-sm text-gray-500 border border-gray-200 rounded-xl bg-gray-50/50">
          Select a file or outlier format group on the left to review its column mappings.
        </div>
      );
    }

    const repFile = editorContext.representativeFile;
    const repMapping = mappings[repFile.id];
    const repAlignment = alignments[repFile.id];

    // Check which master IDs are currently targeted (and detect duplicates)
    const targetCounts = new Map<string, number>();
    if (repMapping) {
      for (const col of repFile.columns) {
        const t = repMapping.colIndexToMasterId[col.index];
        if (t && t !== IGNORE_COLUMN_TARGET) {
          targetCounts.set(t, (targetCounts.get(t) || 0) + 1);
        }
      }
    }

    const duplicateTargets = Array.from(targetCounts.entries())
      .filter(([, count]) => count > 1)
      .map(([id]) => id);
    const usedTargetSet = new Set<string>(targetCounts.keys());

    const missingMasters = masterColumns.filter((m) => !targetCounts.has(m.id));
    const totalGroupRows = editorContext.affectedFiles.reduce((s, f) => s + f.rows.length, 0);

    // Pre-classify every source column while keeping its original colPos intact
    const classifiedColumns = repFile.columns.map((col, colPos) => {
      const targetId = repMapping?.colIndexToMasterId[col.index] ?? IGNORE_COLUMN_TARGET;
      const matchKind = repMapping?.matchKinds[col.index] ?? 'unmapped';
      const isCollision =
        targetId !== IGNORE_COLUMN_TARGET && duplicateTargets.includes(targetId);
      const isIgnored = targetId === IGNORE_COLUMN_TARGET;
      const isUnmapped = isIgnored && matchKind !== 'manual';

      let rowStatus: Exclude<MappingStatusFilter, 'all'>;
      if (isCollision) rowStatus = 'collision';
      else if (isUnmapped) rowStatus = 'unmapped';
      else if (isIgnored) rowStatus = 'ignored';
      else if (matchKind === 'exact') rowStatus = 'exact';
      else if (matchKind === 'auto') rowStatus = 'auto';
      else rowStatus = 'manual';

      return { col, colPos, targetId, matchKind, isCollision, isIgnored, isUnmapped, rowStatus };
    });

    const statusCounts: Record<Exclude<MappingStatusFilter, 'all'>, number> = {
      unmapped: 0,
      auto: 0,
      manual: 0,
      exact: 0,
      ignored: 0,
      collision: 0,
    };
    for (const item of classifiedColumns) {
      statusCounts[item.rowStatus] += 1;
    }

    const visibleColumns =
      statusFilter === 'all'
        ? classifiedColumns
        : classifiedColumns.filter((item) => item.rowStatus === statusFilter);

    const filterOptions: {
      key: MappingStatusFilter;
      label: string;
      count: number;
      activeClass: string;
      inactiveClass: string;
      show?: boolean;
    }[] = [
      {
        key: 'all',
        label: 'All',
        count: classifiedColumns.length,
        activeClass: 'bg-gray-900 text-white border-gray-900',
        inactiveClass: 'bg-white text-gray-700 border-gray-200 hover:bg-gray-50',
      },
      {
        key: 'unmapped',
        label: 'Unmapped',
        count: statusCounts.unmapped,
        activeClass: 'bg-red-600 text-white border-red-600',
        inactiveClass:
          statusCounts.unmapped > 0
            ? 'bg-red-50/60 text-red-700 border-red-200 hover:bg-red-50'
            : 'bg-white text-gray-500 border-gray-200 hover:bg-gray-50',
      },
      {
        key: 'auto',
        label: 'Auto-matched',
        count: statusCounts.auto,
        activeClass: 'bg-yellow-700 text-white border-yellow-700',
        inactiveClass:
          statusCounts.auto > 0
            ? 'bg-yellow-50 text-yellow-800 border-yellow-300 hover:bg-yellow-100/70'
            : 'bg-white text-gray-500 border-gray-200 hover:bg-gray-50',
      },
      {
        key: 'manual',
        label: 'Manual',
        count: statusCounts.manual,
        activeClass: 'bg-blue-600 text-white border-blue-600',
        inactiveClass:
          statusCounts.manual > 0
            ? 'bg-blue-50/70 text-blue-700 border-blue-200 hover:bg-blue-50'
            : 'bg-white text-gray-500 border-gray-200 hover:bg-gray-50',
      },
      {
        key: 'exact',
        label: 'Exact match',
        count: statusCounts.exact,
        activeClass: 'bg-green-700 text-white border-green-700',
        inactiveClass:
          statusCounts.exact > 0
            ? 'bg-green-50/70 text-green-800 border-green-200 hover:bg-green-50'
            : 'bg-white text-gray-500 border-gray-200 hover:bg-gray-50',
      },
      {
        key: 'ignored',
        label: 'Ignored',
        count: statusCounts.ignored,
        activeClass: 'bg-gray-700 text-white border-gray-700',
        inactiveClass: 'bg-white text-gray-600 border-gray-200 hover:bg-gray-50',
      },
      {
        key: 'collision',
        label: 'Collision',
        count: statusCounts.collision,
        activeClass: 'bg-red-700 text-white border-red-700',
        inactiveClass: 'bg-red-50 text-red-700 border-red-300 hover:bg-red-100',
        show: statusCounts.collision > 0 || statusFilter === 'collision',
      },
    ];

    return (
      <div className="border border-gray-200 rounded-xl overflow-hidden bg-white">
        {/* Editor Header */}
        <div className="px-5 py-4 bg-gray-50 border-b border-gray-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="min-w-0">
            <h3 className="text-base font-bold text-gray-900 truncate">
              {editorContext.isGroup && editorContext.affectedFiles.length > 1
                ? `Shared Outlier Format (${editorContext.affectedFiles.length} files)`
                : repFile.fileName}
            </h3>
            <p className="text-xs text-gray-500 mt-0.5 tabular-nums">
              {totalGroupRows.toLocaleString()} employee rows
              <span className="mx-1.5 text-gray-300">·</span>
              {repFile.columns.length} source columns
              {editorContext.isGroup && editorContext.affectedFiles.length > 1 && (
                <>
                  <span className="mx-1.5 text-gray-300">·</span>
                  Changes apply to all {editorContext.affectedFiles.length} files in this group
                </>
              )}
            </p>
            {editorContext.isGroup && editorContext.affectedFiles.length > 1 && (
              <p
                className="text-xs text-gray-500 mt-1 truncate"
                title={editorContext.affectedFiles.map((f) => f.fileName).join(', ')}
              >
                Files: {editorContext.affectedFiles.map((f) => f.fileName).join(', ')}
              </p>
            )}
          </div>

          {editorContext.isGroup && editorContext.affectedFiles.length > 1 && (
            <button
              type="button"
              onClick={() => {
                setSelectedFileId(repFile.id);
                setViewMode('individual');
              }}
              className="text-xs font-medium text-blue-600 hover:text-blue-800 underline whitespace-nowrap shrink-0"
            >
              Edit files individually
            </button>
          )}
        </div>

        {/* Status Filter Bar */}
        <div className="px-5 py-2.5 bg-white border-b border-gray-200 flex flex-wrap items-center gap-2">
          <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-gray-500 mr-1">
            <Filter className="w-3.5 h-3.5" />
            Filter status:
          </span>
          {filterOptions
            .filter((opt) => opt.show !== false)
            .map((opt) => {
              const isActive = statusFilter === opt.key;
              return (
                <button
                  key={opt.key}
                  type="button"
                  onClick={() => setStatusFilter(opt.key)}
                  className={`px-2.5 py-1 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap tabular-nums ${
                    isActive ? opt.activeClass : opt.inactiveClass
                  }`}
                >
                  {opt.label} ({opt.count})
                </button>
              );
            })}
        </div>

        {/* Divergence Warning when group members have individual overrides */}
        {editorContext.hasDivergence && (
          <div className="px-5 py-2.5 bg-amber-50 border-b border-amber-200 text-xs text-amber-800 flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
            <span>
              One or more files in this group were customized individually. Changing a dropdown below will sync that column across all {editorContext.affectedFiles.length} files.
            </span>
          </div>
        )}

        {/* Duplicate Target Collision Alert */}
        {duplicateTargets.length > 0 && (
          <div className="px-5 py-3 bg-red-50 border-b border-red-200 text-xs text-red-800 flex items-start gap-2">
            <AlertTriangle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
            <div>
              <strong>Duplicate target column detected:</strong>{' '}
              {duplicateTargets.map((id) => `"${masterNameById.get(id) || id}"`).join(', ')}. Each master column can only receive data from one source column per file.
            </div>
          </div>
        )}

        {/* Source Columns Mapping Table */}
        <ScrollableTableContainer>
          <table className="w-full min-w-[820px] text-left text-sm">
            <thead className="bg-gray-50/70 border-b border-gray-200">
              <tr>
                <th className="py-2.5 px-4 font-semibold text-gray-700 min-w-[200px]">Source Column</th>
                <th className="py-2.5 px-4 font-semibold text-gray-700 min-w-[240px]">Sample Values</th>
                <th className="py-2.5 px-4 font-semibold text-gray-700 min-w-[290px]">
                  Target Master Column
                </th>
                <th className="py-2.5 px-4 font-semibold text-gray-700 min-w-[140px]">Match</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-gray-100">
              {visibleColumns.length === 0 ? (
                <tr>
                  <td colSpan={4} className="py-10 px-4 text-center text-sm text-gray-500">
                    <p>No columns in this file match the selected status filter.</p>
                    <button
                      type="button"
                      onClick={() => setStatusFilter('all')}
                      className="mt-2 text-xs font-semibold text-blue-600 hover:text-blue-800 underline"
                    >
                      Show all {classifiedColumns.length} columns
                    </button>
                  </td>
                </tr>
              ) : (
                visibleColumns.map(
                  ({
                    col,
                    colPos,
                    targetId,
                    matchKind,
                    isCollision,
                    isIgnored,
                    isUnmapped,
                  }) => {
                    const selectClass = isCollision
                      ? 'border-red-400 bg-red-50 text-red-900 focus:ring-red-400'
                      : isUnmapped
                        ? 'border-red-300 bg-red-50/60 text-red-900 focus:ring-red-400'
                        : isIgnored
                          ? 'border-gray-300 bg-gray-50 text-gray-600 focus:ring-blue-500'
                          : matchKind === 'exact'
                            ? 'border-green-300 bg-green-50/50 text-gray-900 focus:ring-green-500'
                            : matchKind === 'auto'
                              ? 'border-yellow-500 bg-yellow-50/80 text-yellow-950 focus:ring-yellow-500'
                              : 'border-blue-400 bg-blue-50/60 text-gray-900 focus:ring-blue-500';

                    return (
                      <tr
                        key={`${repFile.id}_${col.index}`}
                        className="hover:bg-gray-50/60 transition-colors"
                      >
                        <td className="py-3 px-4 align-middle">
                          <p className="font-semibold text-gray-900">{col.uniqueHeader}</p>
                          <p className="text-xs text-gray-400 tabular-nums">
                            {col.nonEmptyCount.toLocaleString()} populated row
                            {col.nonEmptyCount === 1 ? '' : 's'}
                          </p>
                        </td>
                        <td className="py-3 px-4 align-middle">
                          {col.sampleValues.length > 0 ? (
                            <p
                              className="text-xs font-mono text-gray-600 max-w-[340px] truncate"
                              title={col.sampleValues.join(' | ')}
                            >
                              {col.sampleValues.join(', ')}
                            </p>
                          ) : (
                            <span className="text-xs text-gray-400 italic">Empty column</span>
                          )}
                        </td>
                        <td className="py-3 px-4 align-middle">
                          <SearchableColumnSelect
                            value={targetId}
                            masterColumns={masterColumns}
                            usedTargetIds={usedTargetSet}
                            triggerClassName={selectClass}
                            onChange={(nextVal) => {
                              if (editorContext.isGroup) {
                                onUpdateGroupMapping(
                                  editorContext.affectedFileIds,
                                  colPos,
                                  nextVal
                                );
                              } else {
                                onUpdateFileMapping(repFile.id, col.index, nextVal);
                              }
                            }}
                          />
                        </td>
                        <td className="py-3 px-4 align-middle text-xs whitespace-nowrap">
                          {isCollision ? (
                            <span className="text-red-600 font-semibold">Collision</span>
                          ) : isIgnored ? (
                            <div className="flex flex-col items-start gap-1">
                              <span
                                className={
                                  isUnmapped
                                    ? 'text-red-600 font-semibold'
                                    : 'text-gray-500 font-medium'
                                }
                              >
                                {isUnmapped ? 'Unmapped' : 'Ignored'}
                              </span>
                              <button
                                type="button"
                                onClick={() =>
                                  onPromoteColumnToMaster(
                                    editorContext.affectedFileIds,
                                    colPos,
                                    col.index,
                                    col.rawHeader
                                  )
                                }
                                className="inline-flex items-center gap-1 text-[11px] font-semibold text-blue-600 hover:text-blue-800 whitespace-nowrap"
                              >
                                <Plus className="w-3 h-3" />
                                Add to Master
                              </button>
                            </div>
                          ) : matchKind === 'exact' ? (
                            <span className="text-green-700 font-semibold">Exact match</span>
                          ) : matchKind === 'auto' ? (
                            <span className="text-yellow-700 font-semibold">Auto-matched</span>
                          ) : (
                            <span className="text-blue-700 font-semibold">Mapped manually</span>
                          )}
                        </td>
                      </tr>
                    );
                  }
                )
              )}
            </tbody>
          </table>
        </ScrollableTableContainer>

        {/* Missing Master Columns Section */}
        {missingMasters.length > 0 && (
          <div className="px-5 py-4 bg-gray-50 border-t border-gray-200">
            <div className="mb-3">
              <h4 className="text-xs font-bold text-gray-800">
                Missing Master Columns ({missingMasters.length})
              </h4>
              <p className="text-xs text-gray-500 mt-0.5">
                These master columns do not exist in {editorContext.affectedFiles.length > 1 ? 'these files' : 'this file'}. Leave blank to output empty cells, or enter an optional constant value for every row in {editorContext.affectedFiles.length > 1 ? 'this group' : 'this file'}.
              </p>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {missingMasters.map((mc) => {
                const currentDefault = repMapping?.missingColumnDefaults[mc.id] || '';
                return (
                  <div
                    key={mc.id}
                    className="flex items-center gap-3 bg-white border border-gray-200 rounded-lg px-3 py-2"
                  >
                    <span className="text-xs font-semibold text-gray-800 min-w-[120px] truncate" title={mc.name}>
                      {mc.name}
                    </span>
                    <input
                      type="text"
                      value={currentDefault}
                      onChange={(e) =>
                        onUpdateMissingDefault(editorContext.affectedFileIds, mc.id, e.target.value)
                      }
                      placeholder="Leave empty (default)"
                      className="flex-1 text-xs border border-gray-300 rounded px-2.5 py-1.5 focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {repAlignment && missingMasters.length === 0 && duplicateTargets.length === 0 && (
          <div className="px-5 py-3 bg-green-50/70 border-t border-green-200 text-xs text-green-800 flex items-center gap-2">
            <CheckCircle2 className="w-4 h-4 text-green-600 shrink-0" />
            <span>All {masterColumns.length} master columns are populated and aligned cleanly.</span>
          </div>
        )}
      </div>
    );
  };

  return (
    <div className="bg-white p-6 sm:p-8 rounded-xl shadow-lg border border-gray-200 w-full mx-auto">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-start lg:justify-between gap-4 mb-6">
        <div>
          <h2 className="text-2xl font-bold text-gray-900">Column Check &amp; Outlier Mapping</h2>
          <p className="text-sm text-gray-500 mt-1">
            Files matching the master format are aligned automatically. Review outlier files below and map renamed or extra columns—row alignment stays strictly locked per employee.
          </p>
        </div>

        <div className="flex items-center gap-3 shrink-0">
          <button
            type="button"
            onClick={onAutoRematchAll}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-gray-700 bg-white border border-gray-300 hover:bg-gray-50 rounded-lg transition-colors whitespace-nowrap"
          >
            <RefreshCw className="w-3.5 h-3.5" />
            Re-run Auto-Match
          </button>
        </div>
      </div>

      {/* Top Segmented Tabs + Grouping Toggle */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-4 border-b border-gray-200 mb-6">
        <div className="inline-flex items-center gap-1 p-1 bg-gray-100 rounded-lg self-start">
          <button
            type="button"
            onClick={() => setActiveTab('outliers')}
            className={`px-4 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
              activeTab === 'outliers'
                ? 'bg-white text-gray-900 shadow-sm'
                : 'text-gray-600 hover:text-gray-900'
            }`}
          >
            Outliers ({outlierFiles.length})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('matched')}
            className={`px-4 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
              activeTab === 'matched'
                ? 'bg-white text-gray-900 shadow-sm'
                : 'text-gray-600 hover:text-gray-900'
            }`}
          >
            Matched Files ({matchedFiles.length})
          </button>
        </div>

        {activeTab === 'outliers' && outlierFiles.length > 0 && (
          <div className="inline-flex items-center gap-1 p-1 bg-gray-100 rounded-lg self-start sm:self-auto">
            <button
              type="button"
              onClick={() => setViewMode('grouped')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
                viewMode === 'grouped'
                  ? 'bg-white text-blue-700 shadow-sm'
                  : 'text-gray-600 hover:text-gray-900'
              }`}
            >
              <Layers className="w-3.5 h-3.5" />
              Grouped by Format ({outlierGroups.length})
            </button>
            <button
              type="button"
              onClick={() => setViewMode('individual')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
                viewMode === 'individual'
                  ? 'bg-white text-blue-700 shadow-sm'
                  : 'text-gray-600 hover:text-gray-900'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" />
              Individual Files ({outlierFiles.length})
            </button>
          </div>
        )}
      </div>

      {/* TAB 1: OUTLIERS */}
      {activeTab === 'outliers' && (
        <>
          {outlierFiles.length === 0 ? (
            <div className="p-10 text-center rounded-xl border border-green-200 bg-green-50/50">
              <CheckCircle2 className="w-10 h-10 text-green-600 mx-auto mb-3" />
              <h3 className="text-lg font-bold text-gray-900">All uploaded files match the master format</h3>
              <p className="text-sm text-gray-600 mt-1">
                Every file has identical columns (or reordered columns already auto-aligned). You can proceed straight to Review &amp; Export.
              </p>
            </div>
          ) : (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
              {/* Left Selector List */}
              <div className="lg:col-span-3 space-y-2 max-h-[680px] overflow-y-auto pr-1">
                {viewMode === 'grouped'
                  ? outlierGroups.map((group, idx) => {
                      const isSelected = activeGroup?.signature === group.signature;
                      return (
                        <button
                          key={group.signature}
                          type="button"
                          onClick={() => setSelectedGroupSig(group.signature)}
                          className={`w-full text-left p-3.5 rounded-xl border transition-all ${
                            isSelected
                              ? 'border-blue-600 bg-blue-50/50 ring-1 ring-blue-600'
                              : 'border-gray-200 bg-white hover:border-blue-300 hover:bg-gray-50'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="text-sm font-bold text-gray-900 truncate">
                              {group.files.length > 1
                                ? `Outlier Format ${idx + 1} (${group.files.length} files)`
                                : group.representativeFile.fileName}
                            </span>
                            {group.hasCollisions ? (
                              <span className="text-xs font-semibold text-red-600 shrink-0">Collision</span>
                            ) : group.unmappedCount > 0 ? (
                              <span className="text-xs font-semibold text-red-600 shrink-0 tabular-nums">
                                {group.unmappedCount} unmapped
                              </span>
                            ) : (
                              <span className="text-xs font-semibold text-green-700 shrink-0">Ready</span>
                            )}
                          </div>
                          <p className="text-xs text-gray-500 mt-1 tabular-nums">
                            {group.files.reduce((s, f) => s + f.rows.length, 0).toLocaleString()} rows
                            {group.missingMasterCount > 0 && (
                              <>
                                <span className="mx-1.5 text-gray-300">·</span>
                                {group.missingMasterCount} missing col{group.missingMasterCount === 1 ? '' : 's'}
                              </>
                            )}
                          </p>
                          {group.files.length > 1 && (
                            <p className="text-[11px] text-gray-400 mt-1 truncate">
                              {group.files.map((f) => f.fileName).join(', ')}
                            </p>
                          )}
                        </button>
                      );
                    })
                  : outlierFiles.map((file) => {
                      const summary = alignments[file.id];
                      const isSelected = activeIndividualFile?.id === file.id;
                      const hasCol = (summary?.duplicateMasterTargetIds.length || 0) > 0;
                      const unmapped = summary?.unmappedSourceCols.length || 0;

                      return (
                        <button
                          key={file.id}
                          type="button"
                          onClick={() => setSelectedFileId(file.id)}
                          className={`w-full text-left p-3.5 rounded-xl border transition-all ${
                            isSelected
                              ? 'border-blue-600 bg-blue-50/50 ring-1 ring-blue-600'
                              : 'border-gray-200 bg-white hover:border-blue-300 hover:bg-gray-50'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="text-sm font-semibold text-gray-900 truncate" title={file.fileName}>
                              {file.fileName}
                            </span>
                            {hasCol ? (
                              <span className="text-xs font-semibold text-red-600 shrink-0">Collision</span>
                            ) : unmapped > 0 ? (
                              <span className="text-xs font-semibold text-red-600 shrink-0 tabular-nums">
                                {unmapped} unmapped
                              </span>
                            ) : (
                              <span className="text-xs font-semibold text-green-700 shrink-0">Ready</span>
                            )}
                          </div>
                          <p className="text-xs text-gray-500 mt-1 tabular-nums">
                            {file.rows.length.toLocaleString()} rows · {file.columns.length} cols
                            {(summary?.missingMasterCols.length || 0) > 0 && (
                              <> · {summary.missingMasterCols.length} missing</>
                            )}
                          </p>
                        </button>
                      );
                    })}
              </div>

              {/* Right Mapping Editor */}
              <div className="lg:col-span-9 min-w-0">{renderMappingEditor()}</div>
            </div>
          )}
        </>
      )}

      {/* TAB 2: MATCHED FILES */}
      {activeTab === 'matched' && (
        <div>
          {matchedFiles.length === 0 ? (
            <div className="p-8 text-center text-sm text-gray-500 border border-gray-200 rounded-xl bg-gray-50/50">
              No files exactly match the current master format yet—review your outlier groups in the Outliers tab.
            </div>
          ) : (
            <div className="border border-gray-200 rounded-lg overflow-hidden">
              <ScrollableTableContainer maxHeightClass="max-h-[440px] overflow-y-auto">
                <table className="w-full min-w-[680px] text-left text-sm">
                  <thead className="bg-gray-50 sticky top-0 border-b border-gray-200">
                    <tr>
                      <th className="py-2.5 px-4 font-semibold text-gray-700">File Name</th>
                      <th className="py-2.5 px-4 font-semibold text-gray-700 text-right">Employees</th>
                      <th className="py-2.5 px-4 font-semibold text-gray-700 text-right">Columns</th>
                      <th className="py-2.5 px-4 font-semibold text-gray-700">Alignment</th>
                      <th className="py-2.5 px-4 font-semibold text-gray-700 text-right">Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-100">
                    {matchedFiles.map((file) => {
                      const summary = alignments[file.id];
                      const isReordered = summary?.status === 'reordered_match';
                      return (
                        <tr key={file.id} className="hover:bg-gray-50/70 transition-colors">
                          <td className="py-2.5 px-4 font-medium text-gray-900">
                            <div className="flex items-center gap-2">
                              <FileSpreadsheet className="w-4 h-4 text-green-600 shrink-0" />
                              <span className="truncate max-w-md" title={file.fileName}>
                                {file.fileName}
                              </span>
                            </div>
                          </td>
                          <td className="py-2.5 px-4 text-right tabular-nums text-gray-800 font-medium">
                            {file.rows.length.toLocaleString()}
                          </td>
                          <td className="py-2.5 px-4 text-right tabular-nums text-gray-600">
                            {file.columns.length}
                          </td>
                          <td className="py-2.5 px-4 text-xs">
                            {isReordered ? (
                              <span className="text-yellow-700 font-semibold">
                                Reordered columns (Auto-aligned to master)
                              </span>
                            ) : (
                              <span className="text-green-700 font-semibold">
                                Exact master match
                              </span>
                            )}
                          </td>
                          <td className="py-2.5 px-4 text-right">
                            <button
                              type="button"
                              onClick={() => {
                                setSelectedFileId(file.id);
                                setViewMode('individual');
                                setActiveTab('outliers');
                              }}
                              className="text-xs font-medium text-blue-600 hover:text-blue-800 underline whitespace-nowrap"
                            >
                              Inspect mapping
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </ScrollableTableContainer>
            </div>
          )}
        </div>
      )}

      {/* Footer */}
      <div className="mt-8 pt-6 border-t border-gray-100 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <button
          type="button"
          onClick={onBack}
          className="inline-flex items-center gap-2 text-gray-700 bg-white border border-gray-300 hover:bg-gray-50 font-medium rounded-lg text-sm px-5 py-2.5 transition-colors whitespace-nowrap self-start"
        >
          <ArrowLeft className="w-4 h-4" />
          Back to Master Format
        </button>

        <div className="flex items-center gap-4">
          {totalCollisionFiles > 0 && (
            <span className="text-xs font-semibold text-red-600">
              Resolve {totalCollisionFiles} file column collision{totalCollisionFiles === 1 ? '' : 's'} before continuing
            </span>
          )}
          <button
            type="button"
            onClick={onContinue}
            disabled={totalCollisionFiles > 0}
            className="inline-flex items-center gap-2 bg-blue-600 text-white px-6 py-2.5 rounded-lg font-semibold text-sm hover:bg-blue-700 disabled:bg-gray-200 disabled:text-gray-400 disabled:cursor-not-allowed transition-colors whitespace-nowrap"
          >
            Review &amp; Export
            <ArrowRight className="w-4 h-4" />
          </button>
        </div>
      </div>
    </div>
  );
};
