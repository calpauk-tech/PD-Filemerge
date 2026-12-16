import React, { useState, useMemo } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ArrowDown,
  Plus,
  Trash2,
  CheckCircle2,
  AlertTriangle,
  RotateCcw,
} from 'lucide-react';
import type {
  FormatCluster,
  MasterColumn,
  UploadedSpreadsheet,
} from '../types';
import {
  computeHeaderSetSignature,
  computeHeaderSignature,
  normalizeHeader,
} from '../utils/spreadsheetEngine';
import { ScrollableTableContainer } from './ScrollableTableContainer';

interface MasterFormatStepProps {
  files: UploadedSpreadsheet[];
  formatClusters: FormatCluster[];
  selectedClusterSignature: string | null;
  masterColumns: MasterColumn[];
  onSelectCluster: (cluster: FormatCluster) => void;
  onSelectFileAsMaster: (file: UploadedSpreadsheet) => void;
  onRenameColumn: (id: string, newName: string) => void;
  onMoveColumn: (id: string, direction: 'up' | 'down') => void;
  onRemoveColumn: (id: string) => void;
  onAddColumn: (name: string) => void;
  onResetToSelectedCluster: () => void;
  onBack: () => void;
  onContinue: () => void;
}

export const MasterFormatStep: React.FC<MasterFormatStepProps> = ({
  files,
  formatClusters,
  selectedClusterSignature,
  masterColumns,
  onSelectCluster,
  onSelectFileAsMaster,
  onRenameColumn,
  onMoveColumn,
  onRemoveColumn,
  onAddColumn,
  onResetToSelectedCluster,
  onBack,
  onContinue,
}) => {
  const [newColumnName, setNewColumnName] = useState('');

  const validFiles = useMemo(
    () => files.filter((f) => !f.parseError && f.columns.length > 0),
    [files]
  );

  // Live compatibility summary against current masterColumns
  const compatibility = useMemo(() => {
    const masterNames = masterColumns.map((c) => c.name);
    const masterSig = computeHeaderSignature(masterNames);
    const masterSetSig = computeHeaderSetSignature(masterNames);

    let exactMatches = 0;
    let reorderedMatches = 0;
    let outliers = 0;

    for (const file of validFiles) {
      if (file.columns.length === masterColumns.length && file.headerSignature === masterSig) {
        exactMatches += 1;
      } else if (file.columns.length === masterColumns.length && file.headerSetSignature === masterSetSig) {
        reorderedMatches += 1;
      } else {
        outliers += 1;
      }
    }

    return { exactMatches, reorderedMatches, outliers };
  }, [validFiles, masterColumns]);

  // Validate column names (non-empty and unique)
  const validationErrors = useMemo(() => {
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
      if (ids.length > 1) {
        ids.forEach((id) => dupIds.add(id));
      }
    }

    return { emptyIds, dupIds, hasErrors: emptyIds.size > 0 || dupIds.size > 0 || masterColumns.length === 0 };
  }, [masterColumns]);

  const handleAddSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newColumnName.trim();
    if (!trimmed) return;
    onAddColumn(trimmed);
    setNewColumnName('');
  };

  return (
    <div className="bg-white p-6 sm:p-8 rounded-xl shadow-lg border border-gray-200 w-full mx-auto">
      <div className="flex flex-col md:flex-row md:items-start md:justify-between gap-4 mb-6">
        <div>
          <h2 className="text-2xl font-bold text-gray-900">Master Column Format</h2>
          <p className="text-sm text-gray-500 mt-1">
            We auto-suggested the most common column structure found across your uploaded files. Pick another format or edit the target columns below.
          </p>
        </div>

        {/* Live Match Summary */}
        <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs bg-gray-50 border border-gray-200 rounded-lg px-4 py-2.5 shrink-0">
          <span className="text-green-700 font-semibold tabular-nums">
            {compatibility.exactMatches} exact match{compatibility.exactMatches === 1 ? '' : 'es'}
          </span>
          <span aria-hidden="true" className="text-gray-300">·</span>
          <span className="text-blue-700 font-semibold tabular-nums">
            {compatibility.reorderedMatches} reordered
          </span>
          <span aria-hidden="true" className="text-gray-300">·</span>
          <span className="text-amber-700 font-semibold tabular-nums">
            {compatibility.outliers} outlier{compatibility.outliers === 1 ? '' : 's'}
          </span>
        </div>
      </div>

      {/* Section 1: Auto-Suggested & Detected Format Clusters */}
      <div className="mb-8">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-3">
          <h3 className="text-sm font-bold text-gray-800">
            Detected File Formats ({formatClusters.length})
          </h3>
          {validFiles.length > 1 && (
            <div className="flex items-center gap-2 text-xs text-gray-600">
              <label htmlFor="pick-file-master" className="whitespace-nowrap">
                Or copy structure from file:
              </label>
              <select
                id="pick-file-master"
                defaultValue=""
                onChange={(e) => {
                  const chosen = validFiles.find((f) => f.id === e.target.value);
                  if (chosen) {
                    onSelectFileAsMaster(chosen);
                    e.target.value = '';
                  }
                }}
                className="text-xs border border-gray-300 rounded-md px-2.5 py-1.5 bg-white text-gray-700 focus:outline-none focus:ring-2 focus:ring-blue-500 max-w-[240px]"
              >
                <option value="" disabled>
                  Select an uploaded file...
                </option>
                {validFiles.map((f) => (
                  <option key={f.id} value={f.id}>
                    {f.fileName} ({f.columns.length} cols)
                  </option>
                ))}
              </select>
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          {formatClusters.map((cluster, idx) => {
            const isSelected = selectedClusterSignature === cluster.signature;
            const previewNames = cluster.fileNames.slice(0, 2).join(', ');
            const remainingFiles = cluster.fileNames.length - 2;

            return (
              <button
                key={cluster.signature}
                type="button"
                onClick={() => onSelectCluster(cluster)}
                className={`text-left p-4 rounded-xl border transition-all flex flex-col justify-between ${
                  isSelected
                    ? 'border-blue-600 bg-blue-50/50 ring-1 ring-blue-600'
                    : 'border-gray-200 bg-white hover:border-blue-300 hover:bg-gray-50/60'
                }`}
              >
                <div>
                  <div className="flex items-center justify-between gap-2 mb-1.5">
                    <span className="text-sm font-bold text-gray-900">
                      Format {idx + 1}
                      {cluster.isRecommended && (
                        <span className="ml-2 text-xs font-semibold text-blue-700">
                          Recommended (Most Common)
                        </span>
                      )}
                    </span>
                    {isSelected && (
                      <CheckCircle2 className="w-4 h-4 text-blue-600 shrink-0" />
                    )}
                  </div>

                  <p className="text-xs text-gray-600 tabular-nums mb-2.5">
                    Used by <strong>{cluster.fileIds.length}</strong> of {validFiles.length} file{validFiles.length === 1 ? '' : 's'}
                    <span className="mx-1.5 text-gray-300">·</span>
                    <strong>{cluster.totalRows.toLocaleString()}</strong> employees
                    <span className="mx-1.5 text-gray-300">·</span>
                    <strong>{cluster.headers.length}</strong> columns
                  </p>

                  <p className="text-xs text-gray-500 font-mono truncate" title={cluster.headers.join(', ')}>
                    {cluster.headers.slice(0, 5).join(', ')}
                    {cluster.headers.length > 5 ? ` +${cluster.headers.length - 5} more` : ''}
                  </p>
                </div>

                <p className="mt-3 pt-2.5 border-t border-gray-200/70 text-xs text-gray-400 truncate" title={cluster.fileNames.join(', ')}>
                  {previewNames}
                  {remainingFiles > 0 ? ` +${remainingFiles} more` : ''}
                </p>
              </button>
            );
          })}
        </div>
      </div>

      {/* Section 2: Master Column Editor */}
      <div className="pt-6 border-t border-gray-200">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-4">
          <div>
            <h3 className="text-base font-bold text-gray-900">
              Target Master Columns{' '}
              <span className="text-sm font-normal text-gray-500 tabular-nums">
                ({masterColumns.length})
              </span>
            </h3>
            <p className="text-xs text-gray-500 mt-0.5">
              Reorder, rename, add, or remove columns. You can also rename columns again right before exporting.
            </p>
          </div>
          {selectedClusterSignature && (
            <button
              type="button"
              onClick={onResetToSelectedCluster}
              className="inline-flex items-center gap-1.5 text-xs font-medium text-gray-600 hover:text-blue-600 transition-colors whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Reset to selected format
            </button>
          )}
        </div>

        {validationErrors.hasErrors && (
          <div className="mb-4 p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700 flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 text-red-600 shrink-0" />
            <span>
              {masterColumns.length === 0
                ? 'Add at least one master column before continuing.'
                : 'Every master column must have a unique, non-empty name.'}
            </span>
          </div>
        )}

        <div className="border border-gray-200 rounded-lg overflow-hidden">
          <ScrollableTableContainer maxHeightClass="max-h-[400px] overflow-y-auto">
            <table className="w-full min-w-[640px] text-left text-sm">
              <thead className="bg-gray-50 sticky top-0 border-b border-gray-200 z-10">
                <tr>
                  <th className="py-2.5 px-4 font-semibold text-gray-700 w-16">#</th>
                  <th className="py-2.5 px-4 font-semibold text-gray-700">Master Column Name</th>
                  <th className="py-2.5 px-4 font-semibold text-gray-700 w-40">File Coverage</th>
                  <th className="py-2.5 px-4 font-semibold text-gray-700 text-right w-32">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-100">
                {masterColumns.map((col, idx) => {
                  const isEmpty = validationErrors.emptyIds.has(col.id);
                  const isDup = validationErrors.dupIds.has(col.id);
                  const normName = normalizeHeader(col.name);
                  const exactFileCount = validFiles.filter((f) =>
                    f.columns.some((c) => c.normalizedHeader === normName)
                  ).length;

                  return (
                    <tr key={col.id} className="hover:bg-gray-50/70 transition-colors">
                      <td className="py-2 px-4 text-xs text-gray-400 font-mono tabular-nums">
                        {idx + 1}
                      </td>
                      <td className="py-2 px-4">
                        <input
                          type="text"
                          value={col.name}
                          onChange={(e) => onRenameColumn(col.id, e.target.value)}
                          placeholder="Column name..."
                          className={`w-full max-w-md px-3 py-1.5 text-sm border rounded-md focus:outline-none focus:ring-2 ${
                            isEmpty || isDup
                              ? 'border-red-400 focus:ring-red-300 bg-red-50/40'
                              : 'border-gray-300 focus:ring-blue-500'
                          }`}
                        />
                        {isEmpty && (
                          <span className="block text-xs text-red-600 mt-0.5">Name cannot be empty</span>
                        )}
                        {isDup && (
                          <span className="block text-xs text-red-600 mt-0.5">Duplicate column name</span>
                        )}
                      </td>
                      <td className="py-2 px-4 text-xs tabular-nums">
                        <span
                          className={
                            exactFileCount === validFiles.length
                              ? 'text-green-700 font-medium'
                              : exactFileCount === 0
                                ? 'text-amber-700'
                                : 'text-gray-600'
                          }
                        >
                          {exactFileCount} / {validFiles.length} exact header{exactFileCount === 1 ? '' : 's'}
                        </span>
                      </td>
                      <td className="py-2 px-4">
                        <div className="flex items-center justify-end gap-1">
                          <button
                            type="button"
                            onClick={() => onMoveColumn(col.id, 'up')}
                            disabled={idx === 0}
                            className="p-1.5 text-gray-500 hover:text-blue-600 disabled:text-gray-300 disabled:cursor-not-allowed rounded transition-colors"
                            title="Move up"
                            aria-label={`Move ${col.name} up`}
                          >
                            <ArrowUp className="w-4 h-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onMoveColumn(col.id, 'down')}
                            disabled={idx === masterColumns.length - 1}
                            className="p-1.5 text-gray-500 hover:text-blue-600 disabled:text-gray-300 disabled:cursor-not-allowed rounded transition-colors"
                            title="Move down"
                            aria-label={`Move ${col.name} down`}
                          >
                            <ArrowDown className="w-4 h-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onRemoveColumn(col.id)}
                            className="p-1.5 text-gray-400 hover:text-red-600 rounded transition-colors ml-1"
                            title="Remove column"
                            aria-label={`Remove ${col.name}`}
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </ScrollableTableContainer>

          {/* Add Column Bar */}
          <form
            onSubmit={handleAddSubmit}
            className="bg-gray-50 border-t border-gray-200 px-4 py-3 flex flex-col sm:flex-row items-stretch sm:items-center gap-2.5"
          >
            <input
              type="text"
              value={newColumnName}
              onChange={(e) => setNewColumnName(e.target.value)}
              placeholder="Add a custom target column (e.g., Primary Department, Contract Rule)..."
              className="flex-1 px-3 py-1.5 text-sm border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
            />
            <button
              type="submit"
              disabled={!newColumnName.trim()}
              className="inline-flex items-center justify-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-blue-700 bg-white border border-blue-300 hover:bg-blue-50 disabled:opacity-50 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              Add Column
            </button>
          </form>
        </div>
      </div>

      {/* Step Footer */}
      <div className="mt-8 pt-6 border-t border-gray-100 flex items-center justify-between gap-4">
        <button
          type="button"
          onClick={onBack}
          className="inline-flex items-center gap-2 text-gray-700 bg-white border border-gray-300 hover:bg-gray-50 font-medium rounded-lg text-sm px-5 py-2.5 transition-colors whitespace-nowrap"
        >
          <ArrowLeft className="w-4 h-4" />
          Back to Upload
        </button>
        <button
          type="button"
          onClick={onContinue}
          disabled={validationErrors.hasErrors}
          className="inline-flex items-center gap-2 bg-blue-600 text-white px-6 py-2.5 rounded-lg font-semibold text-sm hover:bg-blue-700 disabled:bg-gray-200 disabled:text-gray-400 disabled:cursor-not-allowed transition-colors whitespace-nowrap"
        >
          Check &amp; Map Outliers
          <ArrowRight className="w-4 h-4" />
        </button>
      </div>
    </div>
  );
};
