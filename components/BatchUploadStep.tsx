import React, { useRef, useState, useMemo } from 'react';
import {
  Upload,
  FileSpreadsheet,
  Trash2,
  AlertCircle,
  Search,
  ShieldCheck,
  ArrowRight,
  Layers,
} from 'lucide-react';
import type { UploadedSpreadsheet } from '../types';
import { formatFileSize } from '../utils/spreadsheetEngine';
import { ScrollableTableContainer } from './ScrollableTableContainer';

interface BatchUploadStepProps {
  files: UploadedSpreadsheet[];
  isParsing: boolean;
  parseProgress: { current: number; total: number; fileName: string } | null;
  onFilesAdded: (fileList: File[]) => void;
  onRemoveFile: (fileId: string) => void;
  onClearAll: () => void;
  onLoadSampleBatch: () => void;
  onContinue: () => void;
}

const ACCEPTED_EXTENSIONS = ['.xlsx', '.xls', '.csv'];

const isSupportedSpreadsheet = (file: File): boolean => {
  const lower = file.name.toLowerCase();
  return ACCEPTED_EXTENSIONS.some((ext) => lower.endsWith(ext));
};

export const BatchUploadStep: React.FC<BatchUploadStepProps> = ({
  files,
  isParsing,
  parseProgress,
  onFilesAdded,
  onRemoveFile,
  onClearAll,
  onLoadSampleBatch,
  onContinue,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [rejectedNotice, setRejectedNotice] = useState<string | null>(null);
  const [searchTerm, setSearchTerm] = useState('');

  const validFiles = useMemo(
    () => files.filter((f) => !f.parseError && f.columns.length > 0),
    [files]
  );
  const errorFiles = useMemo(
    () => files.filter((f) => Boolean(f.parseError) || f.columns.length === 0),
    [files]
  );

  const totalEmployees = useMemo(
    () => validFiles.reduce((sum, f) => sum + f.rows.length, 0),
    [validFiles]
  );
  const totalSkippedBlanks = useMemo(
    () => validFiles.reduce((sum, f) => sum + f.skippedBlankRows, 0),
    [validFiles]
  );
  const totalSkippedHidden = useMemo(
    () => validFiles.reduce((sum, f) => sum + f.skippedHiddenRows, 0),
    [validFiles]
  );

  const filteredFiles = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    if (!q) return files;
    return files.filter(
      (f) =>
        f.fileName.toLowerCase().includes(q) ||
        f.sheetName.toLowerCase().includes(q)
    );
  }, [files, searchTerm]);

  const handleIncomingFiles = (incoming: FileList | File[]) => {
    const arr = Array.from(incoming);
    if (arr.length === 0) return;

    const accepted = arr.filter(isSupportedSpreadsheet);
    const rejectedCount = arr.length - accepted.length;

    if (rejectedCount > 0) {
      setRejectedNotice(
        `Skipped ${rejectedCount} unsupported file${rejectedCount > 1 ? 's' : ''}. Only .xlsx, .xls, and .csv spreadsheets are supported.`
      );
    } else {
      setRejectedNotice(null);
    }

    if (accepted.length > 0) {
      onFilesAdded(accepted);
    }
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (isParsing) return;
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      handleIncomingFiles(e.dataTransfer.files);
    }
  };

  const progressPct =
    parseProgress && parseProgress.total > 0
      ? Math.round((parseProgress.current / parseProgress.total) * 100)
      : 0;

  return (
    <div className="bg-white p-6 sm:p-8 rounded-xl shadow-lg border border-gray-200 w-full mx-auto">
      <div className="flex flex-col md:flex-row md:items-start md:justify-between gap-4 mb-6">
        <div>
          <h2 className="text-2xl font-bold text-gray-900">Upload Employee Spreadsheets</h2>
          <p className="text-sm text-gray-500 mt-1">
            Drop dozens of Excel or CSV files at once. Each workbook reads its first sheet and automatically excludes hidden and blank rows.
          </p>
        </div>
        <div className="flex items-center gap-2 text-xs text-gray-600 bg-gray-50 border border-gray-200 rounded-lg px-3 py-2 shrink-0">
          <ShieldCheck className="w-4 h-4 text-green-600 shrink-0" />
          <span>100% Local Processing — Files never leave your browser</span>
        </div>
      </div>

      {/* Drag & Drop Zone */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          if (!isParsing) setIsDragging(true);
        }}
        onDragLeave={(e) => {
          e.preventDefault();
          setIsDragging(false);
        }}
        onDrop={handleDrop}
        onClick={() => !isParsing && fileInputRef.current?.click()}
        role="button"
        tabIndex={0}
        onKeyDown={(e) => {
          if ((e.key === 'Enter' || e.key === ' ') && !isParsing) {
            e.preventDefault();
            fileInputRef.current?.click();
          }
        }}
        className={`relative border-2 border-dashed rounded-xl p-10 text-center transition-colors cursor-pointer ${
          isDragging
            ? 'border-blue-600 bg-blue-50'
            : 'border-gray-300 bg-gray-50/70 hover:border-blue-400 hover:bg-blue-50/40'
        } ${isParsing ? 'opacity-70 pointer-events-none' : ''}`}
      >
        <input
          ref={fileInputRef}
          type="file"
          multiple
          accept=".xlsx,.xls,.csv"
          className="hidden"
          onChange={(e) => {
            if (e.target.files) {
              handleIncomingFiles(e.target.files);
              e.target.value = '';
            }
          }}
        />
        <div className="mx-auto w-12 h-12 rounded-xl bg-blue-100 text-blue-600 flex items-center justify-center mb-4">
          <Upload className="w-6 h-6" />
        </div>
        <p className="text-base font-semibold text-gray-800">
          Drag and drop your employee files here, or{' '}
          <span className="text-blue-600 underline">browse files</span>
        </p>
        <p className="text-xs text-gray-500 mt-2">
          Supports .xlsx, .xls, and .csv · Upload 30+ files in one batch · First sheet only
        </p>

        {files.length === 0 && !isParsing && (
          <div className="mt-6 pt-5 border-t border-gray-200/80 flex items-center justify-center">
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                onLoadSampleBatch();
              }}
              className="inline-flex items-center gap-2 text-xs font-semibold text-blue-600 hover:text-blue-800 bg-white border border-blue-200 hover:border-blue-300 rounded-lg px-4 py-2 transition-colors whitespace-nowrap"
            >
              <Layers className="w-4 h-4" />
              Try with 5 sample store spreadsheets
            </button>
          </div>
        )}
      </div>

      {/* Chunked Parsing Progress */}
      {isParsing && parseProgress && (
        <div className="mt-5 p-4 rounded-lg bg-blue-50 border border-blue-200">
          <div className="flex justify-between items-center text-xs font-semibold text-blue-900 mb-2">
            <span className="truncate pr-4">
              Parsing locally: {parseProgress.fileName}
            </span>
            <span className="tabular-nums shrink-0">
              {parseProgress.current} / {parseProgress.total} ({progressPct}%)
            </span>
          </div>
          <div className="w-full bg-blue-100 rounded-full h-2.5 overflow-hidden">
            <div
              className="bg-blue-600 h-2.5 rounded-full transition-all duration-150"
              style={{ width: `${progressPct}%` }}
            />
          </div>
        </div>
      )}

      {rejectedNotice && (
        <div className="mt-4 p-3 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-800 flex items-center gap-2">
          <AlertCircle className="w-4 h-4 text-amber-600 shrink-0" />
          <span>{rejectedNotice}</span>
        </div>
      )}

      {/* Uploaded Files Summary & Table */}
      {files.length > 0 && (
        <div className="mt-8">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-4 border-b border-gray-200">
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-sm text-gray-600">
              <span className="font-bold text-gray-900 tabular-nums">
                {validFiles.length} valid file{validFiles.length === 1 ? '' : 's'}
              </span>
              <span aria-hidden="true" className="text-gray-300">·</span>
              <span className="tabular-nums">
                <strong className="text-gray-900">{totalEmployees.toLocaleString()}</strong> employee rows
              </span>
              {totalSkippedHidden > 0 && (
                <>
                  <span aria-hidden="true" className="text-gray-300">·</span>
                  <span className="tabular-nums text-amber-700 font-medium">
                    {totalSkippedHidden.toLocaleString()} hidden row{totalSkippedHidden === 1 ? '' : 's'} excluded
                  </span>
                </>
              )}
              {totalSkippedBlanks > 0 && (
                <>
                  <span aria-hidden="true" className="text-gray-300">·</span>
                  <span className="tabular-nums text-gray-500">
                    {totalSkippedBlanks.toLocaleString()} blank row{totalSkippedBlanks === 1 ? '' : 's'} auto-skipped
                  </span>
                </>
              )}
              {errorFiles.length > 0 && (
                <>
                  <span aria-hidden="true" className="text-gray-300">·</span>
                  <span className="text-red-600 font-medium tabular-nums">
                    {errorFiles.length} error{errorFiles.length === 1 ? '' : 's'}
                  </span>
                </>
              )}
            </div>

            <div className="flex items-center gap-3">
              {files.length >= 6 && (
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-gray-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    placeholder="Filter files..."
                    className="pl-8 pr-3 py-1.5 text-xs border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500"
                  />
                </div>
              )}
              <button
                type="button"
                onClick={onClearAll}
                className="text-xs font-medium text-gray-500 hover:text-red-600 transition-colors whitespace-nowrap"
              >
                Clear All
              </button>
            </div>
          </div>

          <div className="mt-4 border border-gray-200 rounded-lg overflow-hidden">
            <ScrollableTableContainer maxHeightClass="max-h-[440px] overflow-y-auto">
              <table className="w-full min-w-[700px] text-left text-sm">
                <thead className="bg-gray-50 sticky top-0 border-b border-gray-200 z-10">
                  <tr>
                    <th className="py-2.5 px-4 font-semibold text-gray-700">File Name</th>
                    <th className="py-2.5 px-4 font-semibold text-gray-700">Sheet Read</th>
                    <th className="py-2.5 px-4 font-semibold text-gray-700 text-right">Employees</th>
                    <th className="py-2.5 px-4 font-semibold text-gray-700 text-right">Columns</th>
                    <th className="py-2.5 px-4 font-semibold text-gray-700">Status</th>
                    <th className="py-2.5 px-3 font-semibold text-gray-700 text-right w-12"></th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-gray-100">
                  {filteredFiles.map((file) => {
                    const hasErr = Boolean(file.parseError) || file.columns.length === 0;
                    return (
                      <tr key={file.id} className="hover:bg-gray-50/80 transition-colors">
                        <td className="py-2.5 px-4">
                          <div className="flex items-center gap-2.5 min-w-0">
                            <FileSpreadsheet
                              className={`w-4 h-4 shrink-0 ${
                                hasErr ? 'text-red-500' : 'text-blue-600'
                              }`}
                            />
                            <div className="min-w-0">
                              <p className="font-medium text-gray-900 truncate max-w-xs" title={file.fileName}>
                                {file.fileName}
                              </p>
                              <p className="text-xs text-gray-400 tabular-nums">
                                {file.fileType.toUpperCase()} · {formatFileSize(file.fileSize)}
                              </p>
                            </div>
                          </div>
                        </td>
                        <td className="py-2.5 px-4 text-xs text-gray-600">
                          {hasErr ? (
                            <span className="text-gray-400">—</span>
                          ) : (
                            <div>
                              <span className="font-medium text-gray-800">{file.sheetName}</span>
                              {file.totalSheets > 1 && (
                                <span className="block text-amber-700">
                                  Sheet 1 of {file.totalSheets} (others ignored)
                                </span>
                              )}
                            </div>
                          )}
                        </td>
                        <td className="py-2.5 px-4 text-right tabular-nums">
                          {hasErr ? (
                            <span className="text-gray-400">—</span>
                          ) : (
                            <div>
                              <span className="font-semibold text-gray-900">
                                {file.rows.length.toLocaleString()}
                              </span>
                              {file.skippedHiddenRows > 0 && (
                                <span className="block text-xs text-amber-700">
                                  {file.skippedHiddenRows} hidden excluded
                                </span>
                              )}
                              {file.skippedBlankRows > 0 && (
                                <span className="block text-xs text-gray-400">
                                  {file.skippedBlankRows} blank skipped
                                </span>
                              )}
                            </div>
                          )}
                        </td>
                        <td className="py-2.5 px-4 text-right tabular-nums text-gray-700 font-medium">
                          {hasErr ? '—' : file.columns.length}
                        </td>
                        <td className="py-2.5 px-4 text-xs">
                          {hasErr ? (
                            <span className="text-red-600 font-medium">
                              {file.parseError || 'Empty file'}
                            </span>
                          ) : (
                            <span className="text-green-700 font-medium">Ready</span>
                          )}
                        </td>
                        <td className="py-2.5 px-3 text-right">
                          <button
                            type="button"
                            onClick={() => onRemoveFile(file.id)}
                            className="p-1.5 text-gray-400 hover:text-red-600 rounded transition-colors"
                            title={`Remove ${file.fileName}`}
                            aria-label={`Remove ${file.fileName}`}
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                  {filteredFiles.length === 0 && (
                    <tr>
                      <td colSpan={6} className="py-8 text-center text-sm text-gray-400">
                        No uploaded files match "{searchTerm}".
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </ScrollableTableContainer>
          </div>
        </div>
      )}

      {/* Step Footer */}
      <div className="mt-8 pt-6 border-t border-gray-100 flex items-center justify-between gap-4">
        <p className="text-xs text-gray-500">
          {validFiles.length === 0
            ? 'Upload at least 1 valid spreadsheet to continue.'
            : 'Next: review the auto-suggested master column format detected from your files.'}
        </p>
        <button
          type="button"
          onClick={onContinue}
          disabled={validFiles.length === 0 || isParsing}
          className="inline-flex items-center gap-2 bg-blue-600 text-white px-6 py-2.5 rounded-lg font-semibold text-sm hover:bg-blue-700 disabled:bg-gray-200 disabled:text-gray-400 disabled:cursor-not-allowed transition-colors whitespace-nowrap shrink-0"
        >
          Continue to Master Format
          <ArrowRight className="w-4 h-4" />
        </button>
      </div>
    </div>
  );
};
