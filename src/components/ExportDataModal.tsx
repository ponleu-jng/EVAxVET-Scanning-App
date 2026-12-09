import React, { useEffect, useMemo, useState } from 'react';
import {
  ColumnConfig,
  ExportColScope,
  ExportFormat,
  ExportRowScope,
  OrderRecord,
} from '@/src/types/orders';
import { buildExportBlob, estimateExportSize, exportOrdersFile } from '@/src/utils/excelUtils';
import {
  DriveAuthError,
  DriveUploadResult,
  safeGoogleDriveUrl,
  uploadFileToGoogleDrive,
} from '@/src/utils/googleDriveUtils';
import { clearDriveAccessToken, getDriveAccessToken } from '@/src/firebase';

interface ExportDataModalProps {
  isOpen: boolean;
  allOrders: OrderRecord[];
  filteredOrders: OrderRecord[];
  selectedOrders: OrderRecord[];
  columns: ColumnConfig[];
  onClose: () => void;
  onExportComplete: (filename: string, rowCount: number) => void;
  onEnsureDriveToken: () => Promise<string | null>;
  onDriveExportComplete?: (result: DriveUploadResult, rowCount: number) => void;
}

function getLocalExportDate(): string {
  const now = new Date();
  const day = String(now.getDate()).padStart(2, '0');
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const year = now.getFullYear();
  return `${day}-${month}-${year}`;
}

function buildDefaultExportFilename(packageCount: number, format: ExportFormat): string {
  return `orders-export-${getLocalExportDate()}-(${packageCount}pcs).${format}`;
}

export const ExportDataModal: React.FC<ExportDataModalProps> = ({
  isOpen,
  allOrders,
  filteredOrders,
  selectedOrders,
  columns,
  onClose,
  onExportComplete,
  onEnsureDriveToken,
  onDriveExportComplete,
}) => {
  const [format, setFormat] = useState<ExportFormat>('xlsx');
  const [rowScope, setRowScope] = useState<ExportRowScope>('all');
  const [colScope, setColScope] = useState<ExportColScope>('visible');
  const [filename, setFilename] = useState(() =>
    buildDefaultExportFilename(allOrders.length, 'xlsx')
  );
  const [isFilenameManuallyEdited, setIsFilenameManuallyEdited] = useState(false);
  const [includeSummary, setIncludeSummary] = useState(true);
  const [convertToGoogleSheet, setConvertToGoogleSheet] = useState(true);
  const [isUploadingDrive, setIsUploadingDrive] = useState(false);
  const [driveError, setDriveError] = useState<string | null>(null);
  const [driveSuccess, setDriveSuccess] = useState<DriveUploadResult | null>(null);

  const visibleColumns = useMemo(
    () => columns.filter((c) => c.visible),
    [columns]
  );

  useEffect(() => {
    if (isOpen) {
      const defaultScope: ExportRowScope =
        selectedOrders.length > 0
          ? 'selected'
          : filteredOrders.length !== allOrders.length
            ? 'filtered'
            : 'all';
      setRowScope(defaultScope);
      setDriveError(null);
      setDriveSuccess(null);
    }
  }, [isOpen, selectedOrders.length, filteredOrders.length, allOrders.length]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', handleKey);
    return () => document.removeEventListener('keydown', handleKey);
  }, [isOpen, onClose]);

  const targetRows = useMemo(() => {
    if (rowScope === 'selected' && selectedOrders.length > 0) {
      return selectedOrders;
    }
    if (rowScope === 'filtered') {
      return filteredOrders;
    }
    return allOrders;
  }, [rowScope, allOrders, filteredOrders, selectedOrders]);

  useEffect(() => {
    if (!isOpen) {
      setIsFilenameManuallyEdited(false);
      return;
    }
    if (!isFilenameManuallyEdited) {
      setFilename(buildDefaultExportFilename(targetRows.length, format));
    }
  }, [isOpen, targetRows.length, format, isFilenameManuallyEdited]);

  const targetColumns = useMemo(() => {
    return colScope === 'visible' ? visibleColumns : columns;
  }, [colScope, visibleColumns, columns]);

  const estimatedSize = useMemo(
    () =>
      estimateExportSize(
        targetRows.length,
        targetColumns.length,
        format,
        includeSummary
      ),
    [targetRows.length, targetColumns.length, format, includeSummary]
  );

  if (!isOpen) return null;

  const handleFormatChange = (nextFormat: ExportFormat) => {
    setFormat(nextFormat);
    setFilename((prev) => {
      if (/\.(xlsx|csv|tsv)$/i.test(prev)) {
        return prev.replace(/\.(xlsx|csv|tsv)$/i, `.${nextFormat}`);
      }
      return `${prev}.${nextFormat}`;
    });
  };

  const handleExport = () => {
    exportOrdersFile({
      rows: targetRows.map((r) => r.cells),
      columns: targetColumns,
      format,
      filename,
      includeSummary,
    });
    onExportComplete(filename, targetRows.length);
    onClose();
  };

  const handleExportToDrive = async () => {
    setDriveError(null);
    setDriveSuccess(null);
    setIsUploadingDrive(true);
    try {
      let token = getDriveAccessToken();
      if (!token) {
        token = await onEnsureDriveToken();
      }
      if (!token) {
        setDriveError('Please sign in with Google to export files to Google Drive.');
        return;
      }

      const { blob, safeFilename } = buildExportBlob({
        rows: targetRows.map((r) => r.cells),
        columns: targetColumns,
        format,
        filename,
        includeSummary,
      });

      let result: DriveUploadResult;
      try {
        result = await uploadFileToGoogleDrive(token, {
          blob,
          filename: safeFilename,
          convertToGoogleSheet,
        });
      } catch (err) {
        if (err instanceof DriveAuthError) {
          clearDriveAccessToken();
          const freshToken = await onEnsureDriveToken();
          if (!freshToken) {
            setDriveError('Google Drive session expired. Please sign in again.');
            return;
          }
          result = await uploadFileToGoogleDrive(freshToken, {
            blob,
            filename: safeFilename,
            convertToGoogleSheet,
          });
        } else {
          throw err;
        }
      }

      setDriveSuccess(result);
      onDriveExportComplete?.(result, targetRows.length);
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : 'Failed to export file to Google Drive.';
      if (!msg.includes('popup-closed-by-user')) {
        setDriveError(msg);
      }
    } finally {
      setIsUploadingDrive(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-page-margin">
      {/* Dimmed Backdrop */}
      <div
        aria-hidden="true"
        onClick={onClose}
        className="fixed inset-0 bg-background/50"
      />
      <div
        aria-hidden="true"
        onClick={onClose}
        className="fixed inset-0 bg-ink/40"
      />

      {/* Centered Export Modal Dialog */}
      <section
        role="dialog"
        aria-modal="true"
        aria-labelledby="export-modal-title"
        className="relative z-10 w-full max-w-xl bg-surface border border-line rounded-lg flex flex-col max-h-[90vh] overflow-y-auto"
      >
        {/* Modal Header */}
        <header className="px-gutter-lg py-gutter-md border-b border-line flex items-center justify-between gap-gutter-md">
          <div className="flex flex-col gap-gutter-xs">
            <h1 id="export-modal-title" className="font-headline text-headline-md text-ink">
              Export Data
            </h1>
            <p className="font-body text-body-sm text-ink-2">
              Choose file format, row scope, and columns to include in the export.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="inline-flex items-center justify-center w-9 h-9 rounded bg-surface text-ink-2 border border-line hover:bg-surface-2 hover:text-ink focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change"
          >
            <span className="material-symbols-outlined text-lg" aria-hidden="true">
              close
            </span>
          </button>
        </header>

        {/* Modal Body */}
        <div className="p-gutter-lg flex flex-col gap-gutter-lg">
          {/* File Format */}
          <fieldset className="flex flex-col gap-gutter-sm">
            <legend className="font-label text-label-md text-ink mb-2">
              File Format
            </legend>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-gutter-sm">
              {[
                { value: 'xlsx' as ExportFormat, ext: '.xlsx', label: 'Excel Workbook' },
                { value: 'csv' as ExportFormat, ext: '.csv', label: 'Comma-Separated' },
                { value: 'tsv' as ExportFormat, ext: '.tsv', label: 'Tab-Separated' },
              ].map((item) => {
                const active = format === item.value;
                return (
                  <label
                    key={item.value}
                    className={`flex flex-col gap-gutter-xs p-3 rounded border cursor-pointer transition-colors duration-state-change ease-state-change ${
                      active
                        ? 'border-primary bg-primary-soft'
                        : 'border-line bg-surface hover:bg-surface-2'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-gutter-xs">
                      <span
                        className={`font-mono text-mono-md ${
                          active ? 'text-primary' : 'text-ink'
                        }`}
                      >
                        {item.ext}
                      </span>
                      <input
                        type="radio"
                        name="export-format"
                        value={item.value}
                        checked={active}
                        onChange={() => handleFormatChange(item.value)}
                        className="text-primary border-line focus:ring-primary accent-primary"
                      />
                    </div>
                    <span className="font-body text-body-sm text-ink-2">
                      {item.label}
                    </span>
                  </label>
                );
              })}
            </div>
          </fieldset>

          {/* Row Scope & Column Scope */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-gutter-md">
            <fieldset className="flex flex-col gap-gutter-sm">
              <legend className="font-label text-label-md text-ink mb-2">
                Row Scope
              </legend>
              <div className="flex flex-col gap-gutter-xs">
                <label className="flex items-center gap-gutter-sm px-3 py-2 rounded border border-line bg-surface hover:bg-surface-2 cursor-pointer">
                  <input
                    type="radio"
                    name="row-scope"
                    value="all"
                    checked={rowScope === 'all'}
                    onChange={() => setRowScope('all')}
                    className="text-primary border-line focus:ring-primary accent-primary"
                  />
                  <span className="font-body text-body-sm text-ink">
                    All orders ({allOrders.length.toLocaleString('en-US')})
                  </span>
                </label>

                <label className="flex items-center gap-gutter-sm px-3 py-2 rounded border border-line bg-surface hover:bg-surface-2 cursor-pointer">
                  <input
                    type="radio"
                    name="row-scope"
                    value="filtered"
                    checked={rowScope === 'filtered'}
                    onChange={() => setRowScope('filtered')}
                    className="text-primary border-line focus:ring-primary accent-primary"
                  />
                  <span className="font-body text-body-sm text-ink">
                    Filtered view ({filteredOrders.length.toLocaleString('en-US')})
                  </span>
                </label>

                <label
                  className={`flex items-center gap-gutter-sm px-3 py-2 rounded border border-line ${
                    selectedOrders.length === 0
                      ? 'bg-surface-2 cursor-not-allowed'
                      : 'bg-surface hover:bg-surface-2 cursor-pointer'
                  }`}
                >
                  <input
                    type="radio"
                    name="row-scope"
                    value="selected"
                    checked={rowScope === 'selected'}
                    disabled={selectedOrders.length === 0}
                    onChange={() => setRowScope('selected')}
                    className="text-primary border-line focus:ring-primary accent-primary disabled:opacity-60"
                  />
                  <span
                    className={`font-body text-body-sm ${
                      selectedOrders.length === 0 ? 'text-ink-2' : 'text-ink'
                    }`}
                  >
                    Selected rows ({selectedOrders.length.toLocaleString('en-US')})
                  </span>
                </label>
              </div>
            </fieldset>

            <fieldset className="flex flex-col gap-gutter-sm">
              <legend className="font-label text-label-md text-ink mb-2">
                Columns
              </legend>
              <div className="flex flex-col gap-gutter-xs">
                <label className="flex items-center gap-gutter-sm px-3 py-2 rounded border border-line bg-surface hover:bg-surface-2 cursor-pointer">
                  <input
                    type="radio"
                    name="col-scope"
                    value="visible"
                    checked={colScope === 'visible'}
                    onChange={() => setColScope('visible')}
                    className="text-primary border-line focus:ring-primary accent-primary"
                  />
                  <span className="font-body text-body-sm text-ink">
                    Visible columns ({visibleColumns.length})
                  </span>
                </label>

                <label className="flex items-center gap-gutter-sm px-3 py-2 rounded border border-line bg-surface hover:bg-surface-2 cursor-pointer">
                  <input
                    type="radio"
                    name="col-scope"
                    value="all"
                    checked={colScope === 'all'}
                    onChange={() => setColScope('all')}
                    className="text-primary border-line focus:ring-primary accent-primary"
                  />
                  <span className="font-body text-body-sm text-ink">
                    All {columns.length} columns
                  </span>
                </label>
              </div>
            </fieldset>
          </div>

          {/* File Name & Summary Option */}
          <div className="flex flex-col gap-gutter-sm">
            <label
              htmlFor="export-filename-input"
              className="font-label text-label-md text-ink"
            >
              File Name
            </label>
            <input
              id="export-filename-input"
              type="text"
              value={filename}
              onChange={(e) => {
                setIsFilenameManuallyEdited(true);
                setFilename(e.target.value);
              }}
              className="w-full px-3 py-2 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:ring-1 focus:ring-primary focus:outline-none"
            />
            <label className="inline-flex items-center gap-gutter-sm cursor-pointer pt-1">
              <input
                type="checkbox"
                checked={includeSummary}
                onChange={(e) => setIncludeSummary(e.target.checked)}
                className="w-4 h-4 rounded-sm border-line text-primary focus:ring-primary accent-primary"
              />
              <span className="font-body text-body-sm text-ink-2">
                Include summary totals row (Total Package, Amount, Transferred, COD)
              </span>
            </label>
            <label className="inline-flex items-center gap-gutter-sm cursor-pointer">
              <input
                type="checkbox"
                checked={convertToGoogleSheet}
                onChange={(e) => setConvertToGoogleSheet(e.target.checked)}
                className="w-4 h-4 rounded-sm border-line text-primary focus:ring-primary accent-primary"
              />
              <span className="font-body text-body-sm text-ink-2">
                Convert to Google Sheet when exporting to Google Drive
              </span>
            </label>
          </div>

          {driveError && (
            <div className="px-3.5 py-2.5 rounded border border-danger/35 bg-danger-soft text-danger font-body text-body-sm">
              {driveError}
            </div>
          )}

          {driveSuccess && (
            <div className="px-3.5 py-2.5 rounded border border-secondary/30 bg-surface-2 text-ink font-body text-body-sm flex flex-wrap items-center justify-between gap-2">
              <span>
                Saved <strong>{driveSuccess.name}</strong> to Google Drive.
              </span>
              {safeGoogleDriveUrl(driveSuccess.webViewLink) && (
                <a
                  href={safeGoogleDriveUrl(driveSuccess.webViewLink)!}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1 text-primary font-medium hover:underline"
                >
                  <span>Open in Drive</span>
                  <span className="material-symbols-outlined text-sm" aria-hidden="true">
                    open_in_new
                  </span>
                </a>
              )}
            </div>
          )}
        </div>

        {/* Modal Footer */}
        <footer className="px-gutter-lg py-gutter-md bg-surface-2 border-t border-line rounded-b-lg flex flex-wrap items-center justify-between gap-gutter-md">
          <span className="font-mono text-mono-sm text-ink-2 tabular-nums">
            Estimated size: {estimatedSize}
          </span>
          <div className="flex flex-wrap items-center gap-gutter-sm">
            <button
              type="button"
              onClick={onClose}
              className="inline-flex items-center justify-center px-3 py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="font-label text-label-md">Cancel</span>
            </button>
            <button
              id="export-to-drive-modal-btn"
              type="button"
              disabled={isUploadingDrive || targetRows.length === 0 || targetColumns.length === 0}
              onClick={() => void handleExportToDrive()}
              className="inline-flex items-center justify-center gap-gutter-xs px-3 py-1.5 rounded bg-secondary text-on-secondary hover:bg-ink disabled:opacity-50 disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="material-symbols-outlined text-lg" aria-hidden="true">
                {isUploadingDrive ? 'progress_activity' : 'cloud_upload'}
              </span>
              <span className="font-label text-label-md">
                {isUploadingDrive ? 'Uploading...' : 'Export to Google Drive'}
              </span>
            </button>
            <button
              type="button"
              disabled={targetRows.length === 0 || targetColumns.length === 0}
              onClick={handleExport}
              className="inline-flex items-center justify-center gap-gutter-xs px-3 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover disabled:opacity-50 disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary focus-visible:ring-offset-2 transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="material-symbols-outlined text-lg" aria-hidden="true">
                download
              </span>
              <span className="font-label text-label-md">Export File</span>
            </button>
          </div>
        </footer>
      </section>
    </div>
  );
};
