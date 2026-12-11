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
import {
  blobToBase64,
  buildExcelCaption,
  detectTelegramChats,
  fetchTelegramStatus,
  sendExcelToTelegram,
  TelegramConfigStatus,
  TelegramDetectedChat,
  toExcelFilename,
} from '@/src/utils/telegramUtils';
import { clearDriveAccessToken, getDriveAccessToken } from '@/src/firebase';

const TELEGRAM_CHAT_ID_STORAGE_KEY = 'evaxvet_telegram_chat_id';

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
  onTelegramExportComplete?: (message: string) => void;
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
  onTelegramExportComplete,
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

  const [telegramChatId, setTelegramChatId] = useState<string>(() => {
    try {
      return window.localStorage.getItem(TELEGRAM_CHAT_ID_STORAGE_KEY) || '';
    } catch {
      return '';
    }
  });
  const [telegramStatus, setTelegramStatus] = useState<TelegramConfigStatus | null>(null);
  const [detectedChats, setDetectedChats] = useState<TelegramDetectedChat[]>([]);
  const [isDetectingChats, setIsDetectingChats] = useState(false);
  const [hasSearchedChats, setHasSearchedChats] = useState(false);
  const [isSendingTelegram, setIsSendingTelegram] = useState(false);
  const [telegramError, setTelegramError] = useState<string | null>(null);
  const [telegramNotice, setTelegramNotice] = useState<{
    message: string;
    showOpenTelegram?: boolean;
  } | null>(null);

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
      setTelegramError(null);
      setTelegramNotice(null);
      setDetectedChats([]);
      setHasSearchedChats(false);
      void fetchTelegramStatus()
        .then((status) => setTelegramStatus(status))
        .catch(() => {});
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

  const handleTelegramChatIdChange = (val: string) => {
    setTelegramChatId(val);
    try {
      window.localStorage.setItem(TELEGRAM_CHAT_ID_STORAGE_KEY, val);
    } catch {
      // Ignore storage errors
    }
  };

  const handleDetectTelegramChats = async () => {
    setTelegramError(null);
    setIsDetectingChats(true);
    try {
      const chats = await detectTelegramChats();
      setDetectedChats(chats);
      setHasSearchedChats(true);
      if (chats.length === 1 && !telegramChatId.trim()) {
        handleTelegramChatIdChange(chats[0].id);
      }
    } catch (err) {
      setTelegramError(
        err instanceof Error ? err.message : 'Failed to detect Telegram group chats.'
      );
    } finally {
      setIsDetectingChats(false);
    }
  };

  const handleExportExcelToTelegram = async () => {
    setTelegramError(null);
    setTelegramNotice(null);
    setIsSendingTelegram(true);
    try {
      const excelFilename = toExcelFilename(filename);
      const rawRows = targetRows.map((r) => r.cells);
      const { blob, mimeType, safeFilename } = buildExportBlob({
        rows: rawRows,
        columns: targetColumns,
        format: 'xlsx',
        filename: excelFilename,
        includeSummary,
      });
      const caption = buildExcelCaption(rawRows, safeFilename);

      const status =
        telegramStatus ?? (await fetchTelegramStatus().catch(() => ({ botConfigured: false, hasDefaultChatId: false })));
      setTelegramStatus(status);

      if (status.botConfigured) {
        const trimmedChatId = telegramChatId.trim();
        const fileBase64 = await blobToBase64(blob);
        const result = await sendExcelToTelegram({
          ...(trimmedChatId ? { chatId: trimmedChatId } : {}),
          filename: safeFilename,
          mimeType,
          fileBase64,
          caption,
        });
        const destLabel = result.chatTitle
          ? `Telegram group "${result.chatTitle}"`
          : 'Telegram group chat';
        const msg = `Sent ${safeFilename} to ${destLabel}.`;
        setTelegramNotice({ message: msg });
        onTelegramExportComplete?.(msg);
        return;
      }

      if (typeof navigator !== 'undefined' && typeof navigator.share === 'function') {
        const excelFile = new File([blob], safeFilename, { type: mimeType });
        const canShareFiles =
          typeof navigator.canShare === 'function' && navigator.canShare({ files: [excelFile] });
        if (canShareFiles) {
          try {
            await navigator.share({
              files: [excelFile],
              title: safeFilename,
              text: caption,
            });
            const msg = `Shared ${safeFilename} to Telegram.`;
            setTelegramNotice({ message: msg });
            onTelegramExportComplete?.(msg);
            return;
          } catch (shareErr) {
            if (shareErr instanceof Error && shareErr.name === 'AbortError') {
              return;
            }
          }
        }
      }

      exportOrdersFile({
        rows: rawRows,
        columns: targetColumns,
        format: 'xlsx',
        filename: safeFilename,
        includeSummary,
      });
      setTelegramNotice({
        message: `Downloaded ${safeFilename}. Open Telegram to send it to your group chat (or add TELEGRAM_BOT_TOKEN in Settings → Secrets for 1-click auto-send).`,
        showOpenTelegram: true,
      });
      onTelegramExportComplete?.(`Downloaded ${safeFilename} for Telegram.`);
    } catch (err) {
      setTelegramError(
        err instanceof Error ? err.message : 'Failed to export Excel file to Telegram.'
      );
    } finally {
      setIsSendingTelegram(false);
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

            {telegramStatus?.botConfigured && (
              <div className="pt-2 flex flex-col gap-1.5">
                <label
                  htmlFor="telegram-chat-id-input"
                  className="font-label text-label-sm text-ink"
                >
                  Telegram Group Chat ID
                  {telegramStatus.hasDefaultChatId
                    ? ' (optional — leave blank for default group)'
                    : ''}
                </label>
                <div className="flex items-center gap-2">
                  <input
                    id="telegram-chat-id-input"
                    type="text"
                    value={telegramChatId}
                    onChange={(e) => handleTelegramChatIdChange(e.target.value)}
                    placeholder={
                      telegramStatus.hasDefaultChatId
                        ? 'Using server default group (or enter -100...)'
                        : 'e.g. -1001234567890 or @groupusername'
                    }
                    className="flex-1 min-w-0 px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink placeholder:text-ink-2 focus:border-primary focus:ring-1 focus:ring-primary focus:outline-none"
                  />
                  <button
                    id="detect-telegram-chats-btn"
                    type="button"
                    disabled={isDetectingChats}
                    onClick={() => void handleDetectTelegramChats()}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-surface border border-line font-label text-xs text-ink hover:bg-surface-2 disabled:opacity-50 whitespace-nowrap shrink-0"
                    title="Auto-detect groups where your bot recently received a message"
                  >
                    <span
                      className={`material-symbols-outlined text-sm ${
                        isDetectingChats ? 'animate-spin' : ''
                      }`}
                      aria-hidden="true"
                    >
                      {isDetectingChats ? 'progress_activity' : 'search'}
                    </span>
                    <span>{isDetectingChats ? 'Detecting...' : 'Detect Groups'}</span>
                  </button>
                </div>

                {detectedChats.length > 0 && (
                  <div className="flex flex-wrap items-center gap-1.5 pt-0.5">
                    {detectedChats.map((chat) => {
                      const active = telegramChatId.trim() === chat.id;
                      return (
                        <button
                          key={chat.id}
                          type="button"
                          onClick={() => handleTelegramChatIdChange(chat.id)}
                          className={`px-2 py-1 rounded border text-xs font-body transition-colors ${
                            active
                              ? 'bg-secondary text-on-secondary border-secondary'
                              : 'bg-surface text-ink border-line hover:bg-surface-2'
                          }`}
                        >
                          {chat.title}{' '}
                          <span className="font-mono opacity-80">({chat.id})</span>
                        </button>
                      );
                    })}
                  </div>
                )}

                {hasSearchedChats && detectedChats.length === 0 && (
                  <p className="font-body text-xs text-ink-2">
                    No recent group messages found. Add your bot to the Telegram group, send any
                    message (e.g. <code className="font-mono text-ink">/start</code>) inside the
                    group, then click <strong>Detect Groups</strong> again.
                  </p>
                )}
              </div>
            )}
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

          {telegramError && (
            <div className="px-3.5 py-2.5 rounded border border-danger/35 bg-danger-soft text-danger font-body text-body-sm">
              {telegramError}
            </div>
          )}

          {telegramNotice && (
            <div className="px-3.5 py-2.5 rounded border border-accent/70 bg-surface-2 text-ink font-body text-body-sm flex flex-wrap items-center justify-between gap-2">
              <span className="flex-1 min-w-[200px]">{telegramNotice.message}</span>
              {telegramNotice.showOpenTelegram && (
                <a
                  href="https://t.me/"
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-secondary text-on-secondary font-label text-xs hover:bg-ink shrink-0"
                >
                  <span>Open Telegram</span>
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
              id="export-to-telegram-modal-btn"
              type="button"
              disabled={isSendingTelegram || targetRows.length === 0 || targetColumns.length === 0}
              onClick={() => void handleExportExcelToTelegram()}
              className="inline-flex items-center justify-center gap-gutter-xs px-3 py-1.5 rounded bg-accent text-on-accent font-semibold hover:bg-accent-hover disabled:opacity-50 disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span
                className={`material-symbols-outlined text-lg ${
                  isSendingTelegram ? 'animate-spin' : ''
                }`}
                aria-hidden="true"
              >
                {isSendingTelegram ? 'progress_activity' : 'send'}
              </span>
              <span className="font-label text-label-md font-semibold">
                {isSendingTelegram ? 'Sending...' : 'Export to Telegram'}
              </span>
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
                {isUploadingDrive ? 'Uploading...' : 'Export to Google'}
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
