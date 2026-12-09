import React, { useCallback, useEffect, useState } from 'react';
import { GoogleSignInButton } from '@/src/components/GoogleSignInButton';
import {
  clearDriveAccessToken,
  getDriveAccessToken,
  trySilentDriveReconnect,
} from '@/src/firebase';
import {
  COL_CUSTOMER_NAME,
  COL_DATE,
  COL_DESCRIPTION,
  COL_FB_NAME,
  COL_ORDER_NO,
  COL_TELEPHONE,
  COL_TOTAL,
  COL_TRANSFERRED,
  OrderRow,
} from '@/src/types/orders';
import {
  downloadDriveSpreadsheetRows,
  DriveAuthError,
  DriveFileItem,
  formatDriveFileSize,
  getDriveFileKindLabel,
  listDriveSpreadsheetFiles,
  safeGoogleDriveUrl,
} from '@/src/utils/googleDriveUtils';

interface GoogleDriveModalProps {
  isOpen: boolean;
  userEmail: string | null;
  isAutoConnecting?: boolean;
  onClose: () => void;
  onConnectDrive: (forceAccountSelect?: boolean) => Promise<string | null>;
  onImportDriveRows: (file: DriveFileItem, rows: OrderRow[]) => Promise<void>;
}

export const GoogleDriveModal: React.FC<GoogleDriveModalProps> = ({
  isOpen,
  userEmail,
  isAutoConnecting = false,
  onClose,
  onConnectDrive,
  onImportDriveRows,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [dateQuery, setDateQuery] = useState('');
  const [files, setFiles] = useState<DriveFileItem[]>([]);
  const [isLoadingFiles, setIsLoadingFiles] = useState(false);
  const [needsAuth, setNeedsAuth] = useState(false);
  const [isConnecting, setIsConnecting] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const [loadingFileId, setLoadingFileId] = useState<string | null>(null);
  const [previewState, setPreviewState] = useState<{
    file: DriveFileItem;
    rows: OrderRow[];
  } | null>(null);

  const loadFiles = useCallback(async (queryText: string = '', dateText: string = '') => {
    const token = getDriveAccessToken();
    if (!token) {
      setNeedsAuth(true);
      setFiles([]);
      return;
    }

    setIsLoadingFiles(true);
    setErrorMessage(null);
    setNeedsAuth(false);
    try {
      const list = await listDriveSpreadsheetFiles(token, queryText, dateText);
      setFiles(list);
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearDriveAccessToken();
        const refreshed = await trySilentDriveReconnect();
        if (refreshed) {
          try {
            const list = await listDriveSpreadsheetFiles(refreshed, queryText, dateText);
            setFiles(list);
            return;
          } catch {
            // Fall through to auth prompt below
          }
        }
        setNeedsAuth(true);
        setFiles([]);
      } else {
        setErrorMessage(
          err instanceof Error ? err.message : 'Unable to load files from Google Drive.'
        );
      }
    } finally {
      setIsLoadingFiles(false);
    }
  }, []);

  useEffect(() => {
    if (!isOpen) return;
    setPreviewState(null);
    setErrorMessage(null);
  }, [isOpen]);

  useEffect(() => {
    if (!isOpen) return;
    const token = getDriveAccessToken();
    if (token) {
      setNeedsAuth(false);
      void loadFiles(searchQuery, dateQuery);
      return;
    }
    if (isAutoConnecting) {
      setNeedsAuth(false);
      return;
    }
    setNeedsAuth(true);
    setFiles([]);
  }, [isOpen, isAutoConnecting, loadFiles]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', handleKey);
    return () => document.removeEventListener('keydown', handleKey);
  }, [isOpen, onClose]);

  if (!isOpen) return null;

  const handleSignInAndLoad = async (forceAccountSelect = false) => {
    setIsConnecting(true);
    setErrorMessage(null);
    try {
      const token = await onConnectDrive(forceAccountSelect);
      if (token) {
        setNeedsAuth(false);
        await loadFiles(searchQuery, dateQuery);
      } else {
        setNeedsAuth(true);
        setErrorMessage('Google Drive permission was not granted. Please try again.');
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Google Sign-In failed.';
      if (!msg.includes('popup-closed-by-user')) {
        setErrorMessage(msg);
      }
    } finally {
      setIsConnecting(false);
    }
  };

  const handlePreviewFile = async (file: DriveFileItem) => {
    const token = getDriveAccessToken();
    if (!token) {
      setNeedsAuth(true);
      return;
    }
    setLoadingFileId(file.id);
    setErrorMessage(null);
    try {
      const rows = await downloadDriveSpreadsheetRows(token, file);
      setPreviewState({ file, rows });
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearDriveAccessToken();
        const refreshed = await trySilentDriveReconnect();
        if (refreshed) {
          try {
            const rows = await downloadDriveSpreadsheetRows(refreshed, file);
            setPreviewState({ file, rows });
            return;
          } catch {
            // Fall through to auth prompt
          }
        }
        setNeedsAuth(true);
      } else {
        setErrorMessage(
          err instanceof Error ? err.message : `Failed to preview "${file.name}".`
        );
      }
    } finally {
      setLoadingFileId(null);
    }
  };

  const handleLoadIntoApp = async (file: DriveFileItem, preloadedRows?: OrderRow[]) => {
    const token = getDriveAccessToken();
    if (!token) {
      setNeedsAuth(true);
      return;
    }
    setLoadingFileId(file.id);
    setErrorMessage(null);
    try {
      const rows = preloadedRows ?? (await downloadDriveSpreadsheetRows(token, file));
      if (rows.length === 0) {
        setErrorMessage(`"${file.name}" has no data rows to load.`);
        return;
      }
      await onImportDriveRows(file, rows);
      onClose();
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearDriveAccessToken();
        const refreshed = await trySilentDriveReconnect();
        if (refreshed) {
          try {
            const rows =
              preloadedRows ?? (await downloadDriveSpreadsheetRows(refreshed, file));
            if (rows.length === 0) {
              setErrorMessage(`"${file.name}" has no data rows to load.`);
              return;
            }
            await onImportDriveRows(file, rows);
            onClose();
            return;
          } catch {
            // Fall through to auth prompt
          }
        }
        setNeedsAuth(true);
      } else {
        setErrorMessage(
          err instanceof Error ? err.message : `Failed to load "${file.name}".`
        );
      }
    } finally {
      setLoadingFileId(null);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-page-margin">
      <div
        aria-hidden="true"
        onClick={onClose}
        className="fixed inset-0 bg-ink/45 backdrop-blur-[1px]"
      />

      <section
        role="dialog"
        aria-modal="true"
        aria-labelledby="drive-modal-title"
        className="relative z-10 w-full max-w-4xl bg-surface border border-line rounded-lg shadow-xl flex flex-col max-h-[88vh] overflow-hidden"
      >
        {/* Header */}
        <header className="px-5 py-4 border-b border-line flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <span className="material-symbols-outlined text-2xl text-primary" aria-hidden="true">
              add_to_drive
            </span>
            <div>
              <h1 id="drive-modal-title" className="font-heading text-heading-sm text-ink">
                Google Drive Files
              </h1>
              <p className="font-body text-xs text-ink-2">
                {userEmail && !needsAuth
                  ? `Select a file from ${userEmail} to show exported orders back in the table`
                  : 'Restore previously exported Excel or Google Sheets files from Google Drive into the table'}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              aria-label="Close modal"
              className="inline-flex items-center justify-center w-8 h-8 rounded bg-surface text-ink-2 border border-line hover:bg-surface-2 hover:text-ink"
            >
              <span className="material-symbols-outlined text-lg" aria-hidden="true">
                close
              </span>
            </button>
          </div>
        </header>

        {/* Body */}
        <div className="flex-1 min-h-0 overflow-y-auto p-5 flex flex-col gap-4">
          {errorMessage && (
            <div className="px-3.5 py-2.5 rounded border border-danger/35 bg-danger-soft text-danger font-body text-body-sm flex items-center justify-between gap-2">
              <span>{errorMessage}</span>
              <button
                type="button"
                onClick={() => setErrorMessage(null)}
                className="text-danger/80 hover:text-danger"
                aria-label="Dismiss error"
              >
                <span className="material-symbols-outlined text-base" aria-hidden="true">
                  close
                </span>
              </button>
            </div>
          )}

          {isAutoConnecting && !getDriveAccessToken() ? (
            <div className="py-12 px-4 border border-dashed border-line rounded-lg bg-surface-2/60 flex flex-col items-center text-center gap-3">
              <span
                className="material-symbols-outlined text-3xl text-primary animate-spin"
                aria-hidden="true"
              >
                progress_activity
              </span>
              <div className="max-w-md flex flex-col gap-1">
                <h2 className="font-heading text-heading-sm text-ink">
                  Connecting Google Drive...
                </h2>
                <p className="font-body text-body-sm text-ink-2">
                  {userEmail
                    ? `Checking saved session for ${userEmail}`
                    : 'Verifying your Google Drive session'}
                </p>
              </div>
            </div>
          ) : needsAuth ? (
            <div className="py-12 px-4 border border-dashed border-line rounded-lg bg-surface-2/60 flex flex-col items-center text-center gap-4">
              <span
                className="material-symbols-outlined text-4xl text-primary"
                aria-hidden="true"
              >
                cloud_sync
              </span>
              <div className="max-w-md flex flex-col gap-1">
                <h2 className="font-heading text-heading-sm text-ink">
                  {userEmail ? 'Reconnect Google Drive' : 'Connect Google Drive'}
                </h2>
                <p className="font-body text-body-sm text-ink-2">
                  {userEmail
                    ? `Signed in as ${userEmail}. Confirm once to load your Google Drive spreadsheets for this session.`
                    : 'Sign in with Google once to keep your account connected and access your Google Sheets, Excel, and CSV files from Google Drive.'}
                </p>
              </div>
              <div className="flex flex-col items-center gap-2">
                <GoogleSignInButton
                  onClick={() => void handleSignInAndLoad(false)}
                  disabled={isConnecting}
                  label={
                    isConnecting
                      ? 'Connecting...'
                      : userEmail
                        ? `Continue as ${userEmail}`
                        : 'Sign in with Google'
                  }
                />
                {userEmail && (
                  <button
                    type="button"
                    disabled={isConnecting}
                    onClick={() => void handleSignInAndLoad(true)}
                    className="font-body text-xs text-ink-2 hover:text-primary underline disabled:opacity-50"
                  >
                    Switch Google account
                  </button>
                )}
              </div>
            </div>
          ) : previewState ? (
            <div className="flex flex-col gap-3 min-h-0">
              <div className="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-line">
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setPreviewState(null)}
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-line bg-surface hover:bg-surface-2 text-xs font-medium text-ink"
                  >
                    <span className="material-symbols-outlined text-base" aria-hidden="true">
                      arrow_back
                    </span>
                    <span>Back to Drive list</span>
                  </button>
                  <span className="font-body text-body-sm font-semibold text-ink truncate max-w-xs sm:max-w-md">
                    {previewState.file.name}
                  </span>
                  <span className="font-mono text-xs text-ink-2 tabular-nums">
                    ({previewState.rows.length.toLocaleString('en-US')} rows)
                  </span>
                </div>

                <button
                  type="button"
                  disabled={loadingFileId === previewState.file.id || previewState.rows.length === 0}
                  onClick={() => void handleLoadIntoApp(previewState.file, previewState.rows)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover disabled:opacity-50 text-xs font-medium"
                >
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    table_view
                  </span>
                  <span>Show in Table</span>
                </button>
              </div>

              <div className="border border-line rounded-md overflow-auto max-h-[52vh]">
                <table className="w-full border-collapse text-left">
                  <thead className="bg-surface-2 border-b border-line sticky top-0">
                    <tr className="whitespace-nowrap">
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        #
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        Order No.
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        Date
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        Facebook Name
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        Customer
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        Telephone
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        Total
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink border-r border-line">
                        Transferred
                      </th>
                      <th className="px-3 py-2 font-label text-label-sm text-ink">
                        Description
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-line">
                    {previewState.rows.slice(0, 60).map((row, idx) => (
                      <tr key={idx} className="hover:bg-surface-2 whitespace-nowrap">
                        <td className="px-3 py-1.5 font-mono text-xs text-ink-2 border-r border-line">
                          {idx + 1}
                        </td>
                        <td className="px-3 py-1.5 font-mono text-xs text-ink font-medium border-r border-line">
                          {row[COL_ORDER_NO] || '—'}
                        </td>
                        <td className="px-3 py-1.5 font-mono text-xs text-ink-2 border-r border-line">
                          {row[COL_DATE] || '—'}
                        </td>
                        <td className="px-3 py-1.5 font-body text-xs text-ink border-r border-line">
                          {row[COL_FB_NAME] || '—'}
                        </td>
                        <td className="px-3 py-1.5 font-body text-xs text-ink-2 border-r border-line">
                          {row[COL_CUSTOMER_NAME] || '—'}
                        </td>
                        <td className="px-3 py-1.5 font-mono text-xs text-ink-2 border-r border-line">
                          {row[COL_TELEPHONE] || '—'}
                        </td>
                        <td className="px-3 py-1.5 font-mono text-xs text-ink border-r border-line">
                          {row[COL_TOTAL] || '—'}
                        </td>
                        <td className="px-3 py-1.5 font-mono text-xs text-ink-2 border-r border-line">
                          {row[COL_TRANSFERRED] || '—'}
                        </td>
                        <td className="px-3 py-1.5 font-body text-xs text-ink-2 max-w-[220px] truncate">
                          {row[COL_DESCRIPTION] || '—'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {previewState.rows.length > 60 && (
                <p className="font-mono text-xs text-ink-2">
                  Showing first 60 of {previewState.rows.length.toLocaleString('en-US')} rows.
                </p>
              )}
            </div>
          ) : (
            <>
              {/* Search & Refresh bar */}
              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  void loadFiles(searchQuery, dateQuery);
                }}
                className="flex flex-wrap items-center gap-2"
              >
                <div className="relative flex-1 min-w-[180px]">
                  <span
                    className="material-symbols-outlined text-ink-2 text-lg absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none"
                    aria-hidden="true"
                  >
                    search
                  </span>
                  <input
                    type="search"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Search spreadsheets in Google Drive..."
                    className="w-full pl-9 pr-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink placeholder:text-ink-2 focus:border-primary focus:outline-none"
                  />
                </div>
                <div className="flex items-center gap-1">
                  <div className="relative flex items-center">
                    <span
                      className="material-symbols-outlined text-ink-2 text-base absolute left-2.5 pointer-events-none"
                      aria-hidden="true"
                    >
                      calendar_today
                    </span>
                    <input
                      id="drive-date-filter-input"
                      type="date"
                      value={dateQuery}
                      onChange={(e) => {
                        const nextDate = e.target.value;
                        setDateQuery(nextDate);
                        void loadFiles(searchQuery, nextDate);
                      }}
                      aria-label="Search Drive files by date"
                      title="Filter Drive files by export or modified date"
                      className={`pl-8 pr-2.5 py-1.5 rounded border font-mono text-mono-sm focus:border-primary focus:outline-none ${
                        dateQuery
                          ? 'bg-primary-soft border-primary text-primary'
                          : 'bg-surface-2 border-line text-ink'
                      }`}
                    />
                  </div>
                  {dateQuery && (
                    <button
                      type="button"
                      onClick={() => {
                        setDateQuery('');
                        void loadFiles(searchQuery, '');
                      }}
                      aria-label="Clear date filter"
                      title="Clear date filter"
                      className="inline-flex items-center justify-center w-8 h-8 rounded bg-surface border border-line text-ink-2 hover:text-danger hover:bg-danger-soft transition-colors"
                    >
                      <span className="material-symbols-outlined text-base" aria-hidden="true">
                        close
                      </span>
                    </button>
                  )}
                </div>
                <button
                  type="submit"
                  disabled={isLoadingFiles}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded bg-secondary text-on-secondary hover:bg-primary disabled:opacity-50 text-xs font-medium transition-colors"
                >
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    search
                  </span>
                  <span>Search</span>
                </button>
                <button
                  type="button"
                  disabled={isLoadingFiles}
                  onClick={() => void loadFiles(searchQuery, dateQuery)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded bg-surface border border-line hover:bg-surface-2 disabled:opacity-50 text-xs font-medium text-ink"
                >
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    refresh
                  </span>
                  <span>Refresh</span>
                </button>
              </form>

              {/* Files List */}
              {isLoadingFiles ? (
                <div className="py-12 flex items-center justify-center gap-2 text-ink-2 font-body text-body-sm">
                  <span
                    className="material-symbols-outlined text-xl text-primary animate-spin"
                    aria-hidden="true"
                  >
                    progress_activity
                  </span>
                  <span>Loading files from Google Drive...</span>
                </div>
              ) : files.length === 0 ? (
                <div className="py-12 text-center border border-dashed border-line rounded-md text-ink-2 font-body text-body-sm">
                  No Google Sheets, Excel, or CSV files found in your Google Drive.
                </div>
              ) : (
                <div className="border border-line rounded-md divide-y divide-line overflow-hidden">
                  {files.map((file) => {
                    const isBusy = loadingFileId === file.id;
                    const safeUrl = safeGoogleDriveUrl(file.webViewLink);
                    const modified = file.modifiedTime
                      ? new Date(file.modifiedTime).toLocaleString()
                      : '';
                    return (
                      <div
                        key={file.id}
                        className="px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-3 hover:bg-surface-2/70 transition-colors"
                      >
                        <div className="min-w-0 flex-1 flex items-center gap-3">
                          <span
                            className="material-symbols-outlined text-xl text-primary shrink-0"
                            aria-hidden="true"
                          >
                            table_view
                          </span>
                          <div className="min-w-0">
                            <div className="font-body text-body-sm font-medium text-ink truncate">
                              {file.name}
                            </div>
                            <div className="flex flex-wrap items-center gap-2 font-mono text-[11px] text-ink-2">
                              <span className="px-1.5 py-0.5 rounded bg-surface-2 border border-line text-ink">
                                {getDriveFileKindLabel(file)}
                              </span>
                              <span>{formatDriveFileSize(file.size)}</span>
                              {modified && <span>· {modified}</span>}
                            </div>
                          </div>
                        </div>

                        <div className="flex items-center gap-1.5 shrink-0">
                          {safeUrl && (
                            <a
                              href={safeUrl}
                              target="_blank"
                              rel="noopener noreferrer"
                              title="Open in Google Drive"
                              className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-line bg-surface text-ink-2 hover:text-ink hover:bg-surface-2 text-xs font-medium"
                            >
                              <span
                                className="material-symbols-outlined text-sm"
                                aria-hidden="true"
                              >
                                open_in_new
                              </span>
                              <span className="hidden sm:inline">Open</span>
                            </a>
                          )}
                          <button
                            type="button"
                            disabled={isBusy}
                            onClick={() => void handlePreviewFile(file)}
                            title="Preview rows before restoring"
                            className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-line bg-surface text-ink hover:bg-surface-2 disabled:opacity-50 text-xs font-medium"
                          >
                            <span
                              className="material-symbols-outlined text-sm"
                              aria-hidden="true"
                            >
                              visibility
                            </span>
                            <span>Preview</span>
                          </button>
                          <button
                            type="button"
                            disabled={isBusy}
                            onClick={() => void handleLoadIntoApp(file)}
                            title="Restore exported orders from this file into the main table"
                            className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-primary text-on-primary hover:bg-primary-hover disabled:opacity-50 text-xs font-medium"
                          >
                            <span
                              className="material-symbols-outlined text-sm"
                              aria-hidden="true"
                            >
                              {isBusy ? 'progress_activity' : 'table_view'}
                            </span>
                            <span>{isBusy ? 'Restoring...' : 'Show in Table'}</span>
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </>
          )}
        </div>
      </section>
    </div>
  );
};
