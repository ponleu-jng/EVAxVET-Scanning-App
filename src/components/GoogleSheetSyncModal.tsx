import React, { useCallback, useEffect, useState } from 'react';
import { GoogleSignInButton } from '@/src/components/GoogleSignInButton';
import {
  clearDriveAccessToken,
  getDriveAccessToken,
  trySilentDriveReconnect,
} from '@/src/firebase';
import { ColumnConfig, OrderRecord, SheetSyncConfig } from '@/src/types/orders';
import {
  DriveAuthError,
  DriveFileItem,
  safeGoogleDriveUrl,
} from '@/src/utils/googleDriveUtils';
import {
  appendOrdersToGoogleSheet,
  createGoogleSheetForOrders,
  fetchSpreadsheetMetadata,
  listGoogleSheetsOnly,
} from '@/src/utils/googleSheetsUtils';

interface GoogleSheetSyncModalProps {
  isOpen: boolean;
  userEmail: string | null;
  isAutoConnecting?: boolean;
  config: SheetSyncConfig | null;
  syncedCount: number;
  sheetOrdersCount?: number;
  isLoadingSheetOrders?: boolean;
  onRefreshSheetOrders?: () => void;
  currentTableOrders: OrderRecord[];
  visibleColumns: ColumnConfig[];
  allColumns: ColumnConfig[];
  onClose: () => void;
  onConnectGoogle: (forceAccountSelect?: boolean) => Promise<string | null>;
  onSaveConfig: (nextConfig: SheetSyncConfig) => void;
  onDisableAutoSave: () => void;
  onManualSyncComplete: (appendedCount: number, skippedDuplicates: number) => void;
}

export const GoogleSheetSyncModal: React.FC<GoogleSheetSyncModalProps> = ({
  isOpen,
  userEmail,
  isAutoConnecting = false,
  config,
  syncedCount,
  sheetOrdersCount,
  isLoadingSheetOrders = false,
  onRefreshSheetOrders,
  currentTableOrders,
  visibleColumns,
  allColumns,
  onClose,
  onConnectGoogle,
  onSaveConfig,
  onDisableAutoSave,
  onManualSyncComplete,
}) => {
  const [needsAuth, setNeedsAuth] = useState(false);
  const [isConnecting, setIsConnecting] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const [sheets, setSheets] = useState<DriveFileItem[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [isLoadingSheets, setIsLoadingSheets] = useState(false);

  const [newSheetTitle, setNewSheetTitle] = useState('EVAxVET Daily Scans (Master)');
  const [isCreating, setIsCreating] = useState(false);

  const [pendingTarget, setPendingTarget] = useState<{
    spreadsheetId: string;
    spreadsheetTitle: string;
    spreadsheetUrl?: string;
    sheetNames: string[];
    selectedTab: string;
    includeMissing: boolean;
    saveAllColumns: boolean;
  } | null>(null);
  const [isLoadingTabs, setIsLoadingTabs] = useState(false);
  const [confirmSyncNow, setConfirmSyncNow] = useState(false);
  const [isSyncingNow, setIsSyncingNow] = useState(false);

  const loadSheets = useCallback(async (queryText: string = '') => {
    const token = getDriveAccessToken();
    if (!token) {
      setNeedsAuth(true);
      setSheets([]);
      return;
    }

    setIsLoadingSheets(true);
    setErrorMessage(null);
    setNeedsAuth(false);
    try {
      const list = await listGoogleSheetsOnly(token, queryText);
      setSheets(list);
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearDriveAccessToken();
        const refreshed = await trySilentDriveReconnect();
        if (refreshed) {
          try {
            const list = await listGoogleSheetsOnly(refreshed, queryText);
            setSheets(list);
            return;
          } catch {
            // Fall through
          }
        }
        setNeedsAuth(true);
        setSheets([]);
      } else {
        setErrorMessage(
          err instanceof Error ? err.message : 'Unable to load Google Sheets from Drive.'
        );
      }
    } finally {
      setIsLoadingSheets(false);
    }
  }, []);

  useEffect(() => {
    if (!isOpen) return;
    setErrorMessage(null);
    setPendingTarget(null);
    setConfirmSyncNow(false);
    setNewSheetTitle('EVAxVET Daily Scans (Master)');
  }, [isOpen]);

  useEffect(() => {
    if (!isOpen) return;
    const token = getDriveAccessToken();
    if (token) {
      setNeedsAuth(false);
      void loadSheets('');
      return;
    }
    if (isAutoConnecting) {
      setNeedsAuth(false);
      return;
    }
    setNeedsAuth(true);
    setSheets([]);
  }, [isOpen, isAutoConnecting, loadSheets]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', handleKey);
    return () => document.removeEventListener('keydown', handleKey);
  }, [isOpen, onClose]);

  if (!isOpen) return null;

  const handleConnect = async (forceAccountSelect = false) => {
    setIsConnecting(true);
    setErrorMessage(null);
    try {
      const token = await onConnectGoogle(forceAccountSelect);
      if (token) {
        setNeedsAuth(false);
        await loadSheets(searchQuery);
      } else {
        setNeedsAuth(true);
        setErrorMessage('Google Sheets permission was not granted. Please try again.');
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

  const handleCreateNewSheet = async (e: React.FormEvent) => {
    e.preventDefault();
    const token = getDriveAccessToken();
    if (!token) {
      setNeedsAuth(true);
      return;
    }
    setIsCreating(true);
    setErrorMessage(null);
    try {
      const created = await createGoogleSheetForOrders(token, {
        title: newSheetTitle,
        tabName: 'Orders',
        columns: allColumns,
      });
      setPendingTarget({
        spreadsheetId: created.spreadsheetId,
        spreadsheetTitle: created.title,
        spreadsheetUrl: created.spreadsheetUrl,
        sheetNames: created.sheetNames,
        selectedTab: created.sheetNames[0] || 'Orders',
        includeMissing: config?.includeMissing ?? false,
        saveAllColumns: config?.saveAllColumns ?? true,
      });
      await loadSheets(searchQuery);
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearDriveAccessToken();
        setNeedsAuth(true);
      } else {
        setErrorMessage(
          err instanceof Error ? err.message : 'Failed to create Google Sheet.'
        );
      }
    } finally {
      setIsCreating(false);
    }
  };

  const handleSelectExistingSheet = async (file: DriveFileItem) => {
    const token = getDriveAccessToken();
    if (!token) {
      setNeedsAuth(true);
      return;
    }
    setIsLoadingTabs(true);
    setErrorMessage(null);
    try {
      const meta = await fetchSpreadsheetMetadata(token, file.id);
      if (meta.sheetNames.length === 0) {
        setErrorMessage(`"${meta.title}" does not have any visible sheet tabs.`);
        return;
      }
      setPendingTarget({
        spreadsheetId: meta.spreadsheetId,
        spreadsheetTitle: meta.title,
        spreadsheetUrl: meta.spreadsheetUrl ?? safeGoogleDriveUrl(file.webViewLink) ?? undefined,
        sheetNames: meta.sheetNames,
        selectedTab: meta.sheetNames[0],
        includeMissing: config?.includeMissing ?? false,
        saveAllColumns: config?.saveAllColumns ?? true,
      });
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearDriveAccessToken();
        setNeedsAuth(true);
      } else {
        setErrorMessage(
          err instanceof Error ? err.message : `Failed to open "${file.name}".`
        );
      }
    } finally {
      setIsLoadingTabs(false);
    }
  };

  const handleConfirmEnableAutoSave = () => {
    if (!pendingTarget) return;
    onSaveConfig({
      enabled: true,
      spreadsheetId: pendingTarget.spreadsheetId,
      spreadsheetTitle: pendingTarget.spreadsheetTitle,
      spreadsheetUrl: pendingTarget.spreadsheetUrl,
      sheetName: pendingTarget.selectedTab,
      includeMissing: pendingTarget.includeMissing,
      saveAllColumns: pendingTarget.saveAllColumns,
    });
    setPendingTarget(null);
  };

  const handleExecuteSyncNow = async () => {
    if (!config) return;
    const token = getDriveAccessToken();
    if (!token) {
      setNeedsAuth(true);
      return;
    }
    const rowsToSync = config.includeMissing
      ? currentTableOrders
      : currentTableOrders.filter((r) => !r.isMissing);

    if (rowsToSync.length === 0) {
      setConfirmSyncNow(false);
      setErrorMessage('There are no matching orders in the table right now to save.');
      return;
    }

    const columnsToUse = config.saveAllColumns !== false ? allColumns : visibleColumns;

    setIsSyncingNow(true);
    setErrorMessage(null);
    try {
      const res = await appendOrdersToGoogleSheet(token, {
        spreadsheetId: config.spreadsheetId,
        sheetName: config.sheetName,
        columns: columnsToUse,
        records: rowsToSync,
        deduplicateByOrderNo: true,
      });
      setConfirmSyncNow(false);
      onManualSyncComplete(res.appendedCount, res.skippedDuplicates);
    } catch (err) {
      if (err instanceof DriveAuthError) {
        clearDriveAccessToken();
        setNeedsAuth(true);
      } else {
        setErrorMessage(
          err instanceof Error ? err.message : 'Failed to append orders to Google Sheet.'
        );
      }
    } finally {
      setIsSyncingNow(false);
    }
  };

  const activeUrl = safeGoogleDriveUrl(config?.spreadsheetUrl);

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
        aria-labelledby="sheet-sync-modal-title"
        className="relative z-10 w-full max-w-2xl bg-surface border border-line rounded-lg shadow-xl flex flex-col max-h-[88vh] overflow-hidden"
      >
        {/* Header */}
        <header className="px-5 py-4 border-b border-line flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <span className="material-symbols-outlined text-2xl text-primary" aria-hidden="true">
              sync
            </span>
            <div>
              <h1 id="sheet-sync-modal-title" className="font-heading text-heading-sm text-ink">
                Auto-Save to Google Sheet
              </h1>
              <p className="font-body text-xs text-ink-2">
                Save every day&apos;s scanned orders continuously into one Google Sheet and search them anytime
              </p>
            </div>
          </div>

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
        </header>

        {/* Body */}
        <div className="flex-1 min-h-0 overflow-y-auto p-5 flex flex-col gap-4">
          {errorMessage && (
            <div className="px-3.5 py-2.5 rounded border border-danger/35 bg-danger-soft text-danger font-body text-body-sm flex items-center justify-between gap-2">
              <span>{errorMessage}</span>
              <button
                type="button"
                onClick={() => setErrorMessage(null)}
                aria-label="Dismiss error"
                className="text-danger/80 hover:text-danger"
              >
                <span className="material-symbols-outlined text-base" aria-hidden="true">
                  close
                </span>
              </button>
            </div>
          )}

          {/* Active Auto-Save Status Card */}
          {config?.enabled && (
            <div className="p-4 rounded-lg border border-primary/40 bg-primary-soft/50 flex flex-col gap-3">
              <div className="flex flex-wrap items-start justify-between gap-2">
                <div className="flex items-start gap-2.5">
                  <span
                    className="material-symbols-outlined text-xl text-primary mt-0.5"
                    aria-hidden="true"
                  >
                    check_circle
                  </span>
                  <div>
                    <div className="font-label text-label-md text-ink flex items-center gap-2">
                      <span>Auto-Save Active</span>
                      <span className="px-1.5 py-0.5 rounded bg-primary text-on-primary font-mono text-[11px]">
                        ON
                      </span>
                    </div>
                    <div className="font-body text-body-sm text-ink mt-0.5">
                      Sheet: <strong>{config.spreadsheetTitle}</strong> (Tab:{' '}
                      <span className="font-mono">{config.sheetName}</span>)
                    </div>
                    <div className="font-mono text-xs text-ink-2 mt-0.5">
                      {needsAuth
                        ? 'Google sign-in needed below to resume auto-saving and search in this session.'
                        : `${syncedCount} auto-saved this session${
                            sheetOrdersCount !== undefined
                              ? ` · ${sheetOrdersCount.toLocaleString('en-US')} total in Sheet`
                              : ''
                          }`}
                    </div>
                  </div>
                </div>

                <div className="flex items-center gap-2 shrink-0">
                  {!needsAuth && onRefreshSheetOrders && (
                    <button
                      type="button"
                      disabled={isLoadingSheetOrders}
                      onClick={onRefreshSheetOrders}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-line bg-surface text-ink hover:bg-surface-2 disabled:opacity-50 text-xs font-medium"
                    >
                      <span
                        className={`material-symbols-outlined text-sm ${
                          isLoadingSheetOrders ? 'animate-spin' : ''
                        }`}
                        aria-hidden="true"
                      >
                        refresh
                      </span>
                      <span>{isLoadingSheetOrders ? 'Loading...' : 'Refresh from Sheet'}</span>
                    </button>
                  )}
                  {activeUrl && (
                    <a
                      href={activeUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-line bg-surface text-ink hover:bg-surface-2 text-xs font-medium"
                    >
                      <span className="material-symbols-outlined text-sm" aria-hidden="true">
                        open_in_new
                      </span>
                      <span>Open Sheet</span>
                    </a>
                  )}
                </div>
              </div>

              {!needsAuth && (
                <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-primary/20">
                  <div className="flex flex-col gap-1.5">
                    <label className="inline-flex items-center gap-2 cursor-pointer text-xs text-ink">
                      <input
                        type="checkbox"
                        checked={config.saveAllColumns !== false}
                        onChange={(e) =>
                          onSaveConfig({
                            ...config,
                            saveAllColumns: e.target.checked,
                          })
                        }
                        className="w-4 h-4 rounded-sm border-line text-primary accent-primary"
                      />
                      <span>Save all {allColumns.length} columns (recommended for search)</span>
                    </label>
                    <label className="inline-flex items-center gap-2 cursor-pointer text-xs text-ink">
                      <input
                        type="checkbox"
                        checked={config.includeMissing}
                        onChange={(e) =>
                          onSaveConfig({
                            ...config,
                            includeMissing: e.target.checked,
                          })
                        }
                        className="w-4 h-4 rounded-sm border-line text-primary accent-primary"
                      />
                      <span>Also save &quot;No data in Excel&quot; scans</span>
                    </label>
                  </div>

                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      disabled={currentTableOrders.length === 0 || isSyncingNow}
                      onClick={() => setConfirmSyncNow(true)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded bg-surface border border-line hover:bg-surface-2 disabled:opacity-50 text-xs font-medium text-ink"
                    >
                      <span className="material-symbols-outlined text-sm" aria-hidden="true">
                        upload
                      </span>
                      <span>Sync Table Orders ({currentTableOrders.length})</span>
                    </button>
                    <button
                      type="button"
                      onClick={onDisableAutoSave}
                      className="inline-flex items-center gap-1 px-3 py-1.5 rounded bg-surface border border-danger/40 text-danger hover:bg-danger hover:text-on-danger text-xs font-medium transition-colors"
                    >
                      <span>Turn Off</span>
                    </button>
                  </div>
                </div>
              )}

              {/* Explicit Confirmation Dialog for Manual Bulk Sync */}
              {confirmSyncNow && !needsAuth && (
                <div className="p-3 rounded-md bg-surface border border-line flex flex-col gap-2">
                  <div className="font-label text-label-md text-ink">
                    Confirm Sync to Google Sheet?
                  </div>
                  <p className="font-body text-xs text-ink-2">
                    Append up to{' '}
                    <strong>
                      {(config.includeMissing
                        ? currentTableOrders
                        : currentTableOrders.filter((r) => !r.isMissing)
                      ).length}
                    </strong>{' '}
                    order row(s) from your current table to{' '}
                    <strong>{config.spreadsheetTitle}</strong> (Tab:{' '}
                    <span className="font-mono">{config.sheetName}</span>). Orders already present
                    in the sheet will be skipped automatically.
                  </p>
                  <div className="flex items-center justify-end gap-2">
                    <button
                      type="button"
                      disabled={isSyncingNow}
                      onClick={() => setConfirmSyncNow(false)}
                      className="px-3 py-1 rounded border border-line bg-surface text-xs font-medium text-ink hover:bg-surface-2"
                    >
                      Cancel
                    </button>
                    <button
                      type="button"
                      disabled={isSyncingNow}
                      onClick={() => void handleExecuteSyncNow()}
                      className="px-3 py-1 rounded bg-primary text-on-primary hover:bg-primary-hover disabled:opacity-50 text-xs font-medium"
                    >
                      {isSyncingNow ? 'Syncing...' : 'Confirm & Append Rows'}
                    </button>
                  </div>
                </div>
              )}
            </div>
          )}

          {isAutoConnecting && !getDriveAccessToken() ? (
            <div className="py-10 px-4 border border-dashed border-line rounded-lg bg-surface-2/60 flex flex-col items-center text-center gap-3">
              <span
                className="material-symbols-outlined text-3xl text-primary animate-spin"
                aria-hidden="true"
              >
                progress_activity
              </span>
              <div className="max-w-md flex flex-col gap-1">
                <h2 className="font-heading text-heading-sm text-ink">
                  Connecting Google Sheets...
                </h2>
                <p className="font-body text-body-sm text-ink-2">
                  {userEmail
                    ? `Checking saved session for ${userEmail}`
                    : 'Verifying your Google Sheets session'}
                </p>
              </div>
            </div>
          ) : needsAuth ? (
            <div className="py-10 px-4 border border-dashed border-line rounded-lg bg-surface-2/60 flex flex-col items-center text-center gap-4">
              <span
                className="material-symbols-outlined text-4xl text-primary"
                aria-hidden="true"
              >
                add_to_drive
              </span>
              <div className="max-w-md flex flex-col gap-1">
                <h2 className="font-heading text-heading-sm text-ink">
                  {userEmail ? 'Reconnect Google Sheets' : 'Connect Google Sheets'}
                </h2>
                <p className="font-body text-body-sm text-ink-2">
                  {userEmail
                    ? `Signed in as ${userEmail}. Confirm once to refresh Google Sheets access for this session.`
                    : 'Sign in with Google to save daily scanned orders to one continuous Google Sheet and search them anytime.'}
                </p>
              </div>
              <div className="flex flex-col items-center gap-2">
                <GoogleSignInButton
                  onClick={() => void handleConnect(false)}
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
                    onClick={() => void handleConnect(true)}
                    className="font-body text-xs text-ink-2 hover:text-primary underline disabled:opacity-50"
                  >
                    Switch Google account
                  </button>
                )}
              </div>
            </div>
          ) : pendingTarget ? (
            /* Explicit Confirmation Step before enabling Auto-Save */
            <div className="p-4 rounded-lg border border-line bg-surface-2/50 flex flex-col gap-4">
              <div className="flex items-center justify-between gap-2">
                <h2 className="font-heading text-heading-sm text-ink">
                  Confirm Google Sheet Auto-Save
                </h2>
                <button
                  type="button"
                  onClick={() => setPendingTarget(null)}
                  className="text-xs font-medium text-ink-2 hover:text-ink underline"
                >
                  Change Sheet
                </button>
              </div>

              <div className="p-3 rounded bg-surface border border-line flex flex-col gap-2.5">
                <div className="flex items-center justify-between gap-2 text-xs">
                  <span className="text-ink-2">Target Spreadsheet:</span>
                  <span className="font-semibold text-ink truncate max-w-xs">
                    {pendingTarget.spreadsheetTitle}
                  </span>
                </div>

                <div className="flex items-center justify-between gap-2 text-xs">
                  <label htmlFor="sheet-tab-select" className="text-ink-2">
                    Target Tab:
                  </label>
                  <select
                    id="sheet-tab-select"
                    value={pendingTarget.selectedTab}
                    onChange={(e) =>
                      setPendingTarget((prev) =>
                        prev ? { ...prev, selectedTab: e.target.value } : null
                      )
                    }
                    className="px-2.5 py-1 rounded bg-surface-2 border border-line font-mono text-xs text-ink focus:border-primary focus:outline-none"
                  >
                    {pendingTarget.sheetNames.map((name) => (
                      <option key={name} value={name}>
                        {name}
                      </option>
                    ))}
                  </select>
                </div>

                <label className="inline-flex items-center gap-2 cursor-pointer text-xs text-ink pt-1 border-t border-line/60">
                  <input
                    type="checkbox"
                    checked={pendingTarget.saveAllColumns}
                    onChange={(e) =>
                      setPendingTarget((prev) =>
                        prev ? { ...prev, saveAllColumns: e.target.checked } : null
                      )
                    }
                    className="w-4 h-4 rounded-sm border-line text-primary accent-primary"
                  />
                  <span>Save all {allColumns.length} columns (recommended for search)</span>
                </label>

                <label className="inline-flex items-center gap-2 cursor-pointer text-xs text-ink pt-1 border-t border-line/60">
                  <input
                    type="checkbox"
                    checked={pendingTarget.includeMissing}
                    onChange={(e) =>
                      setPendingTarget((prev) =>
                        prev ? { ...prev, includeMissing: e.target.checked } : null
                      )
                    }
                    className="w-4 h-4 rounded-sm border-line text-primary accent-primary"
                  />
                  <span>Also save &quot;No data in Excel&quot; scans</span>
                </label>
              </div>

              <p className="font-body text-xs text-ink-2">
                With your confirmation, every new order scanned or pulled each day will be appended
                to <strong>{pendingTarget.spreadsheetTitle}</strong> (Tab:{' '}
                <span className="font-mono">{pendingTarget.selectedTab}</span>) without overwriting
                past days, and searching will pull saved rows directly from this Google Sheet.
              </p>

              <div className="flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setPendingTarget(null)}
                  className="px-3.5 py-1.5 rounded border border-line bg-surface hover:bg-surface-2 text-xs font-medium text-ink"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleConfirmEnableAutoSave}
                  className="inline-flex items-center gap-1.5 px-4 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover text-xs font-medium"
                >
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    check
                  </span>
                  <span>Confirm &amp; Enable Auto-Save</span>
                </button>
              </div>
            </div>
          ) : (
            <>
              {/* Option 1: Create New Sheet */}
              <form
                onSubmit={(e) => void handleCreateNewSheet(e)}
                className="p-3.5 rounded-md border border-line bg-surface-2/40 flex flex-col gap-2"
              >
                <label
                  htmlFor="new-sheet-title"
                  className="font-label text-label-md text-ink"
                >
                  Create a New Google Sheet for Scans
                </label>
                <div className="flex flex-wrap items-center gap-2">
                  <input
                    id="new-sheet-title"
                    type="text"
                    required
                    value={newSheetTitle}
                    onChange={(e) => setNewSheetTitle(e.target.value)}
                    placeholder="Enter Google Sheet name..."
                    className="flex-1 min-w-[200px] px-3 py-1.5 rounded bg-surface border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                  />
                  <button
                    type="submit"
                    disabled={isCreating || !newSheetTitle.trim()}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover disabled:opacity-50 text-xs font-medium"
                  >
                    <span className="material-symbols-outlined text-base" aria-hidden="true">
                      add
                    </span>
                    <span>{isCreating ? 'Creating...' : 'Create Sheet'}</span>
                  </button>
                </div>
              </form>

              {/* Option 2: Pick an Existing Sheet */}
              <div className="flex flex-col gap-2">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-label text-label-md text-ink">
                    Or Choose an Existing Google Sheet
                  </span>
                  {userEmail && (
                    <span className="font-mono text-[11px] text-ink-2 truncate max-w-[220px]">
                      {userEmail}
                    </span>
                  )}
                </div>

                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    void loadSheets(searchQuery);
                  }}
                  className="flex items-center gap-2"
                >
                  <input
                    type="search"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Search your Google Sheets..."
                    className="flex-1 px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                  />
                  <button
                    type="submit"
                    disabled={isLoadingSheets}
                    className="px-3 py-1.5 rounded bg-secondary text-on-secondary hover:bg-ink disabled:opacity-50 text-xs font-medium"
                  >
                    Search
                  </button>
                </form>

                {isLoadingSheets || isLoadingTabs ? (
                  <div className="py-8 flex items-center justify-center gap-2 text-ink-2 text-xs">
                    <span
                      className="material-symbols-outlined text-lg text-primary animate-spin"
                      aria-hidden="true"
                    >
                      progress_activity
                    </span>
                    <span>
                      {isLoadingTabs ? 'Loading sheet tabs...' : 'Loading Google Sheets...'}
                    </span>
                  </div>
                ) : sheets.length === 0 ? (
                  <div className="py-8 text-center border border-dashed border-line rounded-md text-xs text-ink-2">
                    No Google Sheets found. Create a new one above to get started.
                  </div>
                ) : (
                  <div className="border border-line rounded-md divide-y divide-line max-h-56 overflow-y-auto">
                    {sheets.map((file) => {
                      const isCurrent = config?.spreadsheetId === file.id;
                      return (
                        <div
                          key={file.id}
                          className="px-3 py-2 flex items-center justify-between gap-2 hover:bg-surface-2/70"
                        >
                          <div className="min-w-0 flex-1 flex items-center gap-2">
                            <span
                              className="material-symbols-outlined text-lg text-primary shrink-0"
                              aria-hidden="true"
                            >
                              table_chart
                            </span>
                            <div className="min-w-0">
                              <div className="font-body text-xs font-medium text-ink truncate">
                                {file.name}
                              </div>
                              {file.modifiedTime && (
                                <div className="font-mono text-[11px] text-ink-2">
                                  Updated {new Date(file.modifiedTime).toLocaleDateString()}
                                </div>
                              )}
                            </div>
                          </div>

                          <button
                            type="button"
                            onClick={() => void handleSelectExistingSheet(file)}
                            className={`px-2.5 py-1 rounded text-xs font-medium shrink-0 ${
                              isCurrent
                                ? 'bg-primary-soft text-primary border border-primary/40'
                                : 'bg-surface border border-line text-ink hover:bg-surface-2'
                            }`}
                          >
                            {isCurrent ? 'Selected' : 'Select'}
                          </button>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </>
          )}
        </div>
      </section>
    </div>
  );
};
