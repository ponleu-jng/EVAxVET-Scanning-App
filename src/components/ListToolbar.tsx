import React, { useEffect, useRef, useState } from 'react';
import { ExcelSourceFile } from '@/src/types/orders';

interface ListToolbarProps {
  totalFilteredCount: number;
  selectedCount: number;
  allSelected: boolean;
  onToggleSelectAll: () => void;
  dateFilter: string;
  availableDates: string[];
  onDateFilterChange: (date: string) => void;
  orderNoInput: string;
  onOrderNoInputChange: (value: string) => void;
  onPullOrderNo: () => void;
  orderNoFocusSignal?: { seq: number; selectText: boolean };
  onDeleteOrderAction: () => void;
  hasSavedData: boolean;
  onOpenDeleteDataModal: () => void;
  onOpenColumnsModal: () => void;
  onOpenExportModal: () => void;
  onOpenDriveModal: () => void;
  onOpenSheetSyncModal: () => void;
  isSheetAutoSaveEnabled?: boolean;
  onImportFiles: (files: File[]) => void;
  excelSources: ExcelSourceFile[];
  onMoveSource: (index: number, direction: -1 | 1) => void;
  onRemoveSource: (id: string) => void;
  onClearAllSources: () => void;
  onResetSources: () => void;
  onBulkSelectAllFiltered: () => void;
  onBulkClearSelection: () => void;
  onBulkMarkPrinted: (printed: boolean) => void;
  onBulkMarkCheckout: () => void;
  onBulkDeleteSelected: () => void;
  userEmail?: string | null;
  isSigningIn?: boolean;
  onSignIn: () => void;
  onSignOut: () => void;
  soundEnabled?: boolean;
  onToggleSound?: () => void;
}

export const ListToolbar: React.FC<ListToolbarProps> = ({
  totalFilteredCount,
  selectedCount,
  allSelected,
  onToggleSelectAll,
  dateFilter,
  availableDates,
  onDateFilterChange,
  orderNoInput,
  onOrderNoInputChange,
  onPullOrderNo,
  orderNoFocusSignal,
  onDeleteOrderAction,
  hasSavedData,
  onOpenDeleteDataModal,
  onOpenColumnsModal,
  onOpenExportModal,
  onOpenDriveModal,
  onOpenSheetSyncModal,
  isSheetAutoSaveEnabled = false,
  onImportFiles,
  excelSources,
  onMoveSource,
  onRemoveSource,
  onClearAllSources,
  onResetSources,
  onBulkSelectAllFiltered,
  onBulkClearSelection,
  onBulkMarkPrinted,
  onBulkMarkCheckout,
  onBulkDeleteSelected,
  userEmail,
  isSigningIn = false,
  onSignIn,
  onSignOut,
  soundEnabled = true,
  onToggleSound,
}) => {
  const [openMenu, setOpenMenu] = useState<'date' | 'bulk' | 'settings' | 'account' | null>(null);
  const toolbarRef = useRef<HTMLElement | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const selectAllRef = useRef<HTMLInputElement | null>(null);
  const orderNoInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!orderNoFocusSignal || orderNoFocusSignal.seq === 0) return;
    const input = orderNoInputRef.current;
    if (!input) return;
    input.focus();
    if (orderNoFocusSignal.selectText) {
      input.select();
    }
  }, [orderNoFocusSignal]);

  useEffect(() => {
    if (selectAllRef.current) {
      selectAllRef.current.indeterminate =
        selectedCount > 0 && selectedCount < totalFilteredCount;
    }
  }, [selectedCount, totalFilteredCount]);

  useEffect(() => {
    function handleOutsideClick(e: MouseEvent) {
      if (toolbarRef.current && !toolbarRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    }
    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        setOpenMenu(null);
      }
    }
    document.addEventListener('mousedown', handleOutsideClick);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleOutsideClick);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, []);

  const countLabel =
    selectedCount > 0 && selectedCount < totalFilteredCount
      ? `${selectedCount.toLocaleString('en-US')} / ${totalFilteredCount.toLocaleString('en-US')} selected`
      : `${totalFilteredCount.toLocaleString('en-US')} ${totalFilteredCount === 1 ? 'order' : 'orders'}`;

  return (
    <header
      ref={toolbarRef}
      aria-label="List toolbar"
      className="relative overflow-visible bg-surface border border-line rounded-md px-gutter-md pt-3.5 pb-3 flex flex-wrap items-center justify-between gap-gutter-md"
    >
      <div
        aria-hidden="true"
        className="absolute inset-x-0 top-0 h-[3px] rounded-t-md bg-gradient-to-r from-secondary via-primary to-accent"
      />
      <div className="flex flex-wrap items-center gap-gutter-md">
        <div className="flex items-center gap-2 pr-1">
          <img
            src="/assets/aistudio/a_high_resolution_png_logo_on_a_transparent_checke_1d0d8c00.png"
            alt="EVAxVET logo"
            title="EVAxVET"
            className="h-10 w-10 object-contain shrink-0"
          />
          <span className="font-heading font-bold text-base tracking-tight text-secondary whitespace-nowrap hidden xl:inline">
            EVA<span className="text-accent">x</span>VET
          </span>
        </div>
        <div className="h-5 w-px bg-line hidden xl:block" aria-hidden="true" />
        <label className="inline-flex items-center gap-gutter-sm cursor-pointer select-none">
          <input
            ref={selectAllRef}
            id="select-all-orders"
            type="checkbox"
            checked={allSelected && totalFilteredCount > 0}
            onChange={onToggleSelectAll}
            aria-label="Select all orders"
            className="w-4 h-4 rounded-sm border-line text-primary focus:ring-primary accent-primary cursor-pointer"
          />
          <span
            id="order-count-label"
            className="font-mono text-mono-sm text-ink tabular-nums whitespace-nowrap"
          >
            {countLabel}
          </span>
        </label>

        {/* Date Filter Dropdown */}
        <div className="relative">
          <button
            type="button"
            onClick={() => setOpenMenu(openMenu === 'date' ? null : 'date')}
            aria-label={dateFilter === 'all' ? 'Filter by date' : `Date: ${dateFilter}`}
            title={dateFilter === 'all' ? 'Filter by date' : `Date: ${dateFilter}`}
            aria-expanded={openMenu === 'date'}
            aria-haspopup="menu"
            className={`inline-flex items-center gap-gutter-xs px-1.5 sm:px-2.5 xl:px-3 py-1 sm:py-1.5 rounded border transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary ${
              dateFilter !== 'all'
                ? 'bg-primary-soft border-primary text-primary'
                : 'bg-surface text-ink border-line hover:bg-surface-2'
            }`}
          >
            <span
              className={`material-symbols-outlined text-base sm:text-lg ${
                dateFilter !== 'all' ? 'text-primary' : 'text-ink-2'
              }`}
              aria-hidden="true"
            >
              calendar_today
            </span>
            <span className="font-label text-label-md hidden xl:inline">
              {dateFilter === 'all' ? 'Date' : dateFilter}
            </span>
          </button>

          {openMenu === 'date' && (
            <div
              role="menu"
              className="absolute left-0 mt-1.5 w-60 bg-surface border border-line rounded-md shadow-lg z-30 py-1.5"
            >
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onDateFilterChange('all');
                  setOpenMenu(null);
                }}
                className={`w-full text-left px-3 py-1.5 text-body-sm flex items-center justify-between hover:bg-surface-2 ${
                  dateFilter === 'all' ? 'text-primary font-medium' : 'text-ink'
                }`}
              >
                <span>All dates</span>
                {dateFilter === 'all' && (
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    check
                  </span>
                )}
              </button>

              {availableDates.slice(0, 8).map((dateStr) => (
                <button
                  key={dateStr}
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    onDateFilterChange(dateStr);
                    setOpenMenu(null);
                  }}
                  className={`w-full text-left px-3 py-1.5 font-mono text-mono-sm flex items-center justify-between hover:bg-surface-2 ${
                    dateFilter === dateStr ? 'text-primary font-medium' : 'text-ink'
                  }`}
                >
                  <span>{dateStr}</span>
                  {dateFilter === dateStr && (
                    <span className="material-symbols-outlined text-base" aria-hidden="true">
                      check
                    </span>
                  )}
                </button>
              ))}

              <div className="border-t border-line mt-1.5 pt-2 px-3 pb-1 flex flex-col gap-1.5">
                <label className="font-label text-label-sm text-ink-2">
                  Custom date
                </label>
                <input
                  type="date"
                  value={dateFilter === 'all' ? '' : dateFilter}
                  onChange={(e) => {
                    onDateFilterChange(e.target.value || 'all');
                    setOpenMenu(null);
                  }}
                  className="w-full px-2 py-1 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
            </div>
          )}
        </div>

        {/* Bulk Actions Dropdown */}
        <div className="relative">
          <button
            type="button"
            onClick={() => setOpenMenu(openMenu === 'bulk' ? null : 'bulk')}
            aria-label="Bulk actions"
            title="Bulk actions"
            aria-expanded={openMenu === 'bulk'}
            aria-haspopup="menu"
            className="inline-flex items-center gap-gutter-xs px-1.5 sm:px-2.5 xl:px-3 py-1 sm:py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
          >
            <span className="material-symbols-outlined text-base sm:text-lg text-ink-2" aria-hidden="true">
              checklist
            </span>
            <span className="font-label text-label-md hidden xl:inline">Bulk actions</span>
          </button>

          {openMenu === 'bulk' && (
            <div
              role="menu"
              className="absolute left-0 mt-1.5 w-56 bg-surface border border-line rounded-md shadow-lg z-30 py-1.5"
            >
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setOpenMenu(null);
                  onOpenExportModal();
                }}
                className="w-full text-left px-3 py-1.5 text-body-sm text-ink hover:bg-surface-2 flex items-center gap-2"
              >
                <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                  download
                </span>
                <span>Export Data...</span>
              </button>

              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onBulkSelectAllFiltered();
                  setOpenMenu(null);
                }}
                className="w-full text-left px-3 py-1.5 text-body-sm text-ink hover:bg-surface-2 flex items-center gap-2"
              >
                <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                  select_all
                </span>
                <span>Select all filtered ({totalFilteredCount.toLocaleString('en-US')})</span>
              </button>

              <button
                type="button"
                role="menuitem"
                disabled={selectedCount === 0}
                onClick={() => {
                  onBulkClearSelection();
                  setOpenMenu(null);
                }}
                className="w-full text-left px-3 py-1.5 text-body-sm text-ink hover:bg-surface-2 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2"
              >
                <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                  deselect
                </span>
                <span>Clear selection</span>
              </button>

              <div className="border-t border-line my-1" />

              <button
                type="button"
                role="menuitem"
                disabled={selectedCount === 0}
                onClick={() => {
                  onBulkMarkPrinted(true);
                  setOpenMenu(null);
                }}
                className="w-full text-left px-3 py-1.5 text-body-sm text-ink hover:bg-surface-2 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2"
              >
                <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                  print
                </span>
                <span>Mark Printed</span>
              </button>

              <button
                type="button"
                role="menuitem"
                disabled={selectedCount === 0}
                onClick={() => {
                  onBulkMarkPrinted(false);
                  setOpenMenu(null);
                }}
                className="w-full text-left px-3 py-1.5 text-body-sm text-ink hover:bg-surface-2 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2"
              >
                <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                  print_disabled
                </span>
                <span>Mark Unprinted</span>
              </button>

              <button
                type="button"
                role="menuitem"
                disabled={selectedCount === 0}
                onClick={() => {
                  onBulkMarkCheckout();
                  setOpenMenu(null);
                }}
                className="w-full text-left px-3 py-1.5 text-body-sm text-ink hover:bg-surface-2 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2"
              >
                <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                  check_circle
                </span>
                <span>Mark Checked Out</span>
              </button>

              <div className="border-t border-line my-1" />

              <button
                type="button"
                role="menuitem"
                disabled={selectedCount === 0}
                onClick={() => {
                  onBulkDeleteSelected();
                  setOpenMenu(null);
                }}
                className="w-full text-left px-3 py-1.5 text-body-sm text-danger hover:bg-danger-soft disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2"
              >
                <span className="material-symbols-outlined text-base" aria-hidden="true">
                  delete
                </span>
                <span>Delete Selected ({selectedCount})</span>
              </button>
            </div>
          )}
        </div>

        <button
          id="delete-order-btn"
          type="button"
          disabled={totalFilteredCount === 0 && orderNoInput.trim() === ''}
          onClick={onDeleteOrderAction}
          aria-label={
            selectedCount > 0
              ? `Delete ${selectedCount} selected order(s)`
              : 'Delete selected order'
          }
          title={
            selectedCount > 0
              ? `Delete ${selectedCount} selected order(s)`
              : 'Delete selected order'
          }
          className="inline-flex items-center gap-1 px-1.5 py-1 sm:px-2.5 sm:py-1.5 xl:px-2 xl:py-1 rounded bg-surface text-danger border border-line hover:bg-danger-soft hover:border-danger/40 disabled:opacity-40 disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-danger transition-colors duration-state-change whitespace-nowrap shrink-0"
        >
          <span className="material-symbols-outlined text-base sm:text-lg xl:text-sm" aria-hidden="true">
            delete
          </span>
          <span className="font-label text-label-sm hidden xl:inline">
            {selectedCount > 0 ? `Delete (${selectedCount})` : 'Delete'}
          </span>
        </button>
      </div>

      {/* Right Action Group */}
      <div className="flex flex-wrap items-center gap-gutter-sm">
        <form
          onSubmit={(e) => {
            e.preventDefault();
            onPullOrderNo();
          }}
          className="flex items-center gap-1.5"
        >
          <div className="relative flex items-center">
            <span
              className="material-symbols-outlined text-primary text-base sm:text-lg absolute left-2 sm:left-2.5 pointer-events-none"
              aria-hidden="true"
            >
              tag
            </span>
            <input
              ref={orderNoInputRef}
              id="order-no-input"
              type="search"
              autoFocus
              autoComplete="off"
              value={orderNoInput}
              onChange={(e) => onOrderNoInputChange(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Tab' && orderNoInput.trim() !== '') {
                  e.preventDefault();
                  onPullOrderNo();
                }
              }}
              aria-label="Scan barcode or enter Order No."
              placeholder="Scan / Enter Order No."
              className="pl-7 sm:pl-9 pr-2 sm:pr-3 py-1 sm:py-1.5 rounded bg-surface-2 border border-line font-mono text-xs sm:text-mono-sm text-ink placeholder:text-ink-2 focus:border-primary focus:ring-2 focus:ring-accent/45 focus:outline-none w-28 sm:w-44 xl:w-56"
            />
          </div>
          <button
            type="submit"
            disabled={!orderNoInput.trim()}
            aria-label="Pull Order No."
            title="Pull Order No."
            className="inline-flex items-center gap-1 px-1.5 sm:px-2.5 xl:px-3 py-1 sm:py-1.5 rounded bg-accent text-on-accent font-semibold hover:bg-accent-hover disabled:opacity-45 disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary transition-colors duration-state-change whitespace-nowrap shrink-0"
          >
            <span className="material-symbols-outlined text-base sm:text-lg" aria-hidden="true">
              arrow_forward
            </span>
            <span className="font-label text-label-md font-semibold hidden xl:inline">Pull</span>
          </button>
        </form>

        <input
          ref={fileInputRef}
          id="excel-file-input"
          type="file"
          multiple
          accept=".xlsx,.xls,.csv"
          className="hidden"
          aria-hidden="true"
          onChange={(e) => {
            const files = e.target.files ? Array.from(e.target.files) : [];
            if (files.length > 0) {
              onImportFiles(files);
              e.target.value = '';
            }
          }}
        />

        {onToggleSound && (
          <button
            id="sound-toggle-btn"
            type="button"
            onClick={onToggleSound}
            aria-pressed={soundEnabled}
            aria-label={soundEnabled ? 'Mute notification sound' : 'Turn on notification sound'}
            title={soundEnabled ? 'Notification sound: ON (Click to mute)' : 'Notification sound: OFF (Click to turn on)'}
            className={`inline-flex items-center gap-gutter-xs px-1.5 sm:px-2.5 py-1 sm:py-1.5 rounded border focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0 ${
              soundEnabled
                ? 'bg-surface text-ink border-line hover:bg-surface-2'
                : 'bg-danger-soft text-danger border-danger/35 hover:bg-danger-soft/80'
            }`}
          >
            <span
              className={`material-symbols-outlined text-base sm:text-lg ${
                soundEnabled ? 'text-primary' : 'text-danger'
              }`}
              aria-hidden="true"
            >
              {soundEnabled ? 'volume_up' : 'volume_off'}
            </span>
            <span className="font-label text-label-md hidden xl:inline">
              {soundEnabled ? 'Sound' : 'Muted'}
            </span>
          </button>
        )}

        {/* Unified Settings Dropdown */}
        <div className="relative">
          <button
            id="settings-btn"
            type="button"
            onClick={() => setOpenMenu(openMenu === 'settings' ? null : 'settings')}
            aria-label="Settings"
            title="Settings (Import Excel, From Drive, Auto-Save to Sheet, Columns, Delete Data)"
            aria-expanded={openMenu === 'settings'}
            aria-haspopup="menu"
            className={`inline-flex items-center gap-gutter-xs px-1.5 sm:px-2.5 xl:px-3 py-1 sm:py-1.5 rounded border focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0 ${
              openMenu === 'settings'
                ? 'bg-primary-soft border-primary text-primary'
                : 'bg-surface text-ink border-line hover:bg-surface-2'
            }`}
          >
            <span
              className={`material-symbols-outlined text-base sm:text-lg ${
                openMenu === 'settings' ? 'text-primary' : 'text-ink-2'
              }`}
              aria-hidden="true"
            >
              settings
            </span>
            <span className="font-label text-label-md hidden xl:inline">Settings</span>
            {isSheetAutoSaveEnabled && (
              <span
                className="w-1.5 h-1.5 sm:w-2 sm:h-2 rounded-full bg-accent shrink-0"
                aria-hidden="true"
                title="Google Sheet Auto-Save ON"
              />
            )}
          </button>

          {openMenu === 'settings' && (
            <div
              role="menu"
              className="absolute right-0 top-full mt-1.5 w-80 sm:w-96 max-w-[calc(100vw-2rem)] bg-surface border border-line rounded-md shadow-lg z-30 py-2"
            >
              <div className="px-3 pb-1.5 border-b border-line">
                <span className="font-label text-label-sm text-ink-2 uppercase tracking-wider">
                  Settings &amp; Data
                </span>
              </div>

              <div className="py-1">
                <button
                  id="import-excel-btn"
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setOpenMenu(null);
                    fileInputRef.current?.click();
                  }}
                  className="w-full text-left px-3 py-2 text-body-sm text-ink hover:bg-surface-2 flex items-center justify-between gap-2"
                >
                  <span className="flex items-center gap-2">
                    <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                      upload_file
                    </span>
                    <span>Import Excel</span>
                  </span>
                  <span className="font-mono text-mono-sm text-ink-2 tabular-nums">
                    ({excelSources.length})
                  </span>
                </button>

                <button
                  id="show-drive-btn"
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setOpenMenu(null);
                    onOpenDriveModal();
                  }}
                  className="w-full text-left px-3 py-2 text-body-sm text-ink hover:bg-surface-2 flex items-center gap-2"
                >
                  <span className="material-symbols-outlined text-base text-primary" aria-hidden="true">
                    add_to_drive
                  </span>
                  <span>From Drive</span>
                </button>

                <button
                  id="sheet-autosave-btn"
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setOpenMenu(null);
                    onOpenSheetSyncModal();
                  }}
                  className="w-full text-left px-3 py-2 text-body-sm text-ink hover:bg-surface-2 flex items-center justify-between gap-2"
                >
                  <span className="flex items-center gap-2">
                    <span className="material-symbols-outlined text-base text-primary" aria-hidden="true">
                      sync
                    </span>
                    <span>Auto-Save to Sheet</span>
                  </span>
                  <span
                    className={`px-1.5 py-0.5 rounded font-mono text-[11px] font-semibold ${
                      isSheetAutoSaveEnabled
                        ? 'bg-accent text-on-accent'
                        : 'bg-surface-2 text-ink-2 border border-line'
                    }`}
                  >
                    {isSheetAutoSaveEnabled ? 'ON' : 'OFF'}
                  </span>
                </button>

                <button
                  id="columns-modal-btn"
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setOpenMenu(null);
                    onOpenColumnsModal();
                  }}
                  className="w-full text-left px-3 py-2 text-body-sm text-ink hover:bg-surface-2 flex items-center gap-2"
                >
                  <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
                    view_column
                  </span>
                  <span>Columns</span>
                </button>

                {onToggleSound && (
                  <button
                    id="sound-toggle-menu-btn"
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      onToggleSound();
                    }}
                    className="w-full text-left px-3 py-2 text-body-sm text-ink hover:bg-surface-2 flex items-center justify-between gap-2"
                  >
                    <span className="flex items-center gap-2">
                      <span
                        className={`material-symbols-outlined text-base ${
                          soundEnabled ? 'text-primary' : 'text-danger'
                        }`}
                        aria-hidden="true"
                      >
                        {soundEnabled ? 'volume_up' : 'volume_off'}
                      </span>
                      <span>Notification Sound</span>
                    </span>
                    <span
                      className={`px-1.5 py-0.5 rounded font-mono text-[11px] font-semibold ${
                        soundEnabled
                          ? 'bg-accent text-on-accent'
                          : 'bg-surface-2 text-ink-2 border border-line'
                      }`}
                    >
                      {soundEnabled ? 'ON' : 'OFF'}
                    </span>
                  </button>
                )}
              </div>

              {/* Excel Lookup Order */}
              <div className="border-t border-line pt-2 mt-1">
                <div className="px-3 pb-1.5 flex items-center justify-between gap-2">
                  <span className="font-label text-label-sm text-ink">
                    Excel Lookup Order
                  </span>
                  <span className="font-mono text-[11px] text-ink-2">
                    {excelSources.length > 0 ? `1st → ${excelSources.length}` : '0 files'}
                  </span>
                </div>

                <div className="max-h-48 overflow-y-auto divide-y divide-line border-y border-line/60">
                  {excelSources.length === 0 ? (
                    <div className="px-3 py-3 text-center font-body text-xs text-ink-2">
                      No Excel files loaded. Add file(s) or reset default.
                    </div>
                  ) : (
                    excelSources.map((src, idx) => (
                      <div
                        key={src.id}
                        className="px-3 py-1.5 flex items-center justify-between gap-2 hover:bg-surface-2"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex items-center gap-1.5">
                            <span className="font-mono text-mono-sm text-primary font-semibold shrink-0">
                              {idx + 1}.
                            </span>
                            <span
                              className="font-body text-xs text-ink truncate"
                              title={src.filename}
                            >
                              {src.filename}
                            </span>
                          </div>
                          <span className="font-mono text-[11px] text-ink-2 tabular-nums">
                            {src.records.length.toLocaleString('en-US')} orders
                            {idx === 0 ? ' · Primary' : ' · Fallback'}
                          </span>
                        </div>

                        <div className="flex items-center gap-0.5 shrink-0">
                          <button
                            type="button"
                            disabled={idx === 0}
                            onClick={() => onMoveSource(idx, -1)}
                            title="Move earlier in lookup order"
                            className="p-1 rounded text-ink-2 hover:bg-line/50 hover:text-ink disabled:opacity-30 disabled:cursor-not-allowed"
                          >
                            <span className="material-symbols-outlined text-base" aria-hidden="true">
                              arrow_upward
                            </span>
                          </button>
                          <button
                            type="button"
                            disabled={idx === excelSources.length - 1}
                            onClick={() => onMoveSource(idx, 1)}
                            title="Move later in lookup order"
                            className="p-1 rounded text-ink-2 hover:bg-line/50 hover:text-ink disabled:opacity-30 disabled:cursor-not-allowed"
                          >
                            <span className="material-symbols-outlined text-base" aria-hidden="true">
                              arrow_downward
                            </span>
                          </button>
                          <button
                            type="button"
                            onClick={() => onRemoveSource(src.id)}
                            title={`Delete ${src.filename}`}
                            aria-label={`Delete ${src.filename}`}
                            className="p-1 rounded text-danger/80 hover:bg-danger-soft hover:text-danger transition-colors"
                          >
                            <span className="material-symbols-outlined text-base" aria-hidden="true">
                              delete
                            </span>
                          </button>
                        </div>
                      </div>
                    ))
                  )}
                </div>

                <div className="pt-2 px-3 flex items-center justify-between gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      setOpenMenu(null);
                      fileInputRef.current?.click();
                    }}
                    className="inline-flex items-center gap-1 text-xs font-medium text-primary hover:underline whitespace-nowrap"
                  >
                    <span className="material-symbols-outlined text-base" aria-hidden="true">
                      add
                    </span>
                    <span>Add Excel File(s)</span>
                  </button>
                  <div className="flex items-center gap-2.5 shrink-0">
                    {excelSources.length > 0 && (
                      <button
                        type="button"
                        onClick={() => {
                          onClearAllSources();
                          setOpenMenu(null);
                        }}
                        className="font-label text-xs text-danger hover:underline whitespace-nowrap"
                      >
                        Delete All
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        onResetSources();
                        setOpenMenu(null);
                      }}
                      className="font-label text-xs text-ink-2 hover:text-ink whitespace-nowrap"
                    >
                      Reset Default
                    </button>
                  </div>
                </div>
              </div>

              <div className="border-t border-line mt-2 pt-1.5">
                <button
                  id="delete-data-btn"
                  type="button"
                  role="menuitem"
                  disabled={!hasSavedData}
                  onClick={() => {
                    setOpenMenu(null);
                    onOpenDeleteDataModal();
                  }}
                  className="w-full text-left px-3 py-2 text-body-sm text-danger hover:bg-danger-soft disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2"
                >
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    delete_forever
                  </span>
                  <span>Delete Data</span>
                </button>
              </div>
            </div>
          )}
        </div>

        {userEmail ? (
          <div className="relative">
            <button
              id="account-sync-btn"
              type="button"
              onClick={() => setOpenMenu(openMenu === 'account' ? null : 'account')}
              title={`Synced account: ${userEmail}`}
              aria-label="Synced account menu"
              aria-expanded={openMenu === 'account'}
              aria-haspopup="menu"
              className="inline-flex items-center gap-1.5 px-1.5 py-1 sm:px-2.5 sm:py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change whitespace-nowrap shrink-0"
            >
              <span className="material-symbols-outlined text-base sm:text-lg text-primary" aria-hidden="true">
                account_circle
              </span>
              <span className="font-label text-label-md max-w-[120px] truncate hidden xl:inline">
                {userEmail.split('@')[0]}
              </span>
            </button>

            {openMenu === 'account' && (
              <div
                role="menu"
                className="absolute right-0 top-full mt-1.5 w-64 max-w-[calc(100vw-2rem)] bg-surface border border-line rounded-md shadow-lg z-30 py-2"
              >
                <div className="px-3 pb-2 border-b border-line">
                  <div className="font-label text-label-sm text-ink-2">
                    Synced Google Account
                  </div>
                  <div className="font-mono text-mono-sm text-ink truncate" title={userEmail}>
                    {userEmail}
                  </div>
                </div>
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setOpenMenu(null);
                    onSignOut();
                  }}
                  className="w-full text-left px-3 py-2 text-body-sm text-danger hover:bg-danger-soft flex items-center gap-2 mt-1"
                >
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    logout
                  </span>
                  <span>Sign out</span>
                </button>
              </div>
            )}
          </div>
        ) : (
          <button
            id="login-sync-btn"
            type="button"
            disabled={isSigningIn}
            onClick={onSignIn}
            aria-label={isSigningIn ? 'Logging in...' : 'Login'}
            title="Login with Google to save & sync your data across browsers"
            className="inline-flex items-center gap-1.5 px-2.5 xl:px-3 py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 disabled:opacity-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change whitespace-nowrap shrink-0"
          >
            <span className="material-symbols-outlined text-lg text-primary" aria-hidden="true">
              login
            </span>
            <span className="font-label text-label-md hidden xl:inline">
              {isSigningIn ? 'Logging in...' : 'Login'}
            </span>
          </button>
        )}
      </div>
    </header>
  );
};
