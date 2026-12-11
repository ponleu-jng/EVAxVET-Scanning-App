import React from 'react';
import { OrderStats } from '@/src/types/orders';
import { formatMoney } from '@/src/utils/excelUtils';

interface StatTilesProps {
  stats: OrderStats;
  priorStats?: OrderStats | null;
  searchQuery?: string;
  onSearchQueryChange?: (query: string) => void;
  onSearchSubmit?: () => void;
  onClearSearch?: () => void;
  viewMode?: 'table' | 'sheet';
  onViewModeChange?: (mode: 'table' | 'sheet') => void;
  tableCount?: number;
  sheetCount?: number;
  isSheetConfigured?: boolean;
  isLoadingSheetOrders?: boolean;
  onRefreshSheetOrders?: () => void;
  onNewOrder?: () => void;
}

export const StatTiles: React.FC<StatTilesProps> = ({
  stats,
  searchQuery = '',
  onSearchQueryChange,
  onSearchSubmit,
  onClearSearch,
  viewMode = 'table',
  onViewModeChange,
  tableCount = 0,
  sheetCount,
  isSheetConfigured = false,
  isLoadingSheetOrders = false,
  onRefreshSheetOrders,
  onNewOrder,
}) => {
  return (
    <section
      aria-label="Summary metric tiles"
      className="flex flex-col sm:flex-row items-stretch sm:items-center gap-3"
    >
      <article className="bg-surface border border-line hover:border-primary/60 transition-colors duration-state-change rounded-md px-3.5 py-2 flex flex-row items-center justify-between gap-4 shrink-0">
        <header className="flex items-center gap-2 shrink-0">
          <span
            className="material-symbols-outlined text-primary bg-primary-soft rounded p-1 text-base"
            aria-hidden="true"
          >
            inventory_2
          </span>
          <h2 className="font-label text-label-md text-ink-2 whitespace-nowrap">
            Total Package
          </h2>
        </header>
        <div className="flex items-center shrink-0">
          <p
            id="stat-total-package"
            className="font-mono text-[18px] leading-6 font-semibold tracking-tight text-primary tabular-nums"
          >
            {stats.totalPackage.toLocaleString('en-US')}
          </p>
        </div>
      </article>

      <article className="hidden h-full bg-surface border border-line hover:border-accent transition-colors duration-state-change rounded-md px-3.5 py-2.5 flex-col justify-between gap-1">
        <header className="flex items-center justify-between gap-2">
          <h2 className="font-label text-label-sm text-ink-2">Total Amount</h2>
          <span
            className="material-symbols-outlined text-secondary bg-accent-soft border border-accent/40 rounded p-1 text-base"
            aria-hidden="true"
          >
            payments
          </span>
        </header>
        <div className="flex items-baseline justify-between gap-2">
          <p
            id="stat-total-amount"
            className="font-mono text-[18px] leading-6 font-semibold tracking-tight text-ink tabular-nums"
          >
            {formatMoney(stats.totalAmount)}
          </p>
        </div>
      </article>

      <article className="hidden h-full bg-surface border border-line hover:border-primary/60 transition-colors duration-state-change rounded-md px-3.5 py-2.5 flex-col justify-between gap-1">
        <header className="flex items-center justify-between gap-2">
          <h2 className="font-label text-label-sm text-ink-2">Total Transferred</h2>
          <span
            className="material-symbols-outlined text-primary bg-primary-soft rounded p-1 text-base"
            aria-hidden="true"
          >
            account_balance
          </span>
        </header>
        <div className="flex items-baseline justify-between gap-2">
          <p
            id="stat-total-transferred"
            className="font-mono text-[18px] leading-6 font-semibold tracking-tight text-ink tabular-nums"
          >
            {formatMoney(stats.totalTransferred)}
          </p>
        </div>
      </article>

      <article className="hidden h-full bg-surface border border-line hover:border-accent transition-colors duration-state-change rounded-md px-3.5 py-2.5 flex-col justify-between gap-1">
        <header className="flex items-center justify-between gap-2">
          <h2 className="font-label text-label-sm text-ink-2">Total COD</h2>
          <span
            className="material-symbols-outlined text-secondary bg-accent-soft border border-accent/40 rounded p-1 text-base"
            aria-hidden="true"
          >
            local_shipping
          </span>
        </header>
        <div className="flex items-baseline justify-between gap-2">
          <p
            id="stat-total-cod"
            className="font-mono text-[18px] leading-6 font-semibold tracking-tight text-ink tabular-nums"
          >
            {formatMoney(stats.totalCod)}
          </p>
        </div>
      </article>

      <div className="flex-1 min-w-0 flex flex-col sm:flex-row items-stretch sm:items-center gap-3">
        <div className="flex-1 min-w-0 flex items-center gap-2">
          <div className="relative flex-1 min-w-0 flex items-center">
            <span
              className="material-symbols-outlined text-primary text-lg absolute left-3 pointer-events-none"
              aria-hidden="true"
            >
              search
            </span>
            <input
              id="stat-search-input"
              type="text"
              role="searchbox"
              autoComplete="off"
              value={searchQuery}
              onChange={(e) => onSearchQueryChange?.(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Escape' && searchQuery) {
                  e.stopPropagation();
                  if (onClearSearch) {
                    onClearSearch();
                  } else {
                    onSearchQueryChange?.('');
                  }
                }
              }}
              aria-label="Search orders by Order No., name, phone, or address"
              placeholder={
                viewMode === 'sheet' || tableCount === 0
                  ? 'Search saved Google Sheet by Order No., Facebook name, phone, address...'
                  : 'Search current table or Google Sheet by Order No., name, phone...'
              }
              className="w-full pl-9 pr-8 py-2 rounded-md bg-surface border border-line font-body text-body-sm text-ink placeholder:text-ink-2 focus:border-primary focus:ring-2 focus:ring-accent/45 focus:outline-none transition-colors duration-state-change"
            />
            {searchQuery && (
              <button
                type="button"
                onClick={() => {
                  if (onClearSearch) {
                    onClearSearch();
                  } else {
                    onSearchQueryChange?.('');
                  }
                }}
                aria-label="Clear search"
                title="Clear search"
                className="absolute right-2 inline-flex items-center justify-center w-6 h-6 rounded text-ink-2 hover:text-ink hover:bg-surface-2 transition-colors"
              >
                <span className="material-symbols-outlined text-base" aria-hidden="true">
                  close
                </span>
              </button>
            )}
          </div>

          <button
            id="stat-search-btn"
            type="button"
            disabled={!searchQuery.trim()}
            onClick={() => onSearchSubmit?.()}
            aria-label="Search"
            title="Search"
            className="h-9 inline-flex items-center justify-center gap-1.5 px-3 rounded-md bg-secondary text-on-secondary hover:bg-primary disabled:opacity-45 disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
          >
            <span className="material-symbols-outlined text-lg" aria-hidden="true">
              search
            </span>
            <span className="font-label text-label-md">Search</span>
          </button>

          {onNewOrder && (
            <button
              id="new-order-btn"
              type="button"
              onClick={onNewOrder}
              aria-label="New Order"
              title="New Order"
              className="h-9 inline-flex items-center justify-center gap-1.5 px-2.5 sm:px-3.5 rounded-md bg-primary text-on-primary hover:bg-primary-hover focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary focus-visible:ring-offset-2 transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="material-symbols-outlined text-lg" aria-hidden="true">
                add
              </span>
              <span className="font-label text-label-md hidden sm:inline">New Order</span>
            </button>
          )}
        </div>

        {onViewModeChange && (
          <div className="flex items-center gap-1.5 shrink-0 lg:min-w-56 xl:min-w-64">
            <div
              role="tablist"
              aria-label="Order table source"
              className="flex-1 h-9 flex items-center p-0.5 rounded-md bg-surface border border-line"
            >
              <button
                id="view-mode-table-btn"
                type="button"
                role="tab"
                aria-selected={viewMode === 'table'}
                onClick={() => onViewModeChange('table')}
                className={`flex-1 h-full inline-flex items-center justify-center px-2.5 rounded text-xs font-label font-medium whitespace-nowrap transition-colors duration-state-change ${
                  viewMode === 'table'
                    ? 'bg-secondary text-on-secondary'
                    : 'text-ink-2 hover:text-ink hover:bg-surface-2'
                }`}
              >
                Current ({tableCount.toLocaleString('en-US')})
              </button>
              <button
                id="view-mode-sheet-btn"
                type="button"
                role="tab"
                aria-selected={viewMode === 'sheet'}
                onClick={() => onViewModeChange('sheet')}
                className={`flex-1 h-full inline-flex items-center justify-center px-2.5 rounded text-xs font-label whitespace-nowrap transition-colors duration-state-change ${
                  viewMode === 'sheet'
                    ? 'bg-accent text-on-accent font-semibold'
                    : 'text-ink-2 font-medium hover:text-ink hover:bg-surface-2'
                }`}
              >
                Saved{sheetCount !== undefined ? ` (${sheetCount.toLocaleString('en-US')})` : ''}
              </button>
            </div>

            {isSheetConfigured && onRefreshSheetOrders && (
              <button
                type="button"
                disabled={isLoadingSheetOrders}
                onClick={onRefreshSheetOrders}
                title="Refresh saved orders from Google Sheet"
                aria-label="Refresh saved orders from Google Sheet"
                className="inline-flex items-center justify-center w-9 h-9 rounded-md bg-surface border border-line text-ink-2 hover:text-primary hover:border-primary/60 disabled:opacity-50 transition-colors duration-state-change"
              >
                <span
                  className={`material-symbols-outlined text-lg ${
                    isLoadingSheetOrders ? 'animate-spin text-primary' : ''
                  }`}
                  aria-hidden="true"
                >
                  refresh
                </span>
              </button>
            )}
          </div>
        )}
      </div>
    </section>
  );
};
