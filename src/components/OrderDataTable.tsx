import React, { useEffect, useRef } from 'react';
import {
  COL_AMOUNT,
  COL_DELIVERY_FEE,
  COL_DEPOSIT,
  COL_DESCRIPTION,
  COL_DISCOUNT,
  COL_FB_NAME,
  COL_NO,
  COL_ORDER_NO,
  COL_PRICE,
  COL_SCAN_TIME,
  COL_TOTAL,
  COL_TRANSFERRED,
  ColumnConfig,
  OrderRecord,
  SortState,
} from '@/src/types/orders';
import { formatTableMoneyCell, parseMoneyNumber } from '@/src/utils/excelUtils';

const TABLE_MONEY_COLUMNS = new Set<number>([
  COL_AMOUNT,
  COL_DISCOUNT,
  COL_DELIVERY_FEE,
  COL_TOTAL,
  COL_TRANSFERRED,
  COL_DEPOSIT,
  COL_PRICE,
]);

interface OrderDataTableProps {
  orders: OrderRecord[];
  renderedCount: number;
  onLoadMore: () => void;
  visibleColumns: ColumnConfig[];
  selectedIds: Set<string>;
  onToggleRowSelection: (id: string) => void;
  onInspectOrder: (record: OrderRecord) => void;
  sortState: SortState;
  onToggleSort: (columnId: number) => void;
  onClearFilters: () => void;
  hasOrderNoInput: boolean;
  orderNoInput: string;
  searchQuery?: string;
  onClearSearch?: () => void;
  sourceSummaries: { filename: string; count: number }[];
  isImporting?: boolean;
  viewMode?: 'table' | 'sheet';
  sheetMatchCount?: number;
  sheetTotalCount?: number;
  hasLoadedSheetOrders?: boolean;
  onSwitchToSheetView?: () => void;
  isSheetConfigured?: boolean;
  sheetNeedsAuth?: boolean;
  isLoadingSheetOrders?: boolean;
  sheetTitle?: string;
  onOpenSheetSetup?: () => void;
  onConnectSheetAuth?: () => void;
}

function trunc(str: string, max: number): string {
  if (str.length <= max) return str;
  return str.slice(0, max - 1) + '…';
}

export const OrderDataTable: React.FC<OrderDataTableProps> = ({
  orders,
  renderedCount,
  onLoadMore,
  visibleColumns,
  selectedIds,
  onToggleRowSelection,
  onInspectOrder,
  sortState,
  onToggleSort,
  onClearFilters,
  hasOrderNoInput,
  orderNoInput,
  searchQuery = '',
  onClearSearch,
  sourceSummaries,
  isImporting = false,
  viewMode = 'table',
  sheetMatchCount = 0,
  sheetTotalCount = 0,
  hasLoadedSheetOrders = false,
  onSwitchToSheetView,
  isSheetConfigured = false,
  sheetNeedsAuth = false,
  isLoadingSheetOrders = false,
  sheetTitle,
  onOpenSheetSetup,
  onConnectSheetAuth,
}) => {
  const scrollContainerRef = useRef<HTMLDivElement | null>(null);
  const prevOrderIdsRef = useRef<Set<string>>(new Set());
  const prevOrderCountRef = useRef<number>(0);
  const prevLastIdRef = useRef<string | null>(null);
  const prevSortKeyRef = useRef<string>('');
  const prevViewModeRef = useRef<'table' | 'sheet'>(viewMode);
  const visibleSlice = orders.slice(0, renderedCount);

  useEffect(() => {
    const el = scrollContainerRef.current;
    const sortKey = `${sortState.columnId ?? 'none'}:${sortState.direction ?? 'none'}`;
    const currentLastId = orders.length > 0 ? orders[orders.length - 1].id : null;
    const currentIds = new Set(orders.map((o) => o.id));
    const viewModeChanged = prevViewModeRef.current !== viewMode;

    if (!el) {
      prevOrderIdsRef.current = currentIds;
      prevOrderCountRef.current = orders.length;
      prevLastIdRef.current = currentLastId;
      prevSortKeyRef.current = sortKey;
      prevViewModeRef.current = viewMode;
      return;
    }

    if (orders.length === 0 || viewModeChanged || sortKey !== prevSortKeyRef.current) {
      el.scrollTop = 0;
    } else if (
      viewMode === 'table' &&
      (orders.length > prevOrderCountRef.current ||
        (orders.length === prevOrderCountRef.current &&
          currentLastId !== null &&
          currentLastId !== prevLastIdRef.current))
    ) {
      const newlyAddedOrder = orders.find((o) => !prevOrderIdsRef.current.has(o.id));
      requestAnimationFrame(() => {
        const container = scrollContainerRef.current;
        if (!container) return;
        if (sortState.columnId === null || !newlyAddedOrder) {
          container.scrollTop = container.scrollHeight;
        } else {
          const rowEl = container.querySelector(
            `[data-order-id="${CSS.escape(newlyAddedOrder.id)}"]`
          );
          if (rowEl instanceof HTMLElement) {
            rowEl.scrollIntoView({ block: 'nearest' });
          } else {
            container.scrollTop = container.scrollHeight;
          }
        }
      });
    }

    prevOrderIdsRef.current = currentIds;
    prevOrderCountRef.current = orders.length;
    prevLastIdRef.current = currentLastId;
    prevSortKeyRef.current = sortKey;
    prevViewModeRef.current = viewMode;
  }, [orders, visibleSlice.length, sortState, viewMode]);

  const handleScroll = () => {
    const el = scrollContainerRef.current;
    if (!el || renderedCount >= orders.length) return;
    if (el.scrollTop + el.clientHeight >= el.scrollHeight - 160) {
      onLoadMore();
    }
  };

  return (
    <section aria-label="Order data table" className="flex-1 min-h-0 flex flex-col">
      <div className="flex-1 min-h-0 bg-surface border border-line rounded-md overflow-hidden flex flex-col">
        <div
          id="table-scroll-container"
          ref={scrollContainerRef}
          onScroll={handleScroll}
          className="relative flex-1 min-h-0 overflow-x-auto overflow-y-auto max-h-[65vh] md:max-h-none"
        >
          <table className="w-full border-collapse text-left">
            <thead
              className={`sticky top-0 z-10 border-b-2 ${
                viewMode === 'sheet'
                  ? 'bg-accent text-on-accent border-b-primary'
                  : 'bg-secondary text-on-secondary border-b-accent'
              }`}
            >
              <tr className="whitespace-nowrap">
                {visibleColumns.map((col, idx) => {
                  const isLast = idx === visibleColumns.length - 1;
                  const isSorted = sortState.columnId === col.id && sortState.direction !== null;
                  return (
                    <th
                      key={col.id}
                      scope="col"
                      onClick={() => onToggleSort(col.id)}
                      aria-sort={
                        isSorted
                          ? sortState.direction === 'asc'
                            ? 'ascending'
                            : 'descending'
                          : 'none'
                      }
                      className={`sticky top-0 z-10 px-3 py-2.5 whitespace-nowrap cursor-pointer select-none transition-colors duration-state-change ease-state-change ${
                        viewMode === 'sheet'
                          ? `bg-accent shadow-[inset_0_-2px_0_var(--color-primary)] hover:bg-accent-hover ${
                              !isLast ? 'border-r border-on-accent/20' : ''
                            }`
                          : `bg-secondary shadow-[inset_0_-2px_0_var(--color-accent)] hover:bg-primary ${
                              !isLast ? 'border-r border-on-secondary/15' : ''
                            }`
                      }`}
                    >
                      <div className="inline-flex items-center gap-1">
                        <span
                          className={`font-label text-label-md ${
                            viewMode === 'sheet' ? 'text-on-accent font-semibold' : 'text-on-secondary'
                          }`}
                        >
                          {col.label}
                        </span>
                        {isSorted && (
                          <span
                            className={`material-symbols-outlined text-sm ${
                              viewMode === 'sheet' ? 'text-primary' : 'text-accent'
                            }`}
                            aria-hidden="true"
                          >
                            {sortState.direction === 'asc' ? 'arrow_upward' : 'arrow_downward'}
                          </span>
                        )}
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody id="order-table-body" className="divide-y divide-line">
              {isImporting ? (
                Array.from({ length: 12 }).map((_, rIdx) => (
                  <tr key={`skeleton-${rIdx}`} className="animate-pulse">
                    {visibleColumns.map((col, cIdx) => (
                      <td
                        key={col.id}
                        className={`px-3 py-2.5 whitespace-nowrap ${
                          cIdx < visibleColumns.length - 1 ? 'border-r border-line' : ''
                        }`}
                      >
                        <div className="h-4 w-20 bg-surface-2 rounded" />
                      </td>
                    ))}
                  </tr>
                ))
              ) : visibleSlice.length === 0 ? (
                <tr>
                  <td
                    colSpan={Math.max(1, visibleColumns.length)}
                    className="px-4 py-12 text-center"
                  >
                    {viewMode === 'sheet' ? (
                      <div className="flex flex-col items-center gap-2.5 max-w-2xl mx-auto">
                        {isLoadingSheetOrders ? (
                          <div className="flex items-center gap-2 text-ink-2">
                            <span
                              className="material-symbols-outlined text-lg text-primary animate-spin"
                              aria-hidden="true"
                            >
                              progress_activity
                            </span>
                            <span className="font-body text-body-md">
                              Loading saved orders from Google Sheet...
                            </span>
                          </div>
                        ) : !isSheetConfigured ? (
                          <>
                            <span className="font-body text-body-md text-ink-2">
                              No Google Sheet connected yet. Connect your master Google Sheet to
                              save daily scans continuously and search them anytime.
                            </span>
                            {onOpenSheetSetup && (
                              <button
                                type="button"
                                onClick={onOpenSheetSetup}
                                className="mt-1 px-3.5 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover font-label text-label-md transition-colors duration-state-change"
                              >
                                Connect Google Sheet
                              </button>
                            )}
                          </>
                        ) : sheetNeedsAuth ? (
                          <>
                            <span className="font-body text-body-md text-ink-2">
                              Sign in with Google to load saved orders from &quot;
                              {sheetTitle || 'Google Sheet'}&quot;.
                            </span>
                            {onConnectSheetAuth && (
                              <button
                                type="button"
                                onClick={onConnectSheetAuth}
                                className="mt-1 px-3.5 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover font-label text-label-md transition-colors duration-state-change"
                              >
                                Sign in to Load Google Sheet
                              </button>
                            )}
                          </>
                        ) : searchQuery.trim() ? (
                          <>
                            <span className="font-body text-body-md text-ink-2">
                              No saved orders in &quot;{sheetTitle || 'Google Sheet'}&quot; match
                              &quot;{searchQuery.trim()}&quot;.
                            </span>
                            {onClearSearch && (
                              <button
                                type="button"
                                onClick={onClearSearch}
                                className="mt-1 px-3 py-1.5 rounded bg-surface border border-line font-label text-label-md text-ink hover:bg-surface-2 transition-colors duration-state-change"
                              >
                                Clear Search
                              </button>
                            )}
                          </>
                        ) : !hasLoadedSheetOrders ? (
                          <span className="font-body text-body-md text-ink-2">
                            Enter an Order No., name, phone, or address above and click Search (or
                            Refresh) to load matching orders from &quot;
                            {sheetTitle || 'Google Sheet'}&quot;.
                          </span>
                        ) : sheetTotalCount > 0 ? (
                          <span className="font-body text-body-md text-ink-2">
                            Enter an Order No., name, phone, or address above and click Search to
                            view matching orders from &quot;{sheetTitle || 'Google Sheet'}&quot; (
                            {sheetTotalCount.toLocaleString('en-US')} saved).
                          </span>
                        ) : (
                          <span className="font-body text-body-md text-ink-2">
                            Google Sheet &quot;{sheetTitle || 'Orders'}&quot; has no saved orders
                            yet. Scan orders above to save them automatically.
                          </span>
                        )}
                      </div>
                    ) : (
                      <div className="flex flex-col items-center gap-2 max-w-3xl mx-auto">
                        {searchQuery.trim() ? (
                          <>
                            {isLoadingSheetOrders ? (
                              <div className="flex items-center gap-2 text-ink-2">
                                <span
                                  className="material-symbols-outlined text-lg text-primary animate-spin"
                                  aria-hidden="true"
                                >
                                  progress_activity
                                </span>
                                <span className="font-body text-body-md">
                                  Searching saved orders in Google Sheet...
                                </span>
                              </div>
                            ) : !isSheetConfigured ? (
                              <span className="font-body text-body-md text-ink-2">
                                No matching orders in current table for &quot;{searchQuery.trim()}
                                &quot;. Connect a Google Sheet to search saved daily scans.
                              </span>
                            ) : sheetNeedsAuth ? (
                              <span className="font-body text-body-md text-ink-2">
                                No matching orders in current table for &quot;{searchQuery.trim()}
                                &quot;. Sign in with Google to search &quot;
                                {sheetTitle || 'Google Sheet'}&quot;.
                              </span>
                            ) : sheetMatchCount > 0 ? (
                              <span className="font-body text-body-md text-ink-2">
                                No matching orders in current table — found{' '}
                                <strong className="text-ink">
                                  {sheetMatchCount.toLocaleString('en-US')}
                                </strong>{' '}
                                match{sheetMatchCount === 1 ? '' : 'es'} in &quot;
                                {sheetTitle || 'Google Sheet'}&quot;.
                              </span>
                            ) : (
                              <span className="font-body text-body-md text-ink-2">
                                No orders match &quot;{searchQuery.trim()}&quot; in current table or
                                &quot;{sheetTitle || 'Google Sheet'}&quot;.
                              </span>
                            )}

                            <div className="mt-1 flex flex-wrap items-center justify-center gap-2">
                              {!isSheetConfigured && onOpenSheetSetup && (
                                <button
                                  type="button"
                                  onClick={onOpenSheetSetup}
                                  className="px-3.5 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover font-label text-label-md transition-colors duration-state-change"
                                >
                                  Connect Google Sheet
                                </button>
                              )}
                              {isSheetConfigured && sheetNeedsAuth && onConnectSheetAuth && (
                                <button
                                  type="button"
                                  onClick={onConnectSheetAuth}
                                  className="px-3.5 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover font-label text-label-md transition-colors duration-state-change"
                                >
                                  Sign in to Load Google Sheet
                                </button>
                              )}
                              {isSheetConfigured &&
                                !sheetNeedsAuth &&
                                sheetMatchCount > 0 &&
                                onSwitchToSheetView && (
                                  <button
                                    type="button"
                                    onClick={onSwitchToSheetView}
                                    className="px-3.5 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover font-label text-label-md transition-colors duration-state-change"
                                  >
                                    Show {sheetMatchCount.toLocaleString('en-US')} match
                                    {sheetMatchCount === 1 ? '' : 'es'} from Google Sheet
                                  </button>
                                )}
                              {onClearSearch && (
                                <button
                                  type="button"
                                  onClick={onClearSearch}
                                  className="px-3 py-1.5 rounded bg-surface border border-line font-label text-label-md text-ink hover:bg-surface-2 transition-colors duration-state-change"
                                >
                                  Clear Search
                                </button>
                              )}
                            </div>
                          </>
                        ) : (
                          <>
                            <span className="font-body text-body-md text-ink-2">
                              {sourceSummaries.length === 0
                                ? 'No Excel files loaded. Click Import Excel above to load your file(s) for scanning, or switch to Google Sheet to search saved scans.'
                                : hasOrderNoInput
                                  ? `Order No. "${orderNoInput.trim()}" not found across ${sourceSummaries.length} Excel ${sourceSummaries.length === 1 ? 'file' : 'files'}.`
                                  : 'Scan a barcode or enter an Order No. above to pull data from Excel.'}
                            </span>
                            {sourceSummaries.length > 0 && (
                              <span className="font-mono text-mono-sm text-ink-2 tabular-nums">
                                {sourceSummaries
                                  .map(
                                    (s, idx) =>
                                      `${idx + 1}. ${s.filename} (${s.count.toLocaleString('en-US')})`
                                  )
                                  .join(' · ')}
                              </span>
                            )}
                            {hasOrderNoInput && (
                              <button
                                type="button"
                                onClick={onClearFilters}
                                className="mt-1 px-3 py-1.5 rounded bg-surface border border-line font-label text-label-md text-ink hover:bg-surface-2 transition-colors duration-state-change"
                              >
                                Clear Order No.
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                </tr>
              ) : (
                visibleSlice.map((record, rowIndex) => {
                  const isSelected = selectedIds.has(record.id);
                  return (
                    <tr
                      key={record.id}
                      data-order-id={record.id}
                      onClick={() => onToggleRowSelection(record.id)}
                      onDoubleClick={() => onInspectOrder(record)}
                      aria-selected={isSelected}
                      className={`cursor-pointer transition-colors duration-state-change ease-state-change ${
                        isSelected
                          ? 'bg-primary-soft hover:bg-primary-soft/85'
                          : record.isMissing
                            ? 'bg-danger-soft/75 hover:bg-danger-soft'
                            : 'hover:bg-accent-soft/45'
                      }`}
                    >
                      {visibleColumns.map((col, cIdx) => {
                        const rawVal =
                          col.id === COL_NO
                            ? String(rowIndex + 1)
                            : record.cells[col.id];
                        const raw = TABLE_MONEY_COLUMNS.has(col.id)
                          ? formatTableMoneyCell(rawVal)
                          : rawVal !== undefined && rawVal !== ''
                            ? String(rawVal)
                            : '—';
                        const disp = trunc(raw, 36);
                        const isLast = cIdx === visibleColumns.length - 1;
                        const isTransferredPaid =
                          col.id === COL_TRANSFERRED && parseMoneyNumber(rawVal) > 0;
                        const fontCls = col.isMono
                          ? 'font-mono text-mono-sm tabular-nums'
                          : 'font-body text-body-sm';
                        const inkCls =
                          record.isMissing && (col.id === COL_ORDER_NO || col.id === COL_DESCRIPTION)
                            ? 'text-danger font-medium'
                            : isTransferredPaid
                              ? 'text-success font-medium'
                              : col.id === COL_ORDER_NO ||
                                  col.id === COL_FB_NAME ||
                                  col.id === COL_TOTAL ||
                                  col.id === COL_SCAN_TIME
                                ? 'text-ink'
                                : 'text-ink-2';

                        if (col.id === COL_ORDER_NO) {
                          const cleanOrderNo = String(rawVal ?? '').trim();
                          const orderLink = cleanOrderNo
                            ? `https://evaeva.vrich619.com/order?id=${encodeURIComponent(cleanOrderNo)}`
                            : null;
                          return (
                            <td
                              key={col.id}
                              className={`px-3 py-2 whitespace-nowrap ${
                                !isLast ? 'border-r border-line' : ''
                              }`}
                            >
                              {orderLink ? (
                                <a
                                  href={orderLink}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  onClick={(e) => e.stopPropagation()}
                                  title={`Open order #${cleanOrderNo}`}
                                  className={`${fontCls} ${
                                    record.isMissing
                                      ? 'text-danger font-medium'
                                      : 'text-primary font-medium'
                                  } hover:underline focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-primary rounded-sm`}
                                >
                                  {disp}
                                </a>
                              ) : (
                                <span className={`${fontCls} ${inkCls}`}>{disp}</span>
                              )}
                            </td>
                          );
                        }

                        return (
                          <td
                            key={col.id}
                            className={`px-3 py-2 whitespace-nowrap ${
                              !isLast ? 'border-r border-line' : ''
                            } ${isTransferredPaid ? 'bg-green-100' : ''}`}
                          >
                            <span
                              className={`${fontCls} ${inkCls}`}
                              title={raw.length > 36 ? raw : undefined}
                            >
                              {disp}
                            </span>
                          </td>
                        );
                      })}
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>
    </section>
  );
};
