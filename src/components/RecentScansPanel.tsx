import React, { useState } from 'react';
import { ScanLogEntry, ScanLogStatus } from '@/src/types/orders';

interface RecentScansPanelProps {
  entries: ScanLogEntry[];
  onSelectEntry: (entry: ScanLogEntry) => void;
  onClearLog: () => void;
}

const STATUS_META: Record<ScanLogStatus, { label: string; className: string }> = {
  found: { label: 'Pulled', className: 'text-success' },
  duplicate: { label: 'Duplicate', className: 'text-warning' },
  missing: { label: 'Missing', className: 'text-danger' },
};

function formatScanTime(timestampMs: number): string {
  try {
    return new Date(timestampMs).toLocaleTimeString('en-GB', {
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false,
    });
  } catch {
    return '--:--:--';
  }
}

function formatScanDateTitle(timestampMs: number): string {
  try {
    return new Date(timestampMs).toLocaleString();
  } catch {
    return '';
  }
}

export const RecentScansPanel: React.FC<RecentScansPanelProps> = ({
  entries,
  onSelectEntry,
  onClearLog,
}) => {
  const [isCollapsed, setIsCollapsed] = useState(false);

  return (
    <aside
      id="recent-scans-panel"
      aria-label="Recent barcode scan activity"
      className={`shrink-0 bg-surface border border-line rounded-md flex flex-col overflow-hidden transition-colors duration-state-change ${
        isCollapsed ? 'w-full lg:w-44 self-start' : 'w-full lg:w-56 xl:w-64 min-h-0'
      }`}
    >
      <header className="px-3 py-2 bg-secondary text-on-secondary border-b-2 border-b-accent flex items-center justify-between gap-2 shrink-0">
        <div className="min-w-0 flex items-baseline gap-1.5">
          <h2 className="font-headline text-label-lg text-on-secondary truncate">
            Recent Scans
          </h2>
          <span className="font-mono text-[11px] text-accent font-semibold tabular-nums shrink-0">
            {entries.length}/10
          </span>
        </div>

        <div className="flex items-center gap-0.5 shrink-0">
          {!isCollapsed && entries.length > 0 && (
            <button
              id="clear-recent-scans-btn"
              type="button"
              onClick={onClearLog}
              title="Clear recent scan log"
              className="px-1.5 py-0.5 rounded text-[11px] font-medium text-on-secondary/80 hover:text-accent hover:bg-primary/60 transition-colors whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-accent"
            >
              Clear
            </button>
          )}
          <button
            id="toggle-recent-scans-btn"
            type="button"
            onClick={() => setIsCollapsed((prev) => !prev)}
            aria-expanded={!isCollapsed}
            aria-label={isCollapsed ? 'Expand recent scans panel' : 'Collapse recent scans panel'}
            title={isCollapsed ? 'Show recent scans' : 'Hide recent scans'}
            className="inline-flex items-center justify-center w-6 h-6 rounded text-on-secondary/85 hover:text-accent hover:bg-primary/60 transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-accent"
          >
            <span className="material-symbols-outlined text-base" aria-hidden="true">
              {isCollapsed ? 'chevron_left' : 'chevron_right'}
            </span>
          </button>
        </div>
      </header>

      {!isCollapsed && (
        <div className="flex-1 min-h-0 overflow-y-auto max-h-40 lg:max-h-none">
          {entries.length === 0 ? (
            <div className="px-3 py-5 text-center flex flex-col items-center gap-1">
              <span
                className="material-symbols-outlined text-xl text-primary bg-primary-soft rounded p-1.5"
                aria-hidden="true"
              >
                barcode_scanner
              </span>
              <p className="font-body text-xs text-ink-2">
                No scans logged yet.
              </p>
              <p className="font-body text-[11px] text-ink-2">
                Last 10 scanned barcodes appear here.
              </p>
            </div>
          ) : (
            <ul id="recent-scans-list" className="divide-y divide-line">
              {entries.map((entry, idx) => {
                const statusInfo = STATUS_META[entry.status];
                const secondaryText =
                  entry.customerName ||
                  entry.sourceLabel ||
                  (entry.status === 'missing' ? 'No data in Excel' : 'Matched order');

                return (
                  <li key={entry.id}>
                    <button
                      type="button"
                      onClick={() => onSelectEntry(entry)}
                      title={`Inspect order ${entry.orderNo}`}
                      className="w-full text-left px-3 py-1.5 hover:bg-accent-soft/45 transition-colors duration-state-change ease-state-change focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-primary flex flex-col gap-0.5"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-mono text-xs font-semibold text-ink tabular-nums truncate">
                          <span className="text-ink-2 font-normal mr-1">
                            {idx + 1}.
                          </span>
                          {entry.orderNo}
                        </span>
                        <time
                          dateTime={new Date(entry.scannedAt).toISOString()}
                          title={formatScanDateTitle(entry.scannedAt)}
                          className="font-mono text-[10px] text-ink-2 tabular-nums whitespace-nowrap shrink-0"
                        >
                          {formatScanTime(entry.scannedAt)}
                        </time>
                      </div>

                      <div className="flex items-center justify-between gap-2 text-[11px]">
                        <span className="font-body text-ink-2 truncate">
                          {secondaryText}
                        </span>
                        <span
                          className={`font-label font-medium whitespace-nowrap shrink-0 ${statusInfo.className}`}
                        >
                          {statusInfo.label}
                        </span>
                      </div>
                    </button>
                  </li>
                );
              })}
            </ul>
          )}
        </div>
      )}
    </aside>
  );
};
