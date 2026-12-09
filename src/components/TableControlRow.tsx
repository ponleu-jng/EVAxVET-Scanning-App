import React from 'react';

interface TableControlRowProps {
  renderedCount: number;
  totalFilteredCount: number;
  sourceFilename: string;
  onOpenExportModal: () => void;
}

export const TableControlRow: React.FC<TableControlRowProps> = ({
  renderedCount,
  totalFilteredCount,
  sourceFilename,
  onOpenExportModal,
}) => {
  let summaryText = '';
  if (totalFilteredCount === 0) {
    summaryText = 'Showing 0 of 0 orders';
  } else if (renderedCount < totalFilteredCount) {
    summaryText = `Loaded ${renderedCount.toLocaleString('en-US')} of ${totalFilteredCount.toLocaleString('en-US')} orders · Scroll table to load more`;
  } else {
    summaryText = `Showing all ${totalFilteredCount.toLocaleString('en-US')} orders`;
  }

  return (
    <section
      aria-label="Order table status"
      className="flex flex-wrap items-center justify-between gap-gutter-md bg-surface border border-line rounded-md px-gutter-md py-2.5"
    >
      <div className="flex items-center gap-gutter-sm">
        <span
          id="pagination-summary"
          className="font-mono text-mono-sm text-ink-2 tabular-nums"
        >
          {summaryText}
        </span>
      </div>
      <div className="flex flex-wrap items-center gap-gutter-md">
        <span id="imported-file-label" className="font-body text-body-sm text-ink-2">
          Source: {sourceFilename}
        </span>
        <button
          type="button"
          onClick={onOpenExportModal}
          className="inline-flex items-center gap-gutter-xs px-2.5 py-1 rounded bg-surface-2 text-ink border border-line hover:bg-line/50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
        >
          <span className="material-symbols-outlined text-base text-ink-2" aria-hidden="true">
            download
          </span>
          <span className="font-label text-label-md">Export Data</span>
        </button>
      </div>
    </section>
  );
};
