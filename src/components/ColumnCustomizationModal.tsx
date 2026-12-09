import React, { useEffect, useMemo, useState } from 'react';
import { ColumnConfig } from '@/src/types/orders';

interface ColumnCustomizationModalProps {
  isOpen: boolean;
  columns: ColumnConfig[];
  defaultColumns: ColumnConfig[];
  onClose: () => void;
  onApply: (updatedColumns: ColumnConfig[]) => void;
}

export const ColumnCustomizationModal: React.FC<ColumnCustomizationModalProps> = ({
  isOpen,
  columns,
  defaultColumns,
  onClose,
  onApply,
}) => {
  const [draftColumns, setDraftColumns] = useState<ColumnConfig[]>(columns);
  const [filterText, setFilterText] = useState('');
  const [draggedId, setDraggedId] = useState<number | null>(null);
  const [dragOverId, setDragOverId] = useState<number | null>(null);
  const [showHiddenColumns, setShowHiddenColumns] = useState(false);
  const [sessionVisibleIds, setSessionVisibleIds] = useState<Set<number>>(
    () => new Set(columns.filter((c) => c.visible || c.pinned).map((c) => c.id))
  );

  useEffect(() => {
    if (isOpen) {
      setDraftColumns(columns.map((c) => ({ ...c })));
      setSessionVisibleIds(
        new Set(columns.filter((c) => c.visible || c.pinned).map((c) => c.id))
      );
      setShowHiddenColumns(false);
      setFilterText('');
      setDraggedId(null);
      setDragOverId(null);
    }
  }, [isOpen, columns]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', handleKey);
    return () => document.removeEventListener('keydown', handleKey);
  }, [isOpen, onClose]);

  const checklistPool = useMemo(() => {
    if (showHiddenColumns) return draftColumns;
    return draftColumns.filter(
      (c) => c.pinned || c.visible || sessionVisibleIds.has(c.id)
    );
  }, [draftColumns, showHiddenColumns, sessionVisibleIds]);

  const hiddenCount = draftColumns.length - draftColumns.filter(
    (c) => c.pinned || c.visible || sessionVisibleIds.has(c.id)
  ).length;

  const filteredColumns = useMemo(() => {
    const q = filterText.trim().toLowerCase();
    if (!q) return checklistPool;
    return checklistPool.filter((c) => c.label.toLowerCase().includes(q));
  }, [checklistPool, filterText]);

  const visibleCount = useMemo(
    () => draftColumns.filter((c) => c.visible).length,
    [draftColumns]
  );

  if (!isOpen) return null;

  const toggleColumn = (id: number) => {
    setDraftColumns((prev) =>
      prev.map((col) =>
        col.id === id && !col.pinned ? { ...col, visible: !col.visible } : col
      )
    );
  };

  const handleSelectAll = () => {
    if (showHiddenColumns) {
      setDraftColumns((prev) => prev.map((col) => ({ ...col, visible: true })));
      return;
    }
    setDraftColumns((prev) =>
      prev.map((col) =>
        col.pinned || sessionVisibleIds.has(col.id) ? { ...col, visible: true } : col
      )
    );
  };

  const handleResetDefault = () => {
    setDraftColumns(defaultColumns.map((c) => ({ ...c })));
    setSessionVisibleIds(
      new Set(defaultColumns.filter((c) => c.visible || c.pinned).map((c) => c.id))
    );
    setShowHiddenColumns(false);
  };

  const handleDrop = (targetId: number) => {
    if (draggedId === null || draggedId === targetId) {
      setDraggedId(null);
      setDragOverId(null);
      return;
    }

    setDraftColumns((prev) => {
      const targetCol = prev.find((c) => c.id === targetId);
      const draggedCol = prev.find((c) => c.id === draggedId);
      if (!targetCol || !draggedCol || targetCol.pinned || draggedCol.pinned) {
        return prev;
      }

      const next = [...prev];
      const fromIndex = next.findIndex((c) => c.id === draggedId);
      const toIndex = next.findIndex((c) => c.id === targetId);
      if (fromIndex === -1 || toIndex === -1) return prev;

      const [moved] = next.splice(fromIndex, 1);
      next.splice(toIndex, 0, moved);
      return next;
    });

    setDraggedId(null);
    setDragOverId(null);
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-page-margin">
      {/* Dimmed Dashboard Backdrop */}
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

      {/* Centered Modal Dialog */}
      <section
        role="dialog"
        aria-modal="true"
        aria-labelledby="modal-title"
        className="relative z-10 w-full max-w-4xl bg-surface border border-line rounded-lg flex flex-col max-h-[90vh]"
      >
        {/* Modal Header */}
        <header className="px-gutter-lg py-gutter-md border-b border-line flex items-center justify-between gap-gutter-md shrink-0">
          <div className="flex flex-col gap-gutter-xs">
            <h1 id="modal-title" className="font-headline text-headline-md text-ink">
              Customize Columns
            </h1>
            <p className="font-body text-body-sm text-ink-2">
              Show, hide, or reorder columns displayed in the order spreadsheet.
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

        {/* Modal Toolbar */}
        <div className="px-gutter-lg py-3 bg-surface-2 border-b border-line flex flex-wrap items-center justify-between gap-gutter-sm shrink-0">
          <div className="relative flex items-center flex-1 min-w-48">
            <span
              className="material-symbols-outlined text-ink-2 text-lg absolute left-2.5 pointer-events-none"
              aria-hidden="true"
            >
              search
            </span>
            <input
              id="column-filter-input"
              type="search"
              value={filterText}
              onChange={(e) => setFilterText(e.target.value)}
              aria-label="Filter columns"
              placeholder="Filter columns"
              className="w-full pl-9 pr-3 py-1.5 rounded bg-surface border border-line text-body-sm font-body text-ink placeholder:text-ink-2 focus:border-primary focus:ring-1 focus:ring-primary focus:outline-none"
            />
          </div>
          <div className="flex flex-wrap items-center gap-gutter-sm">
            {hiddenCount > 0 && (
              <button
                id="toggle-hidden-cols-btn"
                type="button"
                onClick={() => setShowHiddenColumns((prev) => !prev)}
                className={`inline-flex items-center gap-gutter-xs px-3 py-1.5 rounded border transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0 ${
                  showHiddenColumns
                    ? 'bg-primary-soft border-primary text-primary'
                    : 'bg-surface text-ink-2 border-line hover:bg-surface-2 hover:text-ink'
                }`}
              >
                <span className="material-symbols-outlined text-base" aria-hidden="true">
                  {showHiddenColumns ? 'visibility_off' : 'visibility'}
                </span>
                <span className="font-label text-label-md">
                  {showHiddenColumns
                    ? 'Hide Unselected'
                    : `Show Hidden (${hiddenCount})`}
                </span>
              </button>
            )}
            <button
              id="select-all-cols-btn"
              type="button"
              onClick={handleSelectAll}
              className="inline-flex items-center gap-gutter-xs px-3 py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="font-label text-label-md">Select All</span>
            </button>
            <button
              id="reset-default-cols-btn"
              type="button"
              onClick={handleResetDefault}
              className="inline-flex items-center gap-gutter-xs px-3 py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="font-label text-label-md">Reset Default</span>
            </button>
          </div>
        </div>

        {/* Column Checklist */}
        <div
          id="column-checklist"
          className="p-gutter-lg grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-gutter-sm overflow-y-auto"
        >
          {filteredColumns.length === 0 ? (
            <div className="col-span-full py-8 text-center font-body text-body-sm text-ink-2">
              No columns match "{filterText}".
            </div>
          ) : (
            filteredColumns.map((col) => {
              if (col.pinned) {
                return (
                  <label
                    key={col.id}
                    className="flex items-center justify-between gap-gutter-sm px-3 py-2 rounded bg-surface-2 border border-line cursor-not-allowed"
                  >
                    <span className="inline-flex items-center gap-gutter-sm">
                      <input
                        type="checkbox"
                        checked={true}
                        disabled
                        className="w-4 h-4 rounded-sm border-line text-primary focus:ring-primary opacity-70 accent-primary"
                      />
                      <span className="font-label text-label-md text-ink">
                        {col.label}
                      </span>
                    </span>
                    <span className="font-mono text-mono-sm text-ink-2">Pinned</span>
                  </label>
                );
              }

              const isDragTarget = dragOverId === col.id && draggedId !== col.id;
              return (
                <label
                  key={col.id}
                  draggable
                  onDragStart={() => setDraggedId(col.id)}
                  onDragOver={(e) => {
                    e.preventDefault();
                    if (dragOverId !== col.id) setDragOverId(col.id);
                  }}
                  onDragLeave={() => {
                    if (dragOverId === col.id) setDragOverId(null);
                  }}
                  onDrop={(e) => {
                    e.preventDefault();
                    handleDrop(col.id);
                  }}
                  onDragEnd={() => {
                    setDraggedId(null);
                    setDragOverId(null);
                  }}
                  className={`flex items-center justify-between gap-gutter-sm px-3 py-2 rounded border cursor-pointer transition-colors duration-state-change ease-state-change ${
                    isDragTarget
                      ? 'bg-primary-soft border-primary'
                      : 'bg-surface border-line hover:bg-surface-2'
                  } ${draggedId === col.id ? 'opacity-50' : ''}`}
                >
                  <span className="inline-flex items-center gap-gutter-sm min-w-0">
                    <input
                      type="checkbox"
                      checked={col.visible}
                      onChange={() => toggleColumn(col.id)}
                      className="w-4 h-4 rounded-sm border-line text-primary focus:ring-primary accent-primary shrink-0 cursor-pointer"
                    />
                    <span className="font-label text-label-md text-ink truncate">
                      {col.label}
                    </span>
                  </span>
                  <span
                    className="material-symbols-outlined text-ink-2 text-lg cursor-grab active:cursor-grabbing shrink-0"
                    aria-hidden="true"
                  >
                    drag_indicator
                  </span>
                </label>
              );
            })
          )}
        </div>

        {/* Modal Footer */}
        <footer className="px-gutter-lg py-gutter-md bg-surface-2 border-t border-line rounded-b-lg flex flex-wrap items-center justify-between gap-gutter-md shrink-0">
          <span
            id="visible-columns-count"
            className="font-mono text-mono-sm text-ink-2 tabular-nums"
          >
            {visibleCount} of {draftColumns.length} columns visible
          </span>
          <div className="flex items-center gap-gutter-sm">
            <button
              type="button"
              onClick={onClose}
              className="inline-flex items-center justify-center px-3 py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-secondary transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="font-label text-label-md">Cancel</span>
            </button>
            <button
              type="button"
              onClick={() => onApply(draftColumns)}
              className="inline-flex items-center justify-center px-3 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary focus-visible:ring-offset-2 transition-colors duration-state-change ease-state-change whitespace-nowrap shrink-0"
            >
              <span className="font-label text-label-md">Apply Columns</span>
            </button>
          </div>
        </footer>
      </section>
    </div>
  );
};
