import React, { useEffect, useRef, useState } from 'react';
import { COL_ORDER_NO, OrderRecord } from '@/src/types/orders';

const REQUIRED_DELETE_PIN = '1234';

interface DeleteSheetPinModalProps {
  isOpen: boolean;
  targetRecords: OrderRecord[];
  sheetTitle?: string;
  sheetName?: string;
  isDeleting?: boolean;
  errorMessage?: string | null;
  onClose: () => void;
  onConfirmDelete: () => void | Promise<void>;
}

export const DeleteSheetPinModal: React.FC<DeleteSheetPinModalProps> = ({
  isOpen,
  targetRecords,
  sheetTitle,
  sheetName,
  isDeleting = false,
  errorMessage = null,
  onClose,
  onConfirmDelete,
}) => {
  const [pinValue, setPinValue] = useState('');
  const [pinError, setPinError] = useState<string | null>(null);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!isOpen) {
      setPinValue('');
      setPinError(null);
      return;
    }
    setPinValue('');
    setPinError(null);
    const timer = window.setTimeout(() => {
      inputRef.current?.focus();
    }, 30);
    return () => window.clearTimeout(timer);
  }, [isOpen]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isDeleting) {
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, isDeleting, onClose]);

  if (!isOpen || targetRecords.length === 0) return null;

  const orderNos = targetRecords
    .map((r) => (r.cells[COL_ORDER_NO] || '').trim())
    .filter(Boolean);
  const previewNos = orderNos.slice(0, 5);
  const remainingCount = Math.max(0, orderNos.length - previewNos.length);

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (isDeleting) return;

    if (pinValue.trim() !== REQUIRED_DELETE_PIN) {
      setPinError('Incorrect PIN code. Please try again.');
      inputRef.current?.focus();
      inputRef.current?.select();
      return;
    }

    setPinError(null);
    void onConfirmDelete();
  };

  const activeError = pinError || errorMessage;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="delete-sheet-pin-title"
      className="fixed inset-0 z-[60] flex items-center justify-center p-4 bg-ink/45 backdrop-blur-[1px]"
      onClick={() => {
        if (!isDeleting) onClose();
      }}
    >
      <div
        className="w-full max-w-md bg-surface border border-line rounded-lg shadow-xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <header className="px-5 py-4 border-b border-line flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <span
              className="material-symbols-outlined text-xl text-danger bg-danger-soft p-1.5 rounded-md"
              aria-hidden="true"
            >
              lock
            </span>
            <div>
              <h2 id="delete-sheet-pin-title" className="font-heading text-heading-sm text-ink">
                PIN Required to Delete
              </h2>
              <p className="font-body text-xs text-ink-2">
                Google Sheet data protection
              </p>
            </div>
          </div>

          <button
            type="button"
            disabled={isDeleting}
            onClick={onClose}
            aria-label="Close modal"
            className="p-1 rounded text-ink-2 hover:bg-surface-2 hover:text-ink disabled:opacity-40"
          >
            <span className="material-symbols-outlined text-lg" aria-hidden="true">
              close
            </span>
          </button>
        </header>

        <form onSubmit={handleSubmit} className="px-5 py-4 flex flex-col gap-3.5">
          <p className="font-body text-body-sm text-ink-2">
            You are about to permanently delete{' '}
            <strong className="text-ink">
              {targetRecords.length} {targetRecords.length === 1 ? 'order' : 'orders'}
            </strong>{' '}
            from Google Sheet
            {sheetTitle ? (
              <>
                {' '}
                <strong className="text-ink">&quot;{sheetTitle}&quot;</strong>
                {sheetName ? (
                  <span className="font-mono text-xs text-ink-2"> ({sheetName})</span>
                ) : null}
              </>
            ) : null}
            .
          </p>

          {previewNos.length > 0 && (
            <div className="rounded-md bg-surface-2 border border-line px-3 py-2 flex flex-wrap items-center gap-1.5">
              <span className="font-label text-xs text-ink-2 mr-1">Order No.:</span>
              {previewNos.map((no, idx) => (
                <span
                  key={`${no}-${idx}`}
                  className="px-1.5 py-0.5 rounded bg-surface border border-line font-mono text-xs text-ink"
                >
                  #{no}
                </span>
              ))}
              {remainingCount > 0 && (
                <span className="font-mono text-xs text-ink-2">
                  +{remainingCount} more
                </span>
              )}
            </div>
          )}

          <div className="flex flex-col gap-1.5">
            <label htmlFor="sheet-delete-pin-input" className="font-label text-label-md text-ink">
              Enter PIN Code to Confirm Delete
            </label>
            <input
              ref={inputRef}
              id="sheet-delete-pin-input"
              type="password"
              inputMode="numeric"
              autoComplete="off"
              maxLength={12}
              disabled={isDeleting}
              value={pinValue}
              onChange={(e) => {
                setPinValue(e.target.value);
                if (pinError) setPinError(null);
              }}
              placeholder="••••"
              aria-invalid={Boolean(activeError)}
              className={`w-full px-3 py-2 rounded-md bg-surface-2 border font-mono text-base tracking-[0.25em] text-ink placeholder:tracking-[0.25em] placeholder:text-ink-2 focus:outline-none focus:ring-2 ${
                activeError
                  ? 'border-danger focus:border-danger focus:ring-danger/30'
                  : 'border-line focus:border-primary focus:ring-accent/45'
              }`}
            />
          </div>

          {activeError && (
            <div
              role="alert"
              className="px-3 py-2 rounded-md bg-danger-soft border border-danger/35 text-danger font-body text-xs flex items-center gap-2"
            >
              <span className="material-symbols-outlined text-base shrink-0" aria-hidden="true">
                error
              </span>
              <span>{activeError}</span>
            </div>
          )}

          <footer className="pt-2 flex items-center justify-end gap-2 border-t border-line">
            <button
              type="button"
              disabled={isDeleting}
              onClick={onClose}
              className="px-3.5 py-1.5 rounded bg-surface border border-line font-label text-label-md text-ink hover:bg-surface-2 disabled:opacity-50"
            >
              Cancel
            </button>
            <button
              id="confirm-sheet-delete-pin-btn"
              type="submit"
              disabled={isDeleting || pinValue.trim().length === 0}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 rounded bg-danger text-on-danger hover:opacity-90 disabled:opacity-45 disabled:cursor-not-allowed font-label text-label-md transition-opacity"
            >
              {isDeleting ? (
                <>
                  <span
                    className="material-symbols-outlined text-base animate-spin"
                    aria-hidden="true"
                  >
                    progress_activity
                  </span>
                  <span>Deleting...</span>
                </>
              ) : (
                <>
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    delete_forever
                  </span>
                  <span>Confirm Delete</span>
                </>
              )}
            </button>
          </footer>
        </form>
      </div>
    </div>
  );
};
