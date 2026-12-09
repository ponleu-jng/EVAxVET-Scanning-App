import React, { useEffect, useState } from 'react';
import { EXCEL_HEADERS } from '@/src/data/initialOrders';
import {
  COL_ACCOUNT_ID,
  COL_ADDRESS,
  COL_AMOUNT,
  COL_BANK_ACCOUNT,
  COL_CHECKOUT,
  COL_COMMENT,
  COL_COURIER,
  COL_CUSTOMER_NAME,
  COL_DATE,
  COL_DATETIME,
  COL_DELIVERY_FEE,
  COL_DESCRIPTION,
  COL_DISCOUNT,
  COL_FB_NAME,
  COL_NO,
  COL_ORDER_NO,
  COL_PAGE_ID,
  COL_PRICE,
  COL_PRINTED,
  COL_PRODUCT_CODE,
  COL_QUANTITY,
  COL_REMARK,
  COL_TELEPHONE,
  COL_TOTAL,
  COL_TOTAL_QTY,
  COL_TRACKING,
  COL_TRANSFERRED,
  OrderRecord,
} from '@/src/types/orders';
import { formatMoney } from '@/src/utils/excelUtils';

interface OrderFormModalProps {
  isOpen: boolean;
  mode: 'create' | 'edit';
  initialRecord: OrderRecord | null;
  nextOrderNo: string;
  onClose: () => void;
  onSave: (cells: string[], existingId?: string) => void;
  onDelete?: (id: string) => void;
}

function buildEmptyOrder(nextOrderNo: string): string[] {
  const row = new Array(EXCEL_HEADERS.length).fill('');
  const today = new Date().toISOString().slice(0, 10);
  const nowTime = `${today} ${new Date().toTimeString().slice(0, 5)}`;
  row[COL_ORDER_NO] = nextOrderNo;
  row[COL_NO] = '1';
  row[COL_DATE] = today;
  row[COL_TOTAL_QTY] = '1';
  row[COL_AMOUNT] = '0';
  row[COL_DISCOUNT] = '0';
  row[COL_DELIVERY_FEE] = '1';
  row[COL_TOTAL] = '1';
  row[COL_BANK_ACCOUNT] = '009284252';
  row[COL_TRANSFERRED] = '0';
  row[COL_QUANTITY] = '1';
  row[COL_PRICE] = '0';
  row[COL_DATETIME] = nowTime;
  row[COL_PRINTED] = '0';
  row[COL_CHECKOUT] = '0';
  row[COL_ACCOUNT_ID] = '30713';
  row[COL_PAGE_ID] = '1428696317174790';
  return row;
}

export const OrderFormModal: React.FC<OrderFormModalProps> = ({
  isOpen,
  mode,
  initialRecord,
  nextOrderNo,
  onClose,
  onSave,
  onDelete,
}) => {
  const [cells, setCells] = useState<string[]>(() => buildEmptyOrder(nextOrderNo));

  useEffect(() => {
    if (isOpen) {
      if (mode === 'edit' && initialRecord) {
        const copy = EXCEL_HEADERS.map((_, i) => initialRecord.cells[i] ?? '');
        setCells(copy);
      } else {
        setCells(buildEmptyOrder(nextOrderNo));
      }
    }
  }, [isOpen, mode, initialRecord, nextOrderNo]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', handleKey);
    return () => document.removeEventListener('keydown', handleKey);
  }, [isOpen, onClose]);

  if (!isOpen) return null;

  const updateCell = (colIdx: number, val: string) => {
    setCells((prev) => {
      const next = [...prev];
      next[colIdx] = val;
      if (
        colIdx === COL_AMOUNT ||
        colIdx === COL_DISCOUNT ||
        colIdx === COL_DELIVERY_FEE
      ) {
        const amt = parseFloat(next[COL_AMOUNT] || '0') || 0;
        const disc = parseFloat(next[COL_DISCOUNT] || '0') || 0;
        const fee = parseFloat(next[COL_DELIVERY_FEE] || '0') || 0;
        const total = Math.max(0, amt - disc + fee);
        next[COL_TOTAL] = Number.isInteger(total)
          ? String(total)
          : total.toFixed(2);
      }
      return next;
    });
  };

  const totalNum = parseFloat(cells[COL_TOTAL] || '0') || 0;
  const transNum = parseFloat(cells[COL_TRANSFERRED] || '0') || 0;
  const codNum = Math.max(0, totalNum - transNum);

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    onSave(cells, mode === 'edit' ? initialRecord?.id : undefined);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-page-margin">
      <div aria-hidden="true" onClick={onClose} className="fixed inset-0 bg-background/50" />
      <div aria-hidden="true" onClick={onClose} className="fixed inset-0 bg-ink/40" />

      <section
        role="dialog"
        aria-modal="true"
        aria-labelledby="order-form-title"
        className="relative z-10 w-full max-w-3xl bg-surface border border-line rounded-lg flex flex-col max-h-[90vh]"
      >
        <header className="px-gutter-lg py-gutter-md border-b border-line flex items-center justify-between gap-gutter-md shrink-0">
          <div className="flex flex-col gap-gutter-xs">
            <h1 id="order-form-title" className="font-headline text-headline-md text-ink">
              {mode === 'create' ? 'New Order' : `Order #${cells[COL_ORDER_NO]}`}
            </h1>
            <p className="font-body text-body-sm text-ink-2">
              {mode === 'create'
                ? 'Enter customer, product, and payment details to add a new order row.'
                : 'Inspect or update order fields across the 38-column ledger.'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="inline-flex items-center justify-center w-9 h-9 rounded bg-surface text-ink-2 border border-line hover:bg-surface-2 hover:text-ink transition-colors duration-state-change"
          >
            <span className="material-symbols-outlined text-lg" aria-hidden="true">
              close
            </span>
          </button>
        </header>

        <form onSubmit={handleSubmit} className="flex flex-col overflow-hidden">
          <div className="p-gutter-lg overflow-y-auto flex flex-col gap-gutter-lg">
            {/* Customer & Delivery */}
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-gutter-md">
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Order No.</label>
                <input
                  type="text"
                  required
                  value={cells[COL_ORDER_NO]}
                  onChange={(e) => updateCell(COL_ORDER_NO, e.target.value)}
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Date</label>
                <input
                  type="date"
                  required
                  value={cells[COL_DATE]}
                  onChange={(e) => updateCell(COL_DATE, e.target.value)}
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Telephone</label>
                <input
                  type="text"
                  value={cells[COL_TELEPHONE]}
                  onChange={(e) => updateCell(COL_TELEPHONE, e.target.value)}
                  placeholder="012 345 678"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>

              <div className="flex flex-col gap-1 sm:col-span-2">
                <label className="font-label text-label-md text-ink">Facebook Name</label>
                <input
                  type="text"
                  required
                  value={cells[COL_FB_NAME]}
                  onChange={(e) => updateCell(COL_FB_NAME, e.target.value)}
                  placeholder="Customer Facebook profile name"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Customer Name / Admin</label>
                <input
                  type="text"
                  value={cells[COL_CUSTOMER_NAME]}
                  onChange={(e) => updateCell(COL_CUSTOMER_NAME, e.target.value)}
                  placeholder="Admin - 3"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>

              <div className="flex flex-col gap-1 sm:col-span-2">
                <label className="font-label text-label-md text-ink">Address</label>
                <input
                  type="text"
                  value={cells[COL_ADDRESS]}
                  onChange={(e) => updateCell(COL_ADDRESS, e.target.value)}
                  placeholder="Delivery address / branch"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Courier</label>
                <input
                  type="text"
                  value={cells[COL_COURIER]}
                  onChange={(e) => updateCell(COL_COURIER, e.target.value)}
                  placeholder="VET / J&T"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
            </div>

            <div className="border-t border-line" />

            {/* Product & Item Details */}
            <div className="grid grid-cols-1 sm:grid-cols-4 gap-gutter-md">
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Product Code</label>
                <input
                  type="text"
                  value={cells[COL_PRODUCT_CODE]}
                  onChange={(e) => updateCell(COL_PRODUCT_CODE, e.target.value)}
                  placeholder="A775"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1 sm:col-span-2">
                <label className="font-label text-label-md text-ink">Description</label>
                <input
                  type="text"
                  value={cells[COL_DESCRIPTION]}
                  onChange={(e) => updateCell(COL_DESCRIPTION, e.target.value)}
                  placeholder="Product description"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Total Quantity</label>
                <input
                  type="number"
                  min="0"
                  step="1"
                  value={cells[COL_TOTAL_QTY]}
                  onChange={(e) => {
                    updateCell(COL_TOTAL_QTY, e.target.value);
                    updateCell(COL_QUANTITY, e.target.value);
                  }}
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>

              <div className="flex flex-col gap-1 sm:col-span-2">
                <label className="font-label text-label-md text-ink">Comment</label>
                <input
                  type="text"
                  value={cells[COL_COMMENT]}
                  onChange={(e) => updateCell(COL_COMMENT, e.target.value)}
                  placeholder="Item comment / note"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1 sm:col-span-2">
                <label className="font-label text-label-md text-ink">Remark</label>
                <input
                  type="text"
                  value={cells[COL_REMARK]}
                  onChange={(e) => updateCell(COL_REMARK, e.target.value)}
                  placeholder="Packing or delivery remark"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-body text-body-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
            </div>

            <div className="border-t border-line" />

            {/* Financials & Status */}
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-gutter-md">
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Amount ($)</label>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  value={cells[COL_AMOUNT]}
                  onChange={(e) => {
                    updateCell(COL_AMOUNT, e.target.value);
                    updateCell(COL_PRICE, e.target.value);
                  }}
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Discount ($)</label>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  value={cells[COL_DISCOUNT]}
                  onChange={(e) => updateCell(COL_DISCOUNT, e.target.value)}
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Delivery Fee ($)</label>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  value={cells[COL_DELIVERY_FEE]}
                  onChange={(e) => updateCell(COL_DELIVERY_FEE, e.target.value)}
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Total ($)</label>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  value={cells[COL_TOTAL]}
                  onChange={(e) => updateCell(COL_TOTAL, e.target.value)}
                  className="px-3 py-1.5 rounded bg-surface border border-line font-mono text-mono-sm text-ink font-semibold focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Transferred ($)</label>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  value={cells[COL_TRANSFERRED]}
                  onChange={(e) => updateCell(COL_TRANSFERRED, e.target.value)}
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-gutter-md items-center pt-1">
              <div className="flex flex-col gap-1">
                <label className="font-label text-label-md text-ink">Tracking Number</label>
                <input
                  type="text"
                  value={cells[COL_TRACKING]}
                  onChange={(e) => updateCell(COL_TRACKING, e.target.value)}
                  placeholder="Optional tracking ID"
                  className="px-3 py-1.5 rounded bg-surface-2 border border-line font-mono text-mono-sm text-ink focus:border-primary focus:outline-none"
                />
              </div>
              <div className="flex items-center gap-6 pt-4">
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={cells[COL_PRINTED] === '1'}
                    onChange={(e) =>
                      updateCell(COL_PRINTED, e.target.checked ? '1' : '0')
                    }
                    className="w-4 h-4 rounded-sm border-line text-primary focus:ring-primary accent-primary"
                  />
                  <span className="font-label text-label-md text-ink">Printed</span>
                </label>
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={cells[COL_CHECKOUT] === '1'}
                    onChange={(e) =>
                      updateCell(COL_CHECKOUT, e.target.checked ? '1' : '0')
                    }
                    className="w-4 h-4 rounded-sm border-line text-primary focus:ring-primary accent-primary"
                  />
                  <span className="font-label text-label-md text-ink">Checked Out</span>
                </label>
              </div>
              <div className="flex items-center justify-end gap-2 pt-4 font-mono text-mono-sm text-ink-2 tabular-nums">
                <span>COD Balance:</span>
                <span className="text-ink font-semibold">{formatMoney(codNum)}</span>
              </div>
            </div>
          </div>

          <footer className="px-gutter-lg py-gutter-md bg-surface-2 border-t border-line rounded-b-lg flex flex-wrap items-center justify-between gap-gutter-md shrink-0">
            <div>
              {mode === 'edit' && initialRecord && onDelete && (
                <button
                  type="button"
                  onClick={() => {
                    onDelete(initialRecord.id);
                    onClose();
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded bg-surface text-danger border border-line hover:bg-danger-soft transition-colors duration-state-change whitespace-nowrap shrink-0"
                >
                  <span className="material-symbols-outlined text-base" aria-hidden="true">
                    delete
                  </span>
                  <span className="font-label text-label-md">Delete Order</span>
                </button>
              )}
            </div>

            <div className="flex items-center gap-gutter-sm">
              <button
                type="button"
                onClick={onClose}
                className="inline-flex items-center justify-center px-3 py-1.5 rounded bg-surface text-ink border border-line hover:bg-surface-2 transition-colors duration-state-change whitespace-nowrap shrink-0"
              >
                <span className="font-label text-label-md">Cancel</span>
              </button>
              <button
                type="submit"
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-1.5 rounded bg-primary text-on-primary hover:bg-primary-hover transition-colors duration-state-change whitespace-nowrap shrink-0"
              >
                <span className="font-label text-label-md">
                  {mode === 'create' ? 'Create Order' : 'Save Changes'}
                </span>
              </button>
            </div>
          </footer>
        </form>
      </section>
    </div>
  );
};
