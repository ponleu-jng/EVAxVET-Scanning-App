export type OrderRow = string[];

export interface OrderRecord {
  id: string;
  cells: OrderRow;
  isMissing?: boolean;
}

export interface ExcelSourceFile {
  id: string;
  filename: string;
  records: OrderRecord[];
  isDefault?: boolean;
}

export interface ColumnConfig {
  id: number;
  label: string;
  isMono: boolean;
  visible: boolean;
  pinned?: boolean;
}

export type StatusFilter =
  | 'all'
  | 'transferred'
  | 'cod'
  | 'printed'
  | 'unprinted'
  | 'checkout';

export type SortDirection = 'asc' | 'desc' | null;

export interface SortState {
  columnId: number | null;
  direction: SortDirection;
}

export interface OrderStats {
  totalPackage: number;
  totalAmount: number;
  totalTransferred: number;
  totalCod: number;
}

export type ExportFormat = 'xlsx' | 'csv' | 'tsv';
export type ExportRowScope = 'all' | 'filtered' | 'selected';
export type ExportColScope = 'visible' | 'all';

export interface SheetSyncConfig {
  enabled: boolean;
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl?: string;
  sheetName: string;
  includeMissing: boolean;
  saveAllColumns?: boolean;
}

export type ScanLogStatus = 'found' | 'duplicate' | 'missing';

export interface ScanLogEntry {
  id: string;
  orderNo: string;
  scannedAt: number;
  status: ScanLogStatus;
  sourceLabel?: string;
  customerName?: string;
  total?: string;
}

export const COL_ORDER_NO = 0;
export const COL_NO = 1;
export const COL_DATE = 2;
export const COL_FB_NAME = 3;
export const COL_CUSTOMER_NAME = 4;
export const COL_ADDRESS = 5;
export const COL_TELEPHONE = 6;
export const COL_REMARK = 7;
export const COL_COURIER = 8;
export const COL_TRACKING = 9;
export const COL_TOTAL_QTY = 15;
export const COL_AMOUNT = 16;
export const COL_DISCOUNT = 17;
export const COL_DELIVERY_FEE = 18;
export const COL_TOTAL = 19;
export const COL_BANK_ACCOUNT = 20;
export const COL_TRANSFERRED = 21;
export const COL_TRANSFER_TIME = 22;
export const COL_SLIPS_TIME = 23;
export const COL_HAVE_DEPOSIT = 24;
export const COL_DEPOSIT = 25;
export const COL_PRODUCT_CODE = 26;
export const COL_DESCRIPTION = 27;
export const COL_COMMENT = 28;
export const COL_QUANTITY = 29;
export const COL_PRICE = 30;
export const COL_DATETIME = 31;
export const COL_PRINTED = 32;
export const COL_CHECKOUT = 33;
export const COL_CHECKOUT_TIME = 34;
export const COL_STOCK_CODE = 35;
export const COL_ACCOUNT_ID = 36;
export const COL_PAGE_ID = 37;
export const COL_SCAN_TIME = 38;
