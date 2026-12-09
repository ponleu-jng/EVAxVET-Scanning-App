import * as XLSX from 'xlsx';
import { EXCEL_HEADERS } from '@/src/data/initialOrders';
import {
  COL_AMOUNT,
  COL_DELIVERY_FEE,
  COL_DEPOSIT,
  COL_DISCOUNT,
  COL_NO,
  COL_PRICE,
  COL_TOTAL,
  COL_TRANSFERRED,
  ColumnConfig,
  ExportFormat,
  OrderRow,
  OrderStats,
} from '@/src/types/orders';

const MONEY_COLUMN_INDICES = new Set<number>([
  COL_AMOUNT,
  COL_DISCOUNT,
  COL_DELIVERY_FEE,
  COL_TOTAL,
  COL_TRANSFERRED,
  COL_DEPOSIT,
  COL_PRICE,
]);

export function parseMoneyNumber(value: string | number | null | undefined): number {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : 0;
  }
  const raw = String(value ?? '').trim();
  if (!raw) return 0;

  let cleaned = raw.replace(/[^\d.,-]/g, '');
  if (!cleaned) return 0;

  if (!cleaned.includes('.') && /^-?\d+,\d{1,2}$/.test(cleaned)) {
    cleaned = cleaned.replace(',', '.');
  } else {
    cleaned = cleaned.replace(/,/g, '');
  }

  const num = Number.parseFloat(cleaned);
  return Number.isFinite(num) ? num : 0;
}

export function formatTableMoneyCell(value: string | undefined): string {
  const raw = String(value ?? '').trim();
  if (!raw) return '—';

  let cleaned = raw.replace(/[^\d.,-]/g, '');
  if (!cleaned) return raw;

  if (!cleaned.includes('.') && /^-?\d+,\d{1,2}$/.test(cleaned)) {
    cleaned = cleaned.replace(',', '.');
  } else {
    cleaned = cleaned.replace(/,/g, '');
  }

  if (!/^-?\d+(\.\d+)?$/.test(cleaned)) return raw;
  const num = Number.parseFloat(cleaned);
  if (!Number.isFinite(num)) return raw;

  return num.toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 4,
  });
}

export function computeOrderStats(orders: OrderRow[]): OrderStats {
  let totalAmount = 0;
  let totalTransferred = 0;
  let totalCod = 0;

  for (let i = 0; i < orders.length; i++) {
    const rawTotal = String(orders[i][COL_TOTAL] ?? '').trim();
    const rawAmount = String(orders[i][COL_AMOUNT] ?? '').trim();
    const t = rawTotal
      ? parseMoneyNumber(rawTotal)
      : rawAmount
        ? Math.max(
            0,
            parseMoneyNumber(rawAmount) -
              parseMoneyNumber(orders[i][COL_DISCOUNT]) +
              parseMoneyNumber(orders[i][COL_DELIVERY_FEE])
          )
        : 0;
    const tr = parseMoneyNumber(orders[i][COL_TRANSFERRED]);
    totalAmount += t;
    totalTransferred += tr;
    totalCod += Math.max(0, t - tr);
  }

  return {
    totalPackage: orders.length,
    totalAmount,
    totalTransferred,
    totalCod,
  };
}

export function formatMoney(num: number): string {
  return (
    '$' +
    Number(num || 0).toLocaleString('en-US', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    })
  );
}

function normalizeHeaderKey(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]/g, '');
}

const HEADER_ALIASES: Record<string, string[]> = {
  orderno: ['orderno', 'ordernumber', 'orderid', 'ordercode'],
  no: ['no', 'rowno', 'index'],
  facebookname: ['facebookname', 'fbname', 'facebook'],
  customername: ['customername', 'customer', 'admin'],
  telephone: ['telephone', 'phone', 'tel', 'phonenumber', 'mobile'],
  totalquantity: ['totalquantity', 'totalqty', 'qtytotal'],
  deliveryfee: ['deliveryfee', 'shippingfee', 'delivery'],
  total: ['total', 'totalamount', 'grandtotal', 'totalusd', 'nettotal', 'totalprice'],
  transferred: ['transferred', 'transfer', 'paid', 'paidamount', 'transferredamount'],
  bankaccount: ['bankaccount', 'accountno'],
  productcode: ['productcode', 'sku', 'itemcode'],
};

function findBestHeaderRow(rawRows: unknown[][]): number {
  const expectedNormalized = new Set(EXCEL_HEADERS.map(normalizeHeaderKey));
  let bestRow = 0;
  let bestScore = -1;

  const limit = Math.min(10, rawRows.length);
  for (let r = 0; r < limit; r++) {
    const row = rawRows[r] || [];
    let score = 0;
    for (const cell of row) {
      const key = normalizeHeaderKey(String(cell ?? ''));
      if (!key) continue;
      if (expectedNormalized.has(key) || HEADER_ALIASES.orderno.includes(key)) {
        score++;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
    }
  }
  return bestRow;
}

export function parseSpreadsheetBuffer(buffer: ArrayBuffer): OrderRow[] {
  const workbook = XLSX.read(buffer, { type: 'array', raw: false });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('No worksheets found in the spreadsheet file.');
  }

  const sheet = workbook.Sheets[firstSheetName];
  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: '',
    raw: false,
  });
  const unformattedRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: '',
    raw: true,
  });

  if (rawRows.length <= 1) {
    return [];
  }

  const headerRowIdx = findBestHeaderRow(rawRows);
  const rawHeaderCells = rawRows[headerRowIdx] || [];
  const fileHeadersExact = rawHeaderCells.map((cell) =>
    String(cell ?? '').trim().toLowerCase()
  );
  const fileHeadersNorm = rawHeaderCells.map((cell) =>
    normalizeHeaderKey(String(cell ?? ''))
  );

  // Map each of the 38 expected headers by exact match, normalized/alias match, or positional fallback (only when file has no recognized headers)
  let matchedByNameCount = 0;
  const headerIndexMap = EXCEL_HEADERS.map((expected) => {
    const exactLower = expected.trim().toLowerCase();
    const exactIdx = fileHeadersExact.indexOf(exactLower);
    if (exactIdx !== -1) {
      matchedByNameCount++;
      return exactIdx;
    }

    const norm = normalizeHeaderKey(expected);
    const normIdx = fileHeadersNorm.indexOf(norm);
    if (normIdx !== -1) {
      matchedByNameCount++;
      return normIdx;
    }

    const aliases = HEADER_ALIASES[norm];
    if (aliases) {
      for (const alias of aliases) {
        const aliasIdx = fileHeadersNorm.indexOf(alias);
        if (aliasIdx !== -1) {
          matchedByNameCount++;
          return aliasIdx;
        }
      }
    }

    return -1;
  });

  const resolvedHeaderIndexMap =
    matchedByNameCount > 0
      ? headerIndexMap
      : EXCEL_HEADERS.map((_, defaultIdx) =>
          defaultIdx < fileHeadersExact.length ? defaultIdx : -1
        );

  const parsedRows: OrderRow[] = [];
  for (let r = headerRowIdx + 1; r < rawRows.length; r++) {
    const row = rawRows[r] || [];
    const rawValueRow = unformattedRows[r] || [];
    const hasContent = row.some((c) => String(c ?? '').trim() !== '');
    if (!hasContent) continue;

    const firstRawCell = String(row[0] ?? '').trim();
    if (
      firstRawCell === 'SUMMARY TOTALS' ||
      /^Total Package:\s*\d+/i.test(firstRawCell)
    ) {
      continue;
    }

    const normalizedRow: string[] = resolvedHeaderIndexMap.map((srcIdx, targetIdx) => {
      if (srcIdx === -1) return '';
      const val = row[srcIdx];
      const unformattedVal = rawValueRow[srcIdx];
      let str = val !== undefined && val !== null ? String(val).trim() : '';

      // Preserve exact Excel numeric decimals on money columns even if Excel's display format rounds to integers
      if (MONEY_COLUMN_INDICES.has(targetIdx)) {
        if (typeof unformattedVal === 'number' && Number.isFinite(unformattedVal)) {
          return String(Number(unformattedVal.toFixed(6)));
        }
        if (str) {
          let cleaned = str.replace(/[^\d.,-]/g, '');
          if (cleaned) {
            if (!cleaned.includes('.') && /^-?\d+,\d{1,2}$/.test(cleaned)) {
              cleaned = cleaned.replace(',', '.');
            } else {
              cleaned = cleaned.replace(/,/g, '');
            }
            if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
              return cleaned;
            }
          }
        }
      }

      // Clean Excel float formatting on integer Order No. values (e.g. "1072750.0" -> "1072750")
      if (targetIdx === 0 && /^\d+\.0+$/.test(str)) {
        str = str.replace(/\.0+$/, '');
      }
      return str;
    });

    const orderNoCell = (normalizedRow[0] ?? '').trim();
    const noCell = (normalizedRow[COL_NO] ?? '').trim();
    if (
      /^Packages:\s*\d+$/i.test(orderNoCell) ||
      orderNoCell === 'SUMMARY TOTALS' ||
      /^Total Package:\s*\d+/i.test(orderNoCell) ||
      noCell === 'SUMMARY TOTALS' ||
      /^Total Package:\s*\d+/i.test(noCell)
    ) {
      continue;
    }

    parsedRows.push(normalizedRow);
  }

  return parsedRows;
}

export async function parseSpreadsheetFile(file: File): Promise<OrderRow[]> {
  const buffer = await file.arrayBuffer();
  return parseSpreadsheetBuffer(buffer);
}

export function estimateExportSize(
  rowCount: number,
  colCount: number,
  format: ExportFormat,
  includeSummary: boolean
): string {
  const effectiveRows = rowCount + (includeSummary ? 2 : 1);
  const bytesPerCell = format === 'xlsx' ? 14 : 11;
  const overhead = format === 'xlsx' ? 2400 : 120;
  const bytes = Math.max(400, effectiveRows * colCount * bytesPerCell + overhead);

  if (bytes >= 1024 * 1024) {
    return `~${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  }
  return `~${(bytes / 1024).toFixed(1)} KB`;
}

function escapeDelimitedCell(value: string, delimiter: string): string {
  const s = String(value ?? '');
  if (
    s.includes(delimiter) ||
    s.includes('"') ||
    s.includes('\n') ||
    s.includes('\r')
  ) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
}

export interface ExportOptions {
  rows: OrderRow[];
  columns: ColumnConfig[];
  format: ExportFormat;
  filename: string;
  includeSummary: boolean;
}

export function buildExportBlob({
  rows,
  columns,
  format,
  filename,
  includeSummary,
}: ExportOptions): { blob: Blob; mimeType: string; safeFilename: string } {
  const headers = columns.map((c) => c.label);
  const colIndices = columns.map((c) => c.id);

  const matrix: (string | number)[][] = [
    headers,
    ...rows.map((row, rowIdx) =>
      colIndices.map((idx) => (idx === COL_NO ? String(rowIdx + 1) : (row[idx] ?? '')))
    ),
  ];

  if (includeSummary) {
    const stats = computeOrderStats(rows);
    matrix.push([]);
    const summaryRow = columns.map((col, idx) => {
      if (idx === 0) return 'SUMMARY TOTALS';
      if (col.label === 'Order No.') return `Packages: ${stats.totalPackage}`;
      if (col.label === 'Total') return Number(stats.totalAmount.toFixed(2));
      if (col.label === 'Transferred') return Number(stats.totalTransferred.toFixed(2));
      if (col.label === 'Comment') return `COD: ${formatMoney(stats.totalCod)}`;
      return '';
    });
    if (columns.length > 0 && summaryRow[0] === 'SUMMARY TOTALS') {
      summaryRow[0] = `Total Package: ${stats.totalPackage} | Amount: ${formatMoney(stats.totalAmount)} | Transferred: ${formatMoney(stats.totalTransferred)} | COD: ${formatMoney(stats.totalCod)}`;
    }
    matrix.push(summaryRow);
  }

  const rawName = filename.trim() || `orders-export.${format}`;
  const expectedExt = `.${format}`;
  const safeFilename = rawName.toLowerCase().endsWith(expectedExt)
    ? rawName
    : `${rawName}${expectedExt}`;

  if (format === 'xlsx') {
    const worksheet = XLSX.utils.aoa_to_sheet(matrix);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Orders');
    const arrayBuffer = XLSX.write(workbook, {
      bookType: 'xlsx',
      type: 'array',
    }) as ArrayBuffer;
    const mimeType =
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    return {
      blob: new Blob([arrayBuffer], { type: mimeType }),
      mimeType,
      safeFilename,
    };
  }

  const delimiter = format === 'tsv' ? '\t' : ',';
  const lines = matrix.map((row) =>
    row.map((cell) => escapeDelimitedCell(String(cell ?? ''), delimiter)).join(delimiter)
  );
  const content = '\uFEFF' + lines.join('\r\n');
  const mimeType =
    format === 'tsv'
      ? 'text/tab-separated-values;charset=utf-8;'
      : 'text/csv;charset=utf-8;';

  return {
    blob: new Blob([content], { type: mimeType }),
    mimeType,
    safeFilename,
  };
}

export function exportOrdersFile(options: ExportOptions): void {
  const { blob, safeFilename } = buildExportBlob(options);
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = safeFilename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
