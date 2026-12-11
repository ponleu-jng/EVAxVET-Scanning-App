import { EXCEL_HEADERS } from '@/src/data/initialOrders';
import {
  COL_CUSTOMER_NAME,
  COL_DATE,
  COL_DESCRIPTION,
  COL_FB_NAME,
  COL_NO,
  COL_ORDER_NO,
  COL_SCAN_TIME,
  ColumnConfig,
  OrderRecord,
} from '@/src/types/orders';
import {
  DriveAuthError,
  DriveFileItem,
  safeGoogleDriveUrl,
} from '@/src/utils/googleDriveUtils';

export interface SpreadsheetMetadata {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl?: string;
  sheetNames: string[];
}

const HEADER_LABEL_TO_COL_ID: Map<string, number> = (() => {
  const map = new Map<string, number>();
  EXCEL_HEADERS.forEach((label, idx) => {
    map.set(label.trim().toLowerCase(), idx);
  });
  map.set('order no', COL_ORDER_NO);
  map.set('order_no', COL_ORDER_NO);
  map.set('order number', COL_ORDER_NO);
  map.set('no', COL_NO);
  map.set('fb name', COL_FB_NAME);
  map.set('scan time', COL_SCAN_TIME);
  map.set('scanned time', COL_SCAN_TIME);
  map.set('scan_time', COL_SCAN_TIME);
  return map;
})();

export function resolveExcelColIndex(headerLabel: string): number {
  const key = String(headerLabel ?? '').trim().toLowerCase();
  if (!key) return -1;
  return HEADER_LABEL_TO_COL_ID.get(key) ?? -1;
}

export function escapeA1SheetName(sheetName: string): string {
  return `'${sheetName.replace(/'/g, "''")}'`;
}

export class SheetRateLimitError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'SheetRateLimitError';
  }
}

async function classifyGoogleApiError(
  res: Response,
  fallback: string
): Promise<{ kind: 'auth' | 'rate_limit' | 'retryable' | 'other'; message: string }> {
  let msg = '';
  let statusStr = '';
  let reason = '';
  try {
    const data = await res.json();
    if (typeof data?.error?.message === 'string') {
      msg = data.error.message.trim();
    }
    if (typeof data?.error?.status === 'string') {
      statusStr = data.error.status.trim();
    }
    const firstErr = Array.isArray(data?.error?.errors) ? data.error.errors[0] : null;
    if (typeof firstErr?.reason === 'string') {
      reason = firstErr.reason.trim();
    }
  } catch {
    // Ignore parse failure
  }

  const finalMsg = msg || `${fallback} (HTTP ${res.status})`;
  const lowerCombined = `${statusStr} ${reason} ${msg}`.toLowerCase();

  if (
    res.status === 429 ||
    (res.status === 403 &&
      (lowerCombined.includes('ratelimit') ||
        lowerCombined.includes('quota') ||
        lowerCombined.includes('resource_exhausted') ||
        lowerCombined.includes('too many requests')))
  ) {
    return { kind: 'rate_limit', message: finalMsg };
  }

  if (res.status === 401 || res.status === 403) {
    return { kind: 'auth', message: finalMsg };
  }

  if (res.status === 500 || res.status === 502 || res.status === 503 || res.status === 504) {
    return { kind: 'retryable', message: finalMsg };
  }

  return { kind: 'other', message: finalMsg };
}

function sleepMs(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function fetchSheetsWithRetry(
  url: string,
  init: RequestInit | undefined,
  authErrorFallback: string,
  otherErrorFallback: string,
  maxRetries: number = 3
): Promise<Response> {
  let attempt = 0;
  while (true) {
    let res: Response;
    try {
      res = await fetch(url, init);
    } catch (networkErr) {
      if (attempt >= maxRetries) {
        throw networkErr instanceof Error
          ? networkErr
          : new Error(otherErrorFallback);
      }
      const delay = 1000 * Math.pow(2, attempt) + Math.floor(Math.random() * 350);
      attempt++;
      await sleepMs(delay);
      continue;
    }

    if (res.ok) {
      return res;
    }

    const classified = await classifyGoogleApiError(res, otherErrorFallback);

    if (classified.kind === 'auth') {
      throw new DriveAuthError(
        classified.message || authErrorFallback
      );
    }

    if (
      (classified.kind === 'rate_limit' || classified.kind === 'retryable') &&
      attempt < maxRetries
    ) {
      const retryAfterSec = Number(res.headers.get('Retry-After') || '0');
      const backoffMs =
        retryAfterSec > 0 && Number.isFinite(retryAfterSec)
          ? Math.min(12000, retryAfterSec * 1000)
          : 1200 * Math.pow(2, attempt) + Math.floor(Math.random() * 400);
      attempt++;
      await sleepMs(backoffMs);
      continue;
    }

    if (classified.kind === 'rate_limit') {
      throw new SheetRateLimitError(classified.message);
    }

    throw new Error(classified.message);
  }
}

export async function listGoogleSheetsOnly(
  accessToken: string,
  searchTerm: string = ''
): Promise<DriveFileItem[]> {
  let q = "trashed=false and mimeType='application/vnd.google-apps.spreadsheet'";
  const cleanedSearch = searchTerm.trim();
  if (cleanedSearch) {
    const escaped = cleanedSearch.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
    q += ` and name contains '${escaped}'`;
  }

  const params = new URLSearchParams({
    q,
    orderBy: 'modifiedTime desc',
    pageSize: '40',
    fields: 'files(id,name,mimeType,modifiedTime,webViewLink)',
    supportsAllDrives: 'true',
    includeItemsFromAllDrives: 'true',
  });

  const res = await fetchSheetsWithRetry(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    },
    'Google permission expired. Please sign in again.',
    'Failed to list Google Sheets.'
  );

  const data = (await res.json()) as { files?: DriveFileItem[] };
  return Array.isArray(data.files) ? data.files : [];
}

export async function fetchSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string
): Promise<SpreadsheetMetadata> {
  const encodedId = encodeURIComponent(spreadsheetId);
  const res = await fetchSheetsWithRetry(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}?fields=spreadsheetId,properties.title,spreadsheetUrl,sheets(properties(sheetId,title))`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    },
    'Google Sheets permission required. Please sign in again.',
    'Failed to read Google Sheet tabs and metadata.'
  );

  const data = (await res.json()) as {
    spreadsheetId: string;
    properties?: { title?: string };
    spreadsheetUrl?: string;
    sheets?: { properties?: { title?: string } }[];
  };

  const sheetNames = (data.sheets ?? [])
    .map((s) => s.properties?.title)
    .filter((t): t is string => Boolean(t && t.trim()));

  return {
    spreadsheetId: data.spreadsheetId,
    title: data.properties?.title || 'Untitled Spreadsheet',
    spreadsheetUrl: safeGoogleDriveUrl(data.spreadsheetUrl) ?? undefined,
    sheetNames,
  };
}

export async function createGoogleSheetForOrders(
  accessToken: string,
  params: {
    title: string;
    tabName?: string;
    columns: ColumnConfig[];
  }
): Promise<SpreadsheetMetadata> {
  const cleanTitle = params.title.trim() || 'EVAxVET Daily Scans (Master)';
  const cleanTab = (params.tabName || 'Orders').trim() || 'Orders';

  const createRes = await fetchSheetsWithRetry(
    'https://sheets.googleapis.com/v4/spreadsheets',
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        properties: { title: cleanTitle },
        sheets: [{ properties: { title: cleanTab } }],
      }),
    },
    'Google Sheets permission required. Please sign in again.',
    'Failed to create Google Sheet.'
  );

  const created = (await createRes.json()) as {
    spreadsheetId: string;
    properties?: { title?: string };
    spreadsheetUrl?: string;
    sheets?: { properties?: { title?: string } }[];
  };

  const actualTab = created.sheets?.[0]?.properties?.title || cleanTab;
  const headerRange = encodeURIComponent(`${escapeA1SheetName(actualTab)}!A1`);
  const headers = params.columns.map((c) => c.label);

  if (headers.length > 0) {
    await fetchSheetsWithRetry(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
        created.spreadsheetId
      )}/values/${headerRange}?valueInputOption=USER_ENTERED`,
      {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ values: [headers] }),
      },
      'Google Sheets permission required. Please sign in again.',
      'Created Google Sheet, but failed to write headers.'
    );
  }

  return {
    spreadsheetId: created.spreadsheetId,
    title: created.properties?.title || cleanTitle,
    spreadsheetUrl: safeGoogleDriveUrl(created.spreadsheetUrl) ?? undefined,
    sheetNames: [actualTab],
  };
}

export async function appendOrdersToGoogleSheet(
  accessToken: string,
  params: {
    spreadsheetId: string;
    sheetName: string;
    columns: ColumnConfig[];
    records: OrderRecord[];
    deduplicateByOrderNo?: boolean;
  }
): Promise<{ appendedCount: number; skippedDuplicates: number }> {
  if (params.records.length === 0) {
    return { appendedCount: 0, skippedDuplicates: 0 };
  }

  const encodedId = encodeURIComponent(params.spreadsheetId);
  const safeTab = escapeA1SheetName(params.sheetName);
  const inspectRange = encodeURIComponent(safeTab);

  const readRes = await fetchSheetsWithRetry(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}/values/${inspectRange}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    },
    'Google Sheets permission expired. Please sign in again.',
    'Failed to read target Google Sheet before saving.'
  );

  const existingData = (await readRes.json()) as { values?: string[][] };
  const existingRows = Array.isArray(existingData.values) ? existingData.values : [];
  const hasHeader =
    existingRows.length > 0 &&
    existingRows[0].some((cell) => String(cell ?? '').trim() !== '');

  // Locate Order No. column in existing sheet for deduplication
  let orderNoColIdxInSheet = params.columns.findIndex((c) => c.id === COL_ORDER_NO);
  const headerColMapping: number[] | null = hasHeader
    ? existingRows[0].map((h) => resolveExcelColIndex(String(h ?? '')))
    : null;

  if (headerColMapping) {
    const mappedOrderNoIdx = headerColMapping.findIndex((colId) => colId === COL_ORDER_NO);
    if (mappedOrderNoIdx !== -1) {
      orderNoColIdxInSheet = mappedOrderNoIdx;
    }
  }

  const existingOrderNos = new Set<string>();
  if (params.deduplicateByOrderNo !== false && orderNoColIdxInSheet >= 0) {
    const startIdx = hasHeader ? 1 : 0;
    for (let r = startIdx; r < existingRows.length; r++) {
      const val = String(existingRows[r]?.[orderNoColIdxInSheet] ?? '')
        .trim()
        .toLowerCase();
      if (val) existingOrderNos.add(val);
    }
  }

  const recordsToWrite: OrderRecord[] = [];
  let skippedDuplicates = 0;
  for (const rec of params.records) {
    const orderNo = (rec.cells[COL_ORDER_NO] || '').trim().toLowerCase();
    if (params.deduplicateByOrderNo !== false && orderNo && existingOrderNos.has(orderNo)) {
      skippedDuplicates++;
      continue;
    }
    if (orderNo) existingOrderNos.add(orderNo);
    recordsToWrite.push(rec);
  }

  if (recordsToWrite.length === 0) {
    return { appendedCount: 0, skippedDuplicates };
  }

  const existingDataRowCount = hasHeader
    ? Math.max(0, existingRows.length - 1)
    : existingRows.length;

  const matrix: string[][] = [];
  if (!hasHeader) {
    matrix.push(params.columns.map((c) => c.label));
  }

  const useExistingHeaderAlignment =
    headerColMapping !== null && headerColMapping.some((colId) => colId !== -1);

  recordsToWrite.forEach((rec, idx) => {
    const rowNumber = existingDataRowCount + idx + 1;
    if (useExistingHeaderAlignment && headerColMapping) {
      matrix.push(
        headerColMapping.map((colId) => {
          if (colId === COL_NO) return String(rowNumber);
          if (colId >= 0) return String(rec.cells[colId] ?? '');
          return '';
        })
      );
    } else {
      matrix.push(
        params.columns.map((col) =>
          col.id === COL_NO ? String(rowNumber) : String(rec.cells[col.id] ?? '')
        )
      );
    }
  });

  const appendRange = encodeURIComponent(`${safeTab}!A1`);
  await fetchSheetsWithRetry(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}/values/${appendRange}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        majorDimension: 'ROWS',
        values: matrix,
      }),
    },
    'Google Sheets permission expired. Please sign in again.',
    'Failed to append scanned orders to Google Sheet.'
  );

  return {
    appendedCount: recordsToWrite.length,
    skippedDuplicates,
  };
}

export async function fetchOrdersFromGoogleSheet(
  accessToken: string,
  params: {
    spreadsheetId: string;
    sheetName: string;
  }
): Promise<{
  records: OrderRecord[];
  totalRows: number;
  headers: string[];
}> {
  const encodedId = encodeURIComponent(params.spreadsheetId);
  const safeTab = escapeA1SheetName(params.sheetName);
  const readRange = encodeURIComponent(safeTab);

  const res = await fetchSheetsWithRetry(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}/values/${readRange}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    },
    'Google Sheets permission expired. Please sign in again.',
    'Failed to read saved orders from Google Sheet.'
  );

  const data = (await res.json()) as { values?: string[][] };
  const rawRows = Array.isArray(data.values) ? data.values : [];
  if (rawRows.length === 0) {
    return { records: [], totalRows: 0, headers: [] };
  }

  const firstRow = rawRows[0] ?? [];
  const headerMap = firstRow.map((h) => resolveExcelColIndex(String(h ?? '')));
  const recognizedHeaderCount = headerMap.filter((id) => id !== -1).length;
  const hasHeader =
    headerMap.includes(COL_ORDER_NO) || recognizedHeaderCount >= 2;

  const headers = hasHeader ? firstRow.map((h) => String(h ?? '').trim()) : [];
  const startRow = hasHeader ? 1 : 0;
  const records: OrderRecord[] = [];

  for (let rIdx = startRow; rIdx < rawRows.length; rIdx++) {
    const row = rawRows[rIdx];
    if (!Array.isArray(row)) continue;
    const hasAnyValue = row.some((cell) => String(cell ?? '').trim() !== '');
    if (!hasAnyValue) continue;

    const cells = new Array<string>(EXCEL_HEADERS.length).fill('');
    if (hasHeader) {
      for (let cIdx = 0; cIdx < headerMap.length; cIdx++) {
        const colId = headerMap[cIdx];
        if (colId >= 0 && colId < EXCEL_HEADERS.length && cIdx < row.length) {
          cells[colId] = String(row[cIdx] ?? '').trim();
        }
      }
    } else {
      const limit = Math.min(row.length, EXCEL_HEADERS.length);
      for (let cIdx = 0; cIdx < limit; cIdx++) {
        cells[cIdx] = String(row[cIdx] ?? '').trim();
      }
    }

    const orderNoVal = (cells[COL_ORDER_NO] || '').trim();
    const hasMeaningfulCell = cells.some(
      (val, idx) => idx !== COL_NO && val.trim() !== ''
    );
    if (!orderNoVal && !hasMeaningfulCell) continue;

    const isMissing =
      (cells[COL_DESCRIPTION] || '').trim() === 'No data in Excel' &&
      !(cells[COL_DATE] || '').trim() &&
      !(cells[COL_CUSTOMER_NAME] || '').trim() &&
      !(cells[COL_FB_NAME] || '').trim();

    records.push({
      id: `gsheet-${rIdx}-${orderNoVal.toLowerCase() || rIdx}`,
      cells,
      ...(isMissing ? { isMissing: true } : {}),
    });
  }

  return {
    records: records.reverse(),
    totalRows: records.length,
    headers,
  };
}

async function fetchSpreadsheetTabId(
  accessToken: string,
  spreadsheetId: string,
  sheetName: string
): Promise<number> {
  const encodedId = encodeURIComponent(spreadsheetId);
  const res = await fetchSheetsWithRetry(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}?fields=sheets(properties(sheetId,title))`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    },
    'Google Sheets permission required. Please sign in again.',
    'Failed to read Google Sheet tab information.'
  );

  const data = (await res.json()) as {
    sheets?: { properties?: { sheetId?: number; title?: string } }[];
  };

  const targetSheet = (data.sheets ?? []).find(
    (s) => (s.properties?.title ?? '').trim() === sheetName.trim()
  );
  const sheetId = targetSheet?.properties?.sheetId;
  if (typeof sheetId !== 'number') {
    throw new Error(`Sheet tab "${sheetName}" was not found in the Google Sheet.`);
  }
  return sheetId;
}

export async function deleteOrdersFromGoogleSheet(
  accessToken: string,
  params: {
    spreadsheetId: string;
    sheetName: string;
    targetRecords: OrderRecord[];
  }
): Promise<{ deletedCount: number }> {
  if (params.targetRecords.length === 0) {
    return { deletedCount: 0 };
  }

  const encodedId = encodeURIComponent(params.spreadsheetId);
  const safeTab = escapeA1SheetName(params.sheetName);
  const readRange = encodeURIComponent(safeTab);

  const [tabSheetId, readRes] = await Promise.all([
    fetchSpreadsheetTabId(accessToken, params.spreadsheetId, params.sheetName),
    fetchSheetsWithRetry(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}/values/${readRange}`,
      {
        headers: {
          Authorization: `Bearer ${accessToken}`,
        },
      },
      'Google Sheets permission expired. Please sign in again.',
      'Failed to read Google Sheet before deleting.'
    ),
  ]);

  const data = (await readRes.json()) as { values?: string[][] };
  const rawRows = Array.isArray(data.values) ? data.values : [];
  if (rawRows.length === 0) {
    return { deletedCount: 0 };
  }

  const firstRow = rawRows[0] ?? [];
  const headerMap = firstRow.map((h) => resolveExcelColIndex(String(h ?? '')));
  const recognizedHeaderCount = headerMap.filter((id) => id !== -1).length;
  const hasHeader = headerMap.includes(COL_ORDER_NO) || recognizedHeaderCount >= 2;
  const startRow = hasHeader ? 1 : 0;

  const extractRowCells = (row: string[]): string[] => {
    const cells = new Array<string>(EXCEL_HEADERS.length).fill('');
    if (hasHeader) {
      for (let cIdx = 0; cIdx < headerMap.length; cIdx++) {
        const colId = headerMap[cIdx];
        if (colId >= 0 && colId < EXCEL_HEADERS.length && cIdx < row.length) {
          cells[colId] = String(row[cIdx] ?? '').trim();
        }
      }
    } else {
      const limit = Math.min(row.length, EXCEL_HEADERS.length);
      for (let cIdx = 0; cIdx < limit; cIdx++) {
        cells[cIdx] = String(row[cIdx] ?? '').trim();
      }
    }
    return cells;
  };

  const parsedSheetRows = new Map<number, string[]>();
  for (let rIdx = startRow; rIdx < rawRows.length; rIdx++) {
    const row = rawRows[rIdx];
    if (!Array.isArray(row)) continue;
    const hasAnyValue = row.some((cell) => String(cell ?? '').trim() !== '');
    if (!hasAnyValue) continue;
    parsedSheetRows.set(rIdx, extractRowCells(row));
  }

  const matchedRowIndices = new Set<number>();

  for (const target of params.targetRecords) {
    const targetOrderNo = (target.cells[COL_ORDER_NO] || '').trim().toLowerCase();
    const targetScanTime = (target.cells[COL_SCAN_TIME] || '').trim();
    const targetFbName = (target.cells[COL_FB_NAME] || '').trim().toLowerCase();
    const targetDate = (target.cells[COL_DATE] || '').trim();

    let foundIdx: number | null = null;

    // 1. Check exact row index hint if present (gsheet-<rIdx>-...)
    const idMatch = /^gsheet-(\d+)-/.exec(target.id);
    if (idMatch) {
      const hintIdx = Number(idMatch[1]);
      const hintCells = parsedSheetRows.get(hintIdx);
      if (hintCells && !matchedRowIndices.has(hintIdx)) {
        const hintOrderNo = (hintCells[COL_ORDER_NO] || '').trim().toLowerCase();
        const hintFbName = (hintCells[COL_FB_NAME] || '').trim().toLowerCase();
        const hintScanTime = (hintCells[COL_SCAN_TIME] || '').trim();
        if (
          (targetOrderNo && hintOrderNo === targetOrderNo) ||
          (!targetOrderNo &&
            hintFbName === targetFbName &&
            hintScanTime === targetScanTime)
        ) {
          foundIdx = hintIdx;
        }
      }
    }

    // 2. Fallback scan from bottom up (preferring Order No. + Scan Time match, then Order No.)
    if (foundIdx === null && targetOrderNo) {
      let orderNoOnlyCandidate: number | null = null;
      for (let rIdx = rawRows.length - 1; rIdx >= startRow; rIdx--) {
        if (matchedRowIndices.has(rIdx)) continue;
        const rowCells = parsedSheetRows.get(rIdx);
        if (!rowCells) continue;
        const rowOrderNo = (rowCells[COL_ORDER_NO] || '').trim().toLowerCase();
        if (rowOrderNo !== targetOrderNo) continue;

        const rowScanTime = (rowCells[COL_SCAN_TIME] || '').trim();
        if (targetScanTime && rowScanTime === targetScanTime) {
          foundIdx = rIdx;
          break;
        }
        if (orderNoOnlyCandidate === null) {
          orderNoOnlyCandidate = rIdx;
        }
      }
      if (foundIdx === null) {
        foundIdx = orderNoOnlyCandidate;
      }
    }

    // 3. Fallback for rows without Order No.
    if (foundIdx === null && !targetOrderNo) {
      for (let rIdx = rawRows.length - 1; rIdx >= startRow; rIdx--) {
        if (matchedRowIndices.has(rIdx)) continue;
        const rowCells = parsedSheetRows.get(rIdx);
        if (!rowCells) continue;
        const rowScanTime = (rowCells[COL_SCAN_TIME] || '').trim();
        const rowFbName = (rowCells[COL_FB_NAME] || '').trim().toLowerCase();
        const rowDate = (rowCells[COL_DATE] || '').trim();
        if (
          rowScanTime === targetScanTime &&
          rowFbName === targetFbName &&
          rowDate === targetDate
        ) {
          foundIdx = rIdx;
          break;
        }
      }
    }

    if (foundIdx !== null) {
      matchedRowIndices.add(foundIdx);
    }
  }

  if (matchedRowIndices.size === 0) {
    return { deletedCount: 0 };
  }

  // Sort descending and coalesce contiguous indices so earlier deletions never shift later ranges
  const sortedDesc = Array.from(matchedRowIndices).sort((a, b) => b - a);
  const ranges: { startIndex: number; endIndex: number }[] = [];
  for (const idx of sortedDesc) {
    const prev = ranges[ranges.length - 1];
    if (prev && prev.startIndex === idx + 1) {
      prev.startIndex = idx;
    } else {
      ranges.push({ startIndex: idx, endIndex: idx + 1 });
    }
  }

  await fetchSheetsWithRetry(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}:batchUpdate`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        requests: ranges.map((range) => ({
          deleteDimension: {
            range: {
              sheetId: tabSheetId,
              dimension: 'ROWS',
              startIndex: range.startIndex,
              endIndex: range.endIndex,
            },
          },
        })),
      }),
    },
    'Google Sheets permission expired. Please sign in again.',
    'Failed to delete selected row(s) from Google Sheet.'
  );

  return { deletedCount: matchedRowIndices.size };
}
