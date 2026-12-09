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

async function parseSheetsError(res: Response, fallback: string): Promise<string> {
  try {
    const data = await res.json();
    const msg = data?.error?.message;
    if (typeof msg === 'string' && msg.trim()) {
      return msg.trim();
    }
  } catch {
    // Ignore parse failure
  }
  return `${fallback} (HTTP ${res.status})`;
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

  const res = await fetch(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (res.status === 401 || res.status === 403) {
    throw new DriveAuthError(
      await parseSheetsError(res, 'Google permission expired. Please sign in again.')
    );
  }
  if (!res.ok) {
    throw new Error(await parseSheetsError(res, 'Failed to list Google Sheets.'));
  }

  const data = (await res.json()) as { files?: DriveFileItem[] };
  return Array.isArray(data.files) ? data.files : [];
}

export async function fetchSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string
): Promise<SpreadsheetMetadata> {
  const encodedId = encodeURIComponent(spreadsheetId);
  const res = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}?fields=spreadsheetId,properties.title,spreadsheetUrl,sheets(properties(sheetId,title))`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (res.status === 401 || res.status === 403) {
    throw new DriveAuthError(
      await parseSheetsError(res, 'Google Sheets permission required. Please sign in again.')
    );
  }
  if (!res.ok) {
    throw new Error(
      await parseSheetsError(res, 'Failed to read Google Sheet tabs and metadata.')
    );
  }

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

  const createRes = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      properties: { title: cleanTitle },
      sheets: [{ properties: { title: cleanTab } }],
    }),
  });

  if (createRes.status === 401 || createRes.status === 403) {
    throw new DriveAuthError(
      await parseSheetsError(createRes, 'Google Sheets permission required. Please sign in again.')
    );
  }
  if (!createRes.ok) {
    throw new Error(await parseSheetsError(createRes, 'Failed to create Google Sheet.'));
  }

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
    const headerRes = await fetch(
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
      }
    );

    if (!headerRes.ok) {
      throw new Error(
        await parseSheetsError(headerRes, 'Created Google Sheet, but failed to write headers.')
      );
    }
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

  const readRes = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}/values/${inspectRange}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (readRes.status === 401 || readRes.status === 403) {
    throw new DriveAuthError(
      await parseSheetsError(readRes, 'Google Sheets permission expired. Please sign in again.')
    );
  }
  if (!readRes.ok) {
    throw new Error(
      await parseSheetsError(readRes, 'Failed to read target Google Sheet before saving.')
    );
  }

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
  const appendRes = await fetch(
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
    }
  );

  if (appendRes.status === 401 || appendRes.status === 403) {
    throw new DriveAuthError(
      await parseSheetsError(appendRes, 'Google Sheets permission expired. Please sign in again.')
    );
  }
  if (!appendRes.ok) {
    throw new Error(
      await parseSheetsError(appendRes, 'Failed to append scanned orders to Google Sheet.')
    );
  }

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

  const res = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodedId}/values/${readRange}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (res.status === 401 || res.status === 403) {
    throw new DriveAuthError(
      await parseSheetsError(res, 'Google Sheets permission expired. Please sign in again.')
    );
  }
  if (!res.ok) {
    throw new Error(
      await parseSheetsError(res, 'Failed to read saved orders from Google Sheet.')
    );
  }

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
