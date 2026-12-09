import { OrderRow } from '@/src/types/orders';
import { parseSpreadsheetBuffer } from '@/src/utils/excelUtils';

export interface DriveFileItem {
  id: string;
  name: string;
  mimeType: string;
  size?: string;
  modifiedTime?: string;
  webViewLink?: string;
}

export interface DriveUploadResult {
  id: string;
  name: string;
  mimeType: string;
  webViewLink?: string;
}

export class DriveAuthError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'DriveAuthError';
  }
}

export function safeGoogleDriveUrl(url: string | undefined): string | null {
  if (!url) return null;
  try {
    const parsed = new URL(url);
    if (parsed.protocol === 'https:') {
      return parsed.toString();
    }
    return null;
  } catch {
    return null;
  }
}

export function formatDriveFileSize(sizeStr?: string): string {
  const bytes = Number(sizeStr || 0);
  if (!Number.isFinite(bytes) || bytes <= 0) return 'Google Sheet';
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  if (bytes >= 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${bytes} B`;
}

export function getDriveFileKindLabel(file: DriveFileItem): string {
  if (file.mimeType === 'application/vnd.google-apps.spreadsheet') {
    return 'Google Sheet';
  }
  const lower = file.name.toLowerCase();
  if (lower.endsWith('.xlsx')) return 'XLSX';
  if (lower.endsWith('.xls')) return 'XLS';
  if (lower.endsWith('.csv') || file.mimeType === 'text/csv') return 'CSV';
  if (lower.endsWith('.tsv') || file.mimeType === 'text/tab-separated-values') return 'TSV';
  return 'Spreadsheet';
}

async function parseDriveErrorMessage(res: Response, fallback: string): Promise<string> {
  try {
    const data = await res.json();
    const msg = data?.error?.message;
    if (typeof msg === 'string' && msg.trim()) {
      return msg.trim();
    }
  } catch {
    // Ignore parse error
  }
  return `${fallback} (HTTP ${res.status})`;
}

export async function listDriveSpreadsheetFiles(
  accessToken: string,
  searchTerm: string = '',
  dateFilter: string = ''
): Promise<DriveFileItem[]> {
  const mimeConditions = [
    "mimeType='application/vnd.google-apps.spreadsheet'",
    "mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'",
    "mimeType='application/vnd.ms-excel'",
    "mimeType='text/csv'",
    "mimeType='text/tab-separated-values'",
  ];

  let q = `trashed=false and (${mimeConditions.join(' or ')})`;
  const cleanedSearch = searchTerm.trim();
  if (cleanedSearch) {
    const escaped = cleanedSearch.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
    q += ` and name contains '${escaped}'`;
  }

  const cleanedDate = dateFilter.trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(cleanedDate)) {
    const [yearStr, monthStr, dayStr] = cleanedDate.split('-');
    const year = Number(yearStr);
    const month = Number(monthStr);
    const day = Number(dayStr);
    const ddMmYyyy = `${dayStr}-${monthStr}-${yearStr}`;
    const startLocal = new Date(year, month - 1, day, 0, 0, 0, 0);
    const endLocal = new Date(year, month - 1, day, 23, 59, 59, 999);
    if (!Number.isNaN(startLocal.getTime()) && !Number.isNaN(endLocal.getTime())) {
      q += ` and (name contains '${ddMmYyyy}' or name contains '${cleanedDate}' or (modifiedTime >= '${startLocal.toISOString()}' and modifiedTime <= '${endLocal.toISOString()}'))`;
    }
  }

  const params = new URLSearchParams({
    q,
    orderBy: 'modifiedTime desc',
    pageSize: '50',
    fields: 'files(id,name,mimeType,size,modifiedTime,webViewLink)',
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
      await parseDriveErrorMessage(res, 'Google Drive permission expired. Please sign in again.')
    );
  }
  if (!res.ok) {
    throw new Error(await parseDriveErrorMessage(res, 'Failed to load files from Google Drive.'));
  }

  const data = (await res.json()) as { files?: DriveFileItem[] };
  return Array.isArray(data.files) ? data.files : [];
}

export async function downloadDriveSpreadsheetRows(
  accessToken: string,
  file: DriveFileItem
): Promise<OrderRow[]> {
  const encodedId = encodeURIComponent(file.id);
  const isGoogleSheet = file.mimeType === 'application/vnd.google-apps.spreadsheet';
  const url = isGoogleSheet
    ? `https://www.googleapis.com/drive/v3/files/${encodedId}/export?mimeType=${encodeURIComponent(
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      )}`
    : `https://www.googleapis.com/drive/v3/files/${encodedId}?alt=media`;

  const res = await fetch(url, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
    },
  });

  if (res.status === 401 || res.status === 403) {
    throw new DriveAuthError(
      await parseDriveErrorMessage(res, 'Google Drive permission expired. Please sign in again.')
    );
  }
  if (!res.ok) {
    throw new Error(
      await parseDriveErrorMessage(res, `Failed to read "${file.name}" from Google Drive.`)
    );
  }

  const buffer = await res.arrayBuffer();
  return parseSpreadsheetBuffer(buffer);
}

export async function uploadFileToGoogleDrive(
  accessToken: string,
  params: {
    blob: Blob;
    filename: string;
    convertToGoogleSheet?: boolean;
  }
): Promise<DriveUploadResult> {
  const baseName = params.filename.trim() || 'eva-x-tada-orders.xlsx';
  const metadata: Record<string, string> = {
    name: params.convertToGoogleSheet
      ? baseName.replace(/\.(xlsx|csv|tsv)$/i, '')
      : baseName,
  };

  if (params.convertToGoogleSheet) {
    metadata.mimeType = 'application/vnd.google-apps.spreadsheet';
  }

  const form = new FormData();
  form.append(
    'metadata',
    new Blob([JSON.stringify(metadata)], { type: 'application/json' })
  );
  form.append('file', params.blob, baseName);

  const res = await fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,mimeType,webViewLink',
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
      body: form,
    }
  );

  if (res.status === 401 || res.status === 403) {
    throw new DriveAuthError(
      await parseDriveErrorMessage(res, 'Google Drive permission expired. Please sign in again.')
    );
  }
  if (!res.ok) {
    throw new Error(
      await parseDriveErrorMessage(res, 'Failed to upload file to Google Drive.')
    );
  }

  const created = (await res.json()) as DriveUploadResult;
  return created;
}
