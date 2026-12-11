import { auth } from '@/src/firebase';
import {
  ColumnConfig,
  ExcelSourceFile,
  OrderRecord,
  SheetSyncConfig,
} from '@/src/types/orders';

export interface CloudWorkspaceState {
  pulledOrderNos: string[];
  scanTimes?: Record<string, string>;
  columns: ColumnConfig[];
  dateFilter: string;
  sourceOrder: string[];
  sheetSyncConfig?: SheetSyncConfig | null;
  hasInitialized: boolean;
}

export interface CloudWorkspaceSnapshot {
  exists: boolean;
  updatedAtMs: number;
  sourcesVersion: number;
  state: CloudWorkspaceState | null;
  sources: ExcelSourceFile[];
}

export interface CloudWorkspaceMeta {
  exists: boolean;
  updatedAtMs: number;
  sourcesVersion: number;
}

export function sanitizeCloudId(raw: string, fallbackPrefix = 'id'): string {
  const cleaned = raw.replace(/[^a-zA-Z0-9_-]/g, '-').slice(0, 120);
  return cleaned || `${fallbackPrefix}-${Date.now()}`;
}

export const CLIENT_ID: string =
  typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
    ? crypto.randomUUID()
    : `client-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;

async function buildAuthHeaders(): Promise<Record<string, string>> {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
    'X-Client-Id': CLIENT_ID,
  };
  const currentUser = auth.currentUser;
  if (currentUser) {
    const token = await currentUser.getIdToken();
    headers.Authorization = `Bearer ${token}`;
  }
  return headers;
}

async function apiRequest<T>(
  path: string,
  options: RequestInit = {}
): Promise<T> {
  const authHeaders = await buildAuthHeaders();
  const res = await fetch(path, {
    ...options,
    headers: {
      ...authHeaders,
      ...(options.headers || {}),
    },
  });

  if (!res.ok) {
    let message = `Request failed (${res.status})`;
    try {
      const payload = (await res.json()) as { error?: string };
      if (payload?.error) message = payload.error;
    } catch {
      // ignore invalid error json
    }
    throw new Error(message);
  }

  return (await res.json()) as T;
}

export async function fetchWorkspaceSnapshotFromSql(): Promise<CloudWorkspaceSnapshot> {
  return apiRequest<CloudWorkspaceSnapshot>('/api/workspace', { method: 'GET' });
}

export async function fetchWorkspaceMetaFromSql(): Promise<CloudWorkspaceMeta> {
  return apiRequest<CloudWorkspaceMeta>('/api/workspace/meta', { method: 'GET' });
}

export async function saveWorkspaceStateToSql(
  state: CloudWorkspaceState
): Promise<CloudWorkspaceMeta> {
  return apiRequest<CloudWorkspaceMeta>('/api/workspace/state', {
    method: 'PUT',
    body: JSON.stringify(state),
  });
}

export interface PullOrdersSyncResult {
  meta: CloudWorkspaceMeta;
  pulledOrderNos: string[];
  scanTimes: Record<string, string>;
  addedTokens: string[];
  duplicateTokens: string[];
}

export async function appendPulledOrdersToSql(
  newOrderNos: string[],
  fallbackState: CloudWorkspaceState,
  newScanTimes?: Record<string, string>
): Promise<PullOrdersSyncResult> {
  return apiRequest<PullOrdersSyncResult>('/api/workspace/pull', {
    method: 'POST',
    body: JSON.stringify({ newOrderNos, fallbackState, newScanTimes }),
  });
}

export async function removePulledOrdersInSql(
  orderNos: string[]
): Promise<{
  meta: CloudWorkspaceMeta;
  pulledOrderNos: string[];
  scanTimes: Record<string, string>;
  removedTokens: string[];
}> {
  return apiRequest('/api/workspace/unpull', {
    method: 'POST',
    body: JSON.stringify({ orderNos }),
  });
}

export async function clearPulledOrdersInSql(): Promise<{
  meta: CloudWorkspaceMeta;
  pulledOrderNos: string[];
  scanTimes: Record<string, string>;
}> {
  return apiRequest('/api/workspace/clear-table', {
    method: 'POST',
    body: JSON.stringify({}),
  });
}

export async function saveExcelSourceToSql(
  source: ExcelSourceFile
): Promise<CloudWorkspaceMeta> {
  const sourceKey = sanitizeCloudId(source.id, 'src');
  return apiRequest<CloudWorkspaceMeta>(
    `/api/workspace/sources/${encodeURIComponent(sourceKey)}`,
    {
      method: 'PUT',
      body: JSON.stringify({
        filename: source.filename,
        isDefault: Boolean(source.isDefault),
        records: source.records,
      }),
    }
  );
}

export async function updateSourceRowsInSql(
  sourceId: string,
  updates: { recordKey: string; cells: string[] }[]
): Promise<CloudWorkspaceMeta> {
  const sourceKey = sanitizeCloudId(sourceId, 'src');
  return apiRequest<CloudWorkspaceMeta>(
    `/api/workspace/sources/${encodeURIComponent(sourceKey)}/rows`,
    {
      method: 'PATCH',
      body: JSON.stringify({ updates }),
    }
  );
}

export async function prependOrderRowInSql(
  sourceId: string,
  record: OrderRecord
): Promise<CloudWorkspaceMeta> {
  const sourceKey = sanitizeCloudId(sourceId, 'src');
  return apiRequest<CloudWorkspaceMeta>(
    `/api/workspace/sources/${encodeURIComponent(sourceKey)}/rows`,
    {
      method: 'POST',
      body: JSON.stringify({ record }),
    }
  );
}

export async function deleteOrderRowInSql(
  sourceId: string,
  recordId: string
): Promise<CloudWorkspaceMeta> {
  const sourceKey = sanitizeCloudId(sourceId, 'src');
  const recordKey = sanitizeCloudId(recordId, 'row');
  return apiRequest<CloudWorkspaceMeta>(
    `/api/workspace/sources/${encodeURIComponent(sourceKey)}/rows/${encodeURIComponent(recordKey)}`,
    { method: 'DELETE' }
  );
}

export async function deleteExcelSourceInSql(
  sourceId: string
): Promise<CloudWorkspaceMeta> {
  const sourceKey = sanitizeCloudId(sourceId, 'src');
  return apiRequest<CloudWorkspaceMeta>(
    `/api/workspace/sources/${encodeURIComponent(sourceKey)}`,
    { method: 'DELETE' }
  );
}

export async function reorderExcelSourcesInSql(
  sourceOrder: string[]
): Promise<CloudWorkspaceMeta> {
  return apiRequest<CloudWorkspaceMeta>('/api/workspace/sources/reorder', {
    method: 'PUT',
    body: JSON.stringify({ sourceOrder }),
  });
}

export async function resetWorkspaceInSql(
  columns: ColumnConfig[]
): Promise<CloudWorkspaceMeta> {
  return apiRequest<CloudWorkspaceMeta>('/api/workspace/reset', {
    method: 'POST',
    body: JSON.stringify({ columns }),
  });
}
