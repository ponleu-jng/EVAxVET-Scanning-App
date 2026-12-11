import { and, asc, eq, inArray } from 'drizzle-orm';
import { db, withSqlRetry } from './index.ts';
import type { ColumnConfigRow, SheetSyncConfigRow } from './schema.ts';
import {
  excelSources,
  orderRows,
  workspaces,
} from './schema.ts';
import { getOrCreateUser } from './users.ts';

export const PUBLIC_WORKSPACE_KEY = 'public-shared';
const ROW_INSERT_BATCH_SIZE = 600;
const MAX_ROWS_PER_SOURCE = 100000;

export interface WorkspaceStateInput {
  pulledOrderNos: string[];
  scanTimes?: Record<string, string>;
  columns: ColumnConfigRow[];
  dateFilter: string;
  sourceOrder: string[];
  sheetSyncConfig?: SheetSyncConfigRow | null;
  hasInitialized: boolean;
}

export interface ExcelSourceInput {
  id: string;
  filename: string;
  isDefault?: boolean;
  records: { id: string; cells: string[] }[];
}

export interface WorkspaceSnapshotResult {
  exists: boolean;
  updatedAtMs: number;
  sourcesVersion: number;
  state: WorkspaceStateInput | null;
  sources: {
    id: string;
    filename: string;
    isDefault: boolean;
    records: { id: string; cells: string[] }[];
  }[];
}

export interface WorkspaceMetaResult {
  exists: boolean;
  updatedAtMs: number;
  sourcesVersion: number;
}

export function resolveWorkspaceKey(uid: string | null | undefined): string {
  return uid ? `user:${uid}` : PUBLIC_WORKSPACE_KEY;
}

function sanitizeId(raw: unknown, fallbackPrefix = 'id'): string {
  const str = typeof raw === 'string' ? raw : '';
  const cleaned = str.replace(/[^a-zA-Z0-9_-]/g, '-').slice(0, 120);
  return cleaned || `${fallbackPrefix}-${Date.now()}`;
}

function sanitizeScanTimes(raw: unknown): Record<string, string> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return {};
  }
  const out: Record<string, string> = {};
  let count = 0;
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    if (count >= 5000) break;
    const key = String(k ?? '').trim().toLowerCase().slice(0, 120);
    const val = typeof v === 'string' ? v.trim().slice(0, 64) : '';
    if (key && val) {
      out[key] = val;
      count++;
    }
  }
  return out;
}

function sanitizeSheetSyncConfig(raw: unknown): SheetSyncConfigRow | null | undefined {
  if (raw === undefined) return undefined;
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const obj = raw as Partial<SheetSyncConfigRow>;
  const spreadsheetId = String(obj.spreadsheetId ?? '').trim().slice(0, 200);
  const sheetName = String(obj.sheetName ?? '').trim().slice(0, 200);
  if (!spreadsheetId || !sheetName) return null;
  const spreadsheetUrl =
    typeof obj.spreadsheetUrl === 'string' && obj.spreadsheetUrl.startsWith('https://')
      ? obj.spreadsheetUrl.slice(0, 500)
      : undefined;
  return {
    enabled: Boolean(obj.enabled),
    spreadsheetId,
    spreadsheetTitle: String(obj.spreadsheetTitle ?? 'Google Sheet').trim().slice(0, 260),
    ...(spreadsheetUrl ? { spreadsheetUrl } : {}),
    sheetName,
    includeMissing: Boolean(obj.includeMissing),
    saveAllColumns: obj.saveAllColumns !== undefined ? Boolean(obj.saveAllColumns) : true,
  };
}

function sanitizeState(input: Partial<WorkspaceStateInput>): WorkspaceStateInput {
  const pulledOrderNos = Array.isArray(input.pulledOrderNos)
    ? Array.from(
        new Set(
          input.pulledOrderNos
            .filter((s): s is string => typeof s === 'string' && s.trim().length > 0)
            .map((s) => s.trim().toLowerCase())
        )
      ).slice(0, 5000)
    : [];

  const scanTimes = sanitizeScanTimes(input.scanTimes);

  const columns: ColumnConfigRow[] = Array.isArray(input.columns)
    ? input.columns.slice(0, 60).map((c) => ({
        id: Number(c?.id ?? 0),
        label: String(c?.label ?? '').slice(0, 120),
        isMono: Boolean(c?.isMono),
        visible: Boolean(c?.visible),
        pinned: Boolean(c?.pinned),
      }))
    : [];

  const dateFilter =
    typeof input.dateFilter === 'string' && input.dateFilter.trim()
      ? input.dateFilter.trim().slice(0, 64)
      : 'all';

  const sourceOrder = Array.isArray(input.sourceOrder)
    ? input.sourceOrder.slice(0, 30).map((s, idx) => sanitizeId(s, `src-${idx}`))
    : [];

  const sheetSyncConfig = sanitizeSheetSyncConfig(input.sheetSyncConfig);

  return {
    pulledOrderNos,
    scanTimes,
    columns,
    dateFilter,
    sourceOrder,
    ...(sheetSyncConfig !== undefined ? { sheetSyncConfig } : {}),
    hasInitialized: Boolean(input.hasInitialized ?? true),
  };
}

async function ensureWorkspaceRow(
  workspaceKey: string,
  authUser?: { uid: string; email: string } | null,
  initialState?: WorkspaceStateInput
) {
  let userRowId: number | null = null;
  if (authUser?.uid) {
    const userRow = await getOrCreateUser(authUser.uid, authUser.email || '');
    userRowId = userRow.id;
  }

  const existing = await db
    .select()
    .from(workspaces)
    .where(eq(workspaces.workspaceKey, workspaceKey))
    .limit(1);

  if (existing.length > 0) {
    return existing[0];
  }

  const defaults = initialState ?? {
    pulledOrderNos: [],
    scanTimes: {},
    columns: [],
    dateFilter: 'all',
    sourceOrder: [],
    hasInitialized: false,
  };

  await db
    .insert(workspaces)
    .values({
      workspaceKey,
      userId: userRowId,
      pulledOrderNos: defaults.pulledOrderNos,
      scanTimes: defaults.scanTimes ?? {},
      columns: defaults.columns,
      dateFilter: defaults.dateFilter,
      sourceOrder: defaults.sourceOrder,
      sheetSyncConfig: defaults.sheetSyncConfig ?? null,
      hasInitialized: defaults.hasInitialized,
      sourcesVersion: 1,
      updatedAt: new Date(),
    })
    .onConflictDoNothing({ target: workspaces.workspaceKey });

  const reloaded = await db
    .select()
    .from(workspaces)
    .where(eq(workspaces.workspaceKey, workspaceKey))
    .limit(1);

  return reloaded[0];
}

export async function getWorkspaceMeta(
  workspaceKey: string
): Promise<WorkspaceMetaResult> {
  try {
    const rows = await withSqlRetry(() =>
      db
        .select({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
          hasInitialized: workspaces.hasInitialized,
        })
        .from(workspaces)
        .where(eq(workspaces.workspaceKey, workspaceKey))
        .limit(1)
    );

    if (rows.length === 0 || !rows[0].hasInitialized) {
      return { exists: false, updatedAtMs: 0, sourcesVersion: 0 };
    }

    return {
      exists: true,
      updatedAtMs: rows[0].updatedAt.getTime(),
      sourcesVersion: rows[0].sourcesVersion,
    };
  } catch (error) {
    console.error('Database meta lookup failed:', error);
    throw new Error('Failed to check workspace sync status.', { cause: error });
  }
}

export async function getWorkspaceSnapshot(
  workspaceKey: string,
  authUser?: { uid: string; email: string } | null
): Promise<WorkspaceSnapshotResult> {
  try {
    return await withSqlRetry(async () => {
      if (authUser?.uid) {
        await getOrCreateUser(authUser.uid, authUser.email || '');
      }

      const wsRows = await db
        .select()
        .from(workspaces)
        .where(eq(workspaces.workspaceKey, workspaceKey))
        .limit(1);

      if (wsRows.length === 0 || !wsRows[0].hasInitialized) {
        return {
          exists: false,
          updatedAtMs: 0,
          sourcesVersion: 0,
          state: null,
          sources: [],
        };
      }

      const ws = wsRows[0];
      const sourceRows = await db
        .select()
        .from(excelSources)
        .where(eq(excelSources.workspaceId, ws.id))
        .orderBy(asc(excelSources.sortOrder), asc(excelSources.id));

      const allOrderRows =
        sourceRows.length > 0
          ? await db
              .select()
              .from(orderRows)
              .where(eq(orderRows.workspaceId, ws.id))
              .orderBy(asc(orderRows.sourceId), asc(orderRows.rowIndex), asc(orderRows.id))
          : [];

      const rowsBySourceId = new Map<number, { id: string; cells: string[] }[]>();
      for (const r of allOrderRows) {
        let bucket = rowsBySourceId.get(r.sourceId);
        if (!bucket) {
          bucket = [];
          rowsBySourceId.set(r.sourceId, bucket);
        }
        bucket.push({
          id: r.recordKey,
          cells: Array.isArray(r.cells) ? r.cells.map((c) => String(c ?? '')) : [],
        });
      }

      const sources = sourceRows.map((s) => ({
        id: s.sourceKey,
        filename: s.filename,
        isDefault: s.isDefault,
        records: rowsBySourceId.get(s.id) ?? [],
      }));

      return {
        exists: true,
        updatedAtMs: ws.updatedAt.getTime(),
        sourcesVersion: ws.sourcesVersion,
        state: {
          pulledOrderNos: Array.isArray(ws.pulledOrderNos) ? ws.pulledOrderNos : [],
          scanTimes: sanitizeScanTimes(ws.scanTimes),
          columns: Array.isArray(ws.columns) ? ws.columns : [],
          dateFilter: ws.dateFilter || 'all',
          sourceOrder: Array.isArray(ws.sourceOrder) ? ws.sourceOrder : [],
          sheetSyncConfig: sanitizeSheetSyncConfig(ws.sheetSyncConfig) ?? null,
          hasInitialized: ws.hasInitialized,
        },
        sources,
      };
    });
  } catch (error) {
    console.error('Database snapshot query failed:', error);
    throw new Error('Failed to load workspace data from PostgreSQL.', { cause: error });
  }
}

export async function saveWorkspaceState(
  workspaceKey: string,
  stateInput: Partial<WorkspaceStateInput>,
  authUser?: { uid: string; email: string } | null
): Promise<WorkspaceMetaResult> {
  const sanitized = sanitizeState(stateInput);
  try {
    return await withSqlRetry(async () => {
      await ensureWorkspaceRow(workspaceKey, authUser, sanitized);
      return db.transaction(async (tx) => {
        const wsRows = await tx
          .select()
          .from(workspaces)
          .where(eq(workspaces.workspaceKey, workspaceKey))
          .limit(1)
          .for('update');
        const ws = wsRows[0];
        const now = new Date();
        const updated = await tx
          .update(workspaces)
          .set({
            columns: sanitized.columns,
            dateFilter: sanitized.dateFilter,
            sourceOrder: sanitized.sourceOrder,
            ...(sanitized.sheetSyncConfig !== undefined
              ? { sheetSyncConfig: sanitized.sheetSyncConfig }
              : {}),
            hasInitialized: sanitized.hasInitialized,
            updatedAt: now,
          })
          .where(eq(workspaces.id, ws.id))
          .returning({
            updatedAt: workspaces.updatedAt,
            sourcesVersion: workspaces.sourcesVersion,
          });

        return {
          exists: true,
          updatedAtMs: updated[0].updatedAt.getTime(),
          sourcesVersion: updated[0].sourcesVersion,
        };
      });
    });
  } catch (error) {
    console.error('Database workspace save failed:', error);
    throw new Error('Failed to save workspace state.', { cause: error });
  }
}

export async function appendPulledOrders(
  workspaceKey: string,
  newOrderNos: string[],
  fallbackInput: Partial<WorkspaceStateInput>,
  authUser?: { uid: string; email: string } | null,
  newScanTimesInput?: unknown
): Promise<{
  meta: WorkspaceMetaResult;
  pulledOrderNos: string[];
  scanTimes: Record<string, string>;
  addedTokens: string[];
  duplicateTokens: string[];
}> {
  const cleaned = Array.from(
    new Set(
      newOrderNos
        .filter((s): s is string => typeof s === 'string' && s.trim().length > 0)
        .map((s) => s.trim().toLowerCase())
    )
  ).slice(0, 500);

  const fallback = sanitizeState(fallbackInput);
  const incomingScanTimes = sanitizeScanTimes(newScanTimesInput);

  try {
    return await withSqlRetry(async () => {
      if (authUser?.uid) {
        await getOrCreateUser(authUser.uid, authUser.email || '');
      }

      return db.transaction(async (tx) => {
        let wsRows = await tx
          .select()
          .from(workspaces)
          .where(eq(workspaces.workspaceKey, workspaceKey))
          .limit(1)
          .for('update');

        if (wsRows.length === 0) {
          const mergedInitial = [...fallback.pulledOrderNos];
          for (const tok of cleaned) {
            if (!mergedInitial.includes(tok)) mergedInitial.push(tok);
          }
          const mergedScanTimes: Record<string, string> = {
            ...(fallback.scanTimes ?? {}),
            ...incomingScanTimes,
          };
          const now = new Date();
          const userRow = authUser?.uid
            ? await getOrCreateUser(authUser.uid, authUser.email || '')
            : null;

          await tx
            .insert(workspaces)
            .values({
              workspaceKey,
              userId: userRow?.id ?? null,
              pulledOrderNos: mergedInitial.slice(0, 5000),
              scanTimes: mergedScanTimes,
              columns: fallback.columns,
              dateFilter: fallback.dateFilter,
              sourceOrder: fallback.sourceOrder,
              sheetSyncConfig: fallback.sheetSyncConfig ?? null,
              hasInitialized: true,
              sourcesVersion: 1,
              updatedAt: now,
            })
            .onConflictDoNothing({ target: workspaces.workspaceKey });

          wsRows = await tx
            .select()
            .from(workspaces)
            .where(eq(workspaces.workspaceKey, workspaceKey))
            .limit(1)
            .for('update');

          if (wsRows.length > 0 && wsRows[0].hasInitialized) {
            // Another device inserted right before us; merge into existing row below
          } else if (wsRows.length > 0) {
            const ws = wsRows[0];
            return {
              meta: {
                exists: true,
                updatedAtMs: ws.updatedAt.getTime(),
                sourcesVersion: ws.sourcesVersion,
              },
              pulledOrderNos: Array.isArray(ws.pulledOrderNos) ? ws.pulledOrderNos : [],
              scanTimes: sanitizeScanTimes(ws.scanTimes),
              addedTokens: cleaned,
              duplicateTokens: [],
            };
          }
        }

        const ws = wsRows[0];
        const existing = Array.isArray(ws.pulledOrderNos) ? [...ws.pulledOrderNos] : [];
        const existingScanTimes = sanitizeScanTimes(ws.scanTimes);
        const addedTokens: string[] = [];
        const duplicateTokens: string[] = [];
        let changed = !ws.hasInitialized;

        for (const tok of cleaned) {
          if (!existing.includes(tok)) {
            existing.push(tok);
            addedTokens.push(tok);
            changed = true;
            if (incomingScanTimes[tok]) {
              existingScanTimes[tok] = incomingScanTimes[tok];
            }
          } else {
            duplicateTokens.push(tok);
            if (!existingScanTimes[tok] && incomingScanTimes[tok]) {
              existingScanTimes[tok] = incomingScanTimes[tok];
              changed = true;
            }
          }
        }
        const bounded = existing.slice(0, 5000);

        if (!changed) {
          return {
            meta: {
              exists: true,
              updatedAtMs: ws.updatedAt.getTime(),
              sourcesVersion: ws.sourcesVersion,
            },
            pulledOrderNos: bounded,
            scanTimes: existingScanTimes,
            addedTokens,
            duplicateTokens,
          };
        }

        const now = new Date();
        const updated = await tx
          .update(workspaces)
          .set({
            pulledOrderNos: bounded,
            scanTimes: existingScanTimes,
            hasInitialized: true,
            updatedAt: now,
          })
          .where(eq(workspaces.id, ws.id))
          .returning({
            updatedAt: workspaces.updatedAt,
            sourcesVersion: workspaces.sourcesVersion,
          });

        return {
          meta: {
            exists: true,
            updatedAtMs: updated[0].updatedAt.getTime(),
            sourcesVersion: updated[0].sourcesVersion,
          },
          pulledOrderNos: bounded,
          scanTimes: existingScanTimes,
          addedTokens,
          duplicateTokens,
        };
      });
    });
  } catch (error) {
    console.error('Database append pulled orders failed:', error);
    throw new Error('Failed to sync scanned order code.', { cause: error });
  }
}

export async function removePulledOrders(
  workspaceKey: string,
  orderNosToRemove: string[]
): Promise<{
  meta: WorkspaceMetaResult;
  pulledOrderNos: string[];
  scanTimes: Record<string, string>;
  removedTokens: string[];
}> {
  const removeSet = new Set(
    orderNosToRemove
      .filter((s): s is string => typeof s === 'string' && s.trim().length > 0)
      .map((s) => s.trim().toLowerCase())
  );

  try {
    return await withSqlRetry(() =>
      db.transaction(async (tx) => {
        const wsRows = await tx
          .select()
          .from(workspaces)
          .where(eq(workspaces.workspaceKey, workspaceKey))
          .limit(1)
          .for('update');

        if (wsRows.length === 0) {
          return {
            meta: { exists: false, updatedAtMs: 0, sourcesVersion: 0 },
            pulledOrderNos: [],
            scanTimes: {},
            removedTokens: [],
          };
        }

        const ws = wsRows[0];
        const existing = Array.isArray(ws.pulledOrderNos) ? ws.pulledOrderNos : [];
        const existingScanTimes = sanitizeScanTimes(ws.scanTimes);
        const removedTokens: string[] = [];
        const nextPulled = existing.filter((tok) => {
          const key = String(tok).trim().toLowerCase();
          if (removeSet.has(key)) {
            removedTokens.push(key);
            return false;
          }
          return true;
        });

        let scanTimeChanged = false;
        for (const key of removeSet) {
          if (key in existingScanTimes) {
            delete existingScanTimes[key];
            scanTimeChanged = true;
          }
        }

        if (removedTokens.length === 0 && !scanTimeChanged) {
          return {
            meta: {
              exists: true,
              updatedAtMs: ws.updatedAt.getTime(),
              sourcesVersion: ws.sourcesVersion,
            },
            pulledOrderNos: existing,
            scanTimes: existingScanTimes,
            removedTokens: [],
          };
        }

        const now = new Date();
        const updated = await tx
          .update(workspaces)
          .set({
            pulledOrderNos: nextPulled,
            scanTimes: existingScanTimes,
            updatedAt: now,
          })
          .where(eq(workspaces.id, ws.id))
          .returning({
            updatedAt: workspaces.updatedAt,
            sourcesVersion: workspaces.sourcesVersion,
          });

        return {
          meta: {
            exists: true,
            updatedAtMs: updated[0].updatedAt.getTime(),
            sourcesVersion: updated[0].sourcesVersion,
          },
          pulledOrderNos: nextPulled,
          scanTimes: existingScanTimes,
          removedTokens,
        };
      })
    );
  } catch (error) {
    console.error('Database remove pulled orders failed:', error);
    throw new Error('Failed to remove scanned order code.', { cause: error });
  }
}

export async function clearPulledOrders(
  workspaceKey: string
): Promise<{
  meta: WorkspaceMetaResult;
  pulledOrderNos: string[];
  scanTimes: Record<string, string>;
}> {
  try {
    return await withSqlRetry(() =>
      db.transaction(async (tx) => {
        const wsRows = await tx
          .select()
          .from(workspaces)
          .where(eq(workspaces.workspaceKey, workspaceKey))
          .limit(1)
          .for('update');

        if (wsRows.length === 0) {
          return {
            meta: { exists: false, updatedAtMs: 0, sourcesVersion: 0 },
            pulledOrderNos: [],
            scanTimes: {},
          };
        }

        const ws = wsRows[0];
        const now = new Date();
        const updated = await tx
          .update(workspaces)
          .set({
            pulledOrderNos: [],
            scanTimes: {},
            updatedAt: now,
          })
          .where(eq(workspaces.id, ws.id))
          .returning({
            updatedAt: workspaces.updatedAt,
            sourcesVersion: workspaces.sourcesVersion,
          });

        return {
          meta: {
            exists: true,
            updatedAtMs: updated[0].updatedAt.getTime(),
            sourcesVersion: updated[0].sourcesVersion,
          },
          pulledOrderNos: [],
          scanTimes: {},
        };
      })
    );
  } catch (error) {
    console.error('Database clear pulled orders failed:', error);
    throw new Error('Failed to clear table orders.', { cause: error });
  }
}

export async function saveExcelSource(
  workspaceKey: string,
  sourceInput: ExcelSourceInput,
  authUser?: { uid: string; email: string } | null
): Promise<WorkspaceMetaResult> {
  const sourceKey = sanitizeId(sourceInput.id, 'src');
  const filename = String(sourceInput.filename || 'Untitled.xlsx').slice(0, 260);
  const isDefault = Boolean(sourceInput.isDefault);
  const boundedRecords = Array.isArray(sourceInput.records)
    ? sourceInput.records.slice(0, MAX_ROWS_PER_SOURCE)
    : [];

  try {
    return await withSqlRetry(async () => {
      const wsSeed = await ensureWorkspaceRow(workspaceKey, authUser);

      return db.transaction(async (tx) => {
      const lockedWs = await tx
        .select()
        .from(workspaces)
        .where(eq(workspaces.id, wsSeed.id))
        .limit(1)
        .for('update');
      const ws = lockedWs[0];
      const now = new Date();
      const existingSources = await tx
        .select()
        .from(excelSources)
        .where(eq(excelSources.workspaceId, ws.id));

      const currentMatch = existingSources.find((s) => s.sourceKey === sourceKey);
      const sortOrder = currentMatch ? currentMatch.sortOrder : existingSources.length;

      const upserted = await tx
        .insert(excelSources)
        .values({
          workspaceId: ws.id,
          sourceKey,
          filename,
          isDefault,
          rowCount: boundedRecords.length,
          sortOrder,
          updatedAt: now,
        })
        .onConflictDoUpdate({
          target: [excelSources.workspaceId, excelSources.sourceKey],
          set: {
            filename,
            isDefault,
            rowCount: boundedRecords.length,
            updatedAt: now,
          },
        })
        .returning();

      const sourceRow = upserted[0];

      await tx.delete(orderRows).where(eq(orderRows.sourceId, sourceRow.id));

      for (let i = 0; i < boundedRecords.length; i += ROW_INSERT_BATCH_SIZE) {
        const slice = boundedRecords.slice(i, i + ROW_INSERT_BATCH_SIZE);
        await tx.insert(orderRows).values(
          slice.map((rec, offset) => {
            const cells = Array.isArray(rec.cells)
              ? rec.cells.map((c) => String(c ?? ''))
              : [];
            const orderNoLower = String(cells[1] ?? '').trim().toLowerCase();
            return {
              workspaceId: ws.id,
              sourceId: sourceRow.id,
              recordKey: sanitizeId(rec.id, `row-${i + offset}`),
              rowIndex: i + offset,
              orderNoLower,
              cells,
              updatedAt: now,
            };
          })
        );
      }

      const currentOrder = Array.isArray(ws.sourceOrder) ? [...ws.sourceOrder] : [];
      if (!currentOrder.includes(sourceKey)) {
        currentOrder.push(sourceKey);
      }

      const wsUpdated = await tx
        .update(workspaces)
        .set({
          sourceOrder: currentOrder,
          hasInitialized: true,
          sourcesVersion: ws.sourcesVersion + 1,
          updatedAt: now,
        })
        .where(eq(workspaces.id, ws.id))
        .returning({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
        });

      return {
        exists: true,
        updatedAtMs: wsUpdated[0].updatedAt.getTime(),
        sourcesVersion: wsUpdated[0].sourcesVersion,
      };
      });
    });
  } catch (error) {
    console.error('Database save Excel source failed:', error);
    throw new Error('Failed to save spreadsheet data to PostgreSQL.', { cause: error });
  }
}

export async function updateSourceRowsCells(
  workspaceKey: string,
  sourceKeyRaw: string,
  updates: { recordKey: string; cells: string[] }[]
): Promise<WorkspaceMetaResult> {
  const sourceKey = sanitizeId(sourceKeyRaw, 'src');
  if (updates.length === 0) {
    return getWorkspaceMeta(workspaceKey);
  }

  try {
    return await withSqlRetry(() =>
      db.transaction(async (tx) => {
      const wsRows = await tx
        .select()
        .from(workspaces)
        .where(eq(workspaces.workspaceKey, workspaceKey))
        .limit(1);
      if (wsRows.length === 0) {
        return { exists: false, updatedAtMs: 0, sourcesVersion: 0 };
      }
      const ws = wsRows[0];

      const srcRows = await tx
        .select()
        .from(excelSources)
        .where(
          and(eq(excelSources.workspaceId, ws.id), eq(excelSources.sourceKey, sourceKey))
        )
        .limit(1);
      if (srcRows.length === 0) {
        return {
          exists: true,
          updatedAtMs: ws.updatedAt.getTime(),
          sourcesVersion: ws.sourcesVersion,
        };
      }
      const src = srcRows[0];
      const now = new Date();

      for (const upd of updates.slice(0, 5000)) {
        const recordKey = sanitizeId(upd.recordKey, 'row');
        const cells = Array.isArray(upd.cells)
          ? upd.cells.map((c) => String(c ?? ''))
          : [];
        const orderNoLower = String(cells[1] ?? '').trim().toLowerCase();
        await tx
          .update(orderRows)
          .set({
            cells,
            orderNoLower,
            updatedAt: now,
          })
          .where(
            and(eq(orderRows.sourceId, src.id), eq(orderRows.recordKey, recordKey))
          );
      }

      await tx
        .update(excelSources)
        .set({ isDefault: false, updatedAt: now })
        .where(eq(excelSources.id, src.id));

      const wsUpdated = await tx
        .update(workspaces)
        .set({
          sourcesVersion: ws.sourcesVersion + 1,
          updatedAt: now,
        })
        .where(eq(workspaces.id, ws.id))
        .returning({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
        });

      return {
        exists: true,
        updatedAtMs: wsUpdated[0].updatedAt.getTime(),
        sourcesVersion: wsUpdated[0].sourcesVersion,
      };
      })
    );
  } catch (error) {
    console.error('Database update rows failed:', error);
    throw new Error('Failed to update order rows.', { cause: error });
  }
}

export async function prependOrderRow(
  workspaceKey: string,
  sourceKeyRaw: string,
  record: { id: string; cells: string[] }
): Promise<WorkspaceMetaResult | null> {
  const sourceKey = sanitizeId(sourceKeyRaw, 'src');
  const recordKey = sanitizeId(record.id, 'new');
  const cells = Array.isArray(record.cells)
    ? record.cells.map((c) => String(c ?? ''))
    : [];
  const orderNoLower = String(cells[1] ?? '').trim().toLowerCase();

  try {
    return await withSqlRetry(() =>
      db.transaction(async (tx) => {
      const wsRows = await tx
        .select()
        .from(workspaces)
        .where(eq(workspaces.workspaceKey, workspaceKey))
        .limit(1);
      if (wsRows.length === 0) return null;
      const ws = wsRows[0];

      const srcRows = await tx
        .select()
        .from(excelSources)
        .where(
          and(eq(excelSources.workspaceId, ws.id), eq(excelSources.sourceKey, sourceKey))
        )
        .limit(1);
      if (srcRows.length === 0) return null;
      const src = srcRows[0];

      const firstRows = await tx
        .select({ rowIndex: orderRows.rowIndex })
        .from(orderRows)
        .where(eq(orderRows.sourceId, src.id))
        .orderBy(asc(orderRows.rowIndex))
        .limit(1);

      const nextIndex = firstRows.length > 0 ? firstRows[0].rowIndex - 1 : 0;
      const now = new Date();

      await tx.insert(orderRows).values({
        workspaceId: ws.id,
        sourceId: src.id,
        recordKey,
        rowIndex: nextIndex,
        orderNoLower,
        cells,
        updatedAt: now,
      });

      await tx
        .update(excelSources)
        .set({
          isDefault: false,
          rowCount: src.rowCount + 1,
          updatedAt: now,
        })
        .where(eq(excelSources.id, src.id));

      const wsUpdated = await tx
        .update(workspaces)
        .set({
          sourcesVersion: ws.sourcesVersion + 1,
          updatedAt: now,
        })
        .where(eq(workspaces.id, ws.id))
        .returning({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
        });

      return {
        exists: true,
        updatedAtMs: wsUpdated[0].updatedAt.getTime(),
        sourcesVersion: wsUpdated[0].sourcesVersion,
      };
      })
    );
  } catch (error) {
    console.error('Database prepend row failed:', error);
    throw new Error('Failed to create order row.', { cause: error });
  }
}

export async function deleteOrderRowFromSource(
  workspaceKey: string,
  sourceKeyRaw: string,
  recordKeyRaw: string
): Promise<WorkspaceMetaResult> {
  const sourceKey = sanitizeId(sourceKeyRaw, 'src');
  const recordKey = sanitizeId(recordKeyRaw, 'row');

  try {
    return await withSqlRetry(() =>
      db.transaction(async (tx) => {
      const wsRows = await tx
        .select()
        .from(workspaces)
        .where(eq(workspaces.workspaceKey, workspaceKey))
        .limit(1);
      if (wsRows.length === 0) {
        return { exists: false, updatedAtMs: 0, sourcesVersion: 0 };
      }
      const ws = wsRows[0];

      const srcRows = await tx
        .select()
        .from(excelSources)
        .where(
          and(eq(excelSources.workspaceId, ws.id), eq(excelSources.sourceKey, sourceKey))
        )
        .limit(1);
      if (srcRows.length === 0) {
        return {
          exists: true,
          updatedAtMs: ws.updatedAt.getTime(),
          sourcesVersion: ws.sourcesVersion,
        };
      }
      const src = srcRows[0];
      const now = new Date();

      await tx
        .delete(orderRows)
        .where(and(eq(orderRows.sourceId, src.id), eq(orderRows.recordKey, recordKey)));

      const remaining = await tx
        .select({ id: orderRows.id })
        .from(orderRows)
        .where(eq(orderRows.sourceId, src.id));

      await tx
        .update(excelSources)
        .set({
          isDefault: false,
          rowCount: remaining.length,
          updatedAt: now,
        })
        .where(eq(excelSources.id, src.id));

      const wsUpdated = await tx
        .update(workspaces)
        .set({
          sourcesVersion: ws.sourcesVersion + 1,
          updatedAt: now,
        })
        .where(eq(workspaces.id, ws.id))
        .returning({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
        });

      return {
        exists: true,
        updatedAtMs: wsUpdated[0].updatedAt.getTime(),
        sourcesVersion: wsUpdated[0].sourcesVersion,
      };
      })
    );
  } catch (error) {
    console.error('Database delete row failed:', error);
    throw new Error('Failed to delete order row.', { cause: error });
  }
}

export async function deleteExcelSource(
  workspaceKey: string,
  sourceKeyRaw: string
): Promise<WorkspaceMetaResult> {
  const sourceKey = sanitizeId(sourceKeyRaw, 'src');
  try {
    return await withSqlRetry(() =>
      db.transaction(async (tx) => {
      const wsRows = await tx
        .select()
        .from(workspaces)
        .where(eq(workspaces.workspaceKey, workspaceKey))
        .limit(1);
      if (wsRows.length === 0) {
        return { exists: false, updatedAtMs: 0, sourcesVersion: 0 };
      }
      const ws = wsRows[0];

      await tx
        .delete(excelSources)
        .where(
          and(eq(excelSources.workspaceId, ws.id), eq(excelSources.sourceKey, sourceKey))
        );

      const nextOrder = (Array.isArray(ws.sourceOrder) ? ws.sourceOrder : []).filter(
        (id) => id !== sourceKey
      );
      const now = new Date();

      const wsUpdated = await tx
        .update(workspaces)
        .set({
          sourceOrder: nextOrder,
          sourcesVersion: ws.sourcesVersion + 1,
          updatedAt: now,
        })
        .where(eq(workspaces.id, ws.id))
        .returning({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
        });

      return {
        exists: true,
        updatedAtMs: wsUpdated[0].updatedAt.getTime(),
        sourcesVersion: wsUpdated[0].sourcesVersion,
      };
      })
    );
  } catch (error) {
    console.error('Database delete source failed:', error);
    throw new Error('Failed to delete spreadsheet source.', { cause: error });
  }
}

export async function reorderExcelSources(
  workspaceKey: string,
  orderedKeys: string[]
): Promise<WorkspaceMetaResult> {
  const cleaned = orderedKeys.slice(0, 30).map((s, idx) => sanitizeId(s, `src-${idx}`));
  try {
    return await withSqlRetry(() =>
      db.transaction(async (tx) => {
      const wsRows = await tx
        .select()
        .from(workspaces)
        .where(eq(workspaces.workspaceKey, workspaceKey))
        .limit(1);
      if (wsRows.length === 0) {
        return { exists: false, updatedAtMs: 0, sourcesVersion: 0 };
      }
      const ws = wsRows[0];
      const now = new Date();

      const existingSources = await tx
        .select()
        .from(excelSources)
        .where(eq(excelSources.workspaceId, ws.id));

      for (let idx = 0; idx < cleaned.length; idx++) {
        const key = cleaned[idx];
        const match = existingSources.find((s) => s.sourceKey === key);
        if (match) {
          await tx
            .update(excelSources)
            .set({ sortOrder: idx, updatedAt: now })
            .where(eq(excelSources.id, match.id));
        }
      }

      const wsUpdated = await tx
        .update(workspaces)
        .set({
          sourceOrder: cleaned,
          sourcesVersion: ws.sourcesVersion + 1,
          updatedAt: now,
        })
        .where(eq(workspaces.id, ws.id))
        .returning({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
        });

      return {
        exists: true,
        updatedAtMs: wsUpdated[0].updatedAt.getTime(),
        sourcesVersion: wsUpdated[0].sourcesVersion,
      };
      })
    );
  } catch (error) {
    console.error('Database reorder sources failed:', error);
    throw new Error('Failed to reorder spreadsheet sources.', { cause: error });
  }
}

export async function resetAllWorkspaceData(
  workspaceKey: string,
  columnsInput: ColumnConfigRow[],
  authUser?: { uid: string; email: string } | null
): Promise<WorkspaceMetaResult> {
  const sanitizedCols = sanitizeState({ columns: columnsInput }).columns;
  try {
    return await withSqlRetry(async () => {
      const ws = await ensureWorkspaceRow(workspaceKey, authUser);

      return db.transaction(async (tx) => {
      const srcRows = await tx
        .select({ id: excelSources.id })
        .from(excelSources)
        .where(eq(excelSources.workspaceId, ws.id));

      if (srcRows.length > 0) {
        await tx
          .delete(excelSources)
          .where(inArray(excelSources.id, srcRows.map((s) => s.id)));
      }

      const now = new Date();
      const wsUpdated = await tx
        .update(workspaces)
        .set({
          pulledOrderNos: [],
          scanTimes: {},
          columns: sanitizedCols,
          dateFilter: 'all',
          sourceOrder: [],
          sheetSyncConfig: null,
          hasInitialized: true,
          sourcesVersion: ws.sourcesVersion + 1,
          updatedAt: now,
        })
        .where(eq(workspaces.id, ws.id))
        .returning({
          updatedAt: workspaces.updatedAt,
          sourcesVersion: workspaces.sourcesVersion,
        });

      return {
        exists: true,
        updatedAtMs: wsUpdated[0].updatedAt.getTime(),
        sourcesVersion: wsUpdated[0].sourcesVersion,
      };
      });
    });
  } catch (error) {
    console.error('Database reset workspace failed:', error);
    throw new Error('Failed to reset workspace data.', { cause: error });
  }
}
