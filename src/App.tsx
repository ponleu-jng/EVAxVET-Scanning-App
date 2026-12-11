/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import { ColumnCustomizationModal } from '@/src/components/ColumnCustomizationModal';
import { DeleteSheetPinModal } from '@/src/components/DeleteSheetPinModal';
import { ExportDataModal } from '@/src/components/ExportDataModal';
import { GoogleDriveModal } from '@/src/components/GoogleDriveModal';
import { GoogleSheetSyncModal } from '@/src/components/GoogleSheetSyncModal';
import { ListToolbar } from '@/src/components/ListToolbar';
import {
  auth,
  clearDriveAccessToken,
  getDriveAccessToken,
  signInWithGoogleDrive,
  signOutGoogle,
  trySilentDriveReconnect,
} from '@/src/firebase';
import { OrderDataTable } from '@/src/components/OrderDataTable';
import { OrderFormModal } from '@/src/components/OrderFormModal';
import { RecentScansPanel } from '@/src/components/RecentScansPanel';
import { StatTiles } from '@/src/components/StatTiles';
import {
  EXCEL_HEADERS,
  INITIAL_ORDERS_DATA,
  INITIAL_SOURCE_FILE,
  IS_MONO,
} from '@/src/data/initialOrders';
import {
  COL_ADDRESS,
  COL_CHECKOUT,
  COL_CUSTOMER_NAME,
  COL_DATE,
  COL_DESCRIPTION,
  COL_FB_NAME,
  COL_NO,
  COL_ORDER_NO,
  COL_PRINTED,
  COL_SCAN_TIME,
  COL_TELEPHONE,
  COL_TOTAL,
  COL_TOTAL_QTY,
  COL_TRANSFERRED,
  ColumnConfig,
  ExcelSourceFile,
  OrderRecord,
  OrderRow,
  OrderStats,
  ScanLogEntry,
  SheetSyncConfig,
  SortState,
} from '@/src/types/orders';
import { computeOrderStats, parseSpreadsheetFile } from '@/src/utils/excelUtils';
import { DriveAuthError, type DriveFileItem } from '@/src/utils/googleDriveUtils';
import {
  appendOrdersToGoogleSheet,
  deleteOrdersFromGoogleSheet,
  fetchOrdersFromGoogleSheet,
  SheetRateLimitError,
} from '@/src/utils/googleSheetsUtils';
import {
  appendPulledOrdersToSql,
  clearPulledOrdersInSql,
  CLIENT_ID,
  CloudWorkspaceMeta,
  CloudWorkspaceSnapshot,
  CloudWorkspaceState,
  deleteExcelSourceInSql,
  deleteOrderRowInSql,
  fetchWorkspaceMetaFromSql,
  fetchWorkspaceSnapshotFromSql,
  prependOrderRowInSql,
  removePulledOrdersInSql,
  reorderExcelSourcesInSql,
  resetWorkspaceInSql,
  sanitizeCloudId,
  saveExcelSourceToSql,
  saveWorkspaceStateToSql,
  updateSourceRowsInSql,
} from '@/src/utils/postgresSync';
import {
  clearPersistedState,
  loadPersistedState,
  savePersistedKey,
} from '@/src/utils/storageUtils';

const BATCH_SIZE = 60;

const DEFAULT_VISIBLE_COLUMN_IDS = new Set<number>([
  COL_NO,
  COL_ORDER_NO,
  COL_SCAN_TIME,
  COL_DATE,
  COL_FB_NAME,
  COL_ADDRESS,
  COL_TELEPHONE,
  COL_TOTAL_QTY,
  COL_TOTAL,
  COL_TRANSFERRED,
]);

const LEGACY_11_DEFAULT_VISIBLE_IDS = new Set<number>([
  COL_NO,
  COL_ORDER_NO,
  COL_DATE,
  COL_FB_NAME,
  COL_CUSTOMER_NAME,
  COL_ADDRESS,
  COL_TELEPHONE,
  COL_TOTAL_QTY,
  COL_TOTAL,
  COL_TRANSFERRED,
  COL_DESCRIPTION,
]);

function formatScanDateTime(dateInput: Date | number = new Date()): string {
  const d = dateInput instanceof Date ? dateInput : new Date(dateInput);
  if (Number.isNaN(d.getTime())) return '';
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  const hh = String(d.getHours()).padStart(2, '0');
  const min = String(d.getMinutes()).padStart(2, '0');
  const ss = String(d.getSeconds()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd} ${hh}:${min}:${ss}`;
}

function isLegacy11DefaultColumns(cols: ColumnConfig[]): boolean {
  if (cols.length !== 38 && cols.length !== EXCEL_HEADERS.length) return false;
  if (cols[0]?.id !== COL_NO) return false;
  let visibleMatches = 0;
  for (const col of cols) {
    const expectedVisible = LEGACY_11_DEFAULT_VISIBLE_IDS.has(col.id);
    if (Boolean(col.visible) !== expectedVisible) return false;
    if (col.visible) visibleMatches++;
  }
  return visibleMatches === LEGACY_11_DEFAULT_VISIBLE_IDS.size;
}

function resolveSavedColumns(
  rawCols: ColumnConfig[] | undefined,
  fallbackDefaults: ColumnConfig[]
): ColumnConfig[] {
  if (!Array.isArray(rawCols) || rawCols.length === 0) {
    return fallbackDefaults;
  }
  if (isLegacy11DefaultColumns(rawCols)) {
    return fallbackDefaults;
  }
  if (rawCols.length === EXCEL_HEADERS.length) {
    return rawCols;
  }
  const hasScanTime = rawCols.some((c) => c.id === COL_SCAN_TIME);
  if (rawCols.length === EXCEL_HEADERS.length - 1 && !hasScanTime) {
    const migrated = [...rawCols];
    const scanCol: ColumnConfig = {
      id: COL_SCAN_TIME,
      label: EXCEL_HEADERS[COL_SCAN_TIME],
      isMono: IS_MONO[COL_SCAN_TIME] ?? true,
      visible: true,
      pinned: false,
    };
    const orderNoIdx = migrated.findIndex((c) => c.id === COL_ORDER_NO);
    if (orderNoIdx !== -1) {
      migrated.splice(orderNoIdx + 1, 0, scanCol);
    } else {
      migrated.push(scanCol);
    }
    return migrated;
  }
  return fallbackDefaults;
}

function createDefaultColumns(): ColumnConfig[] {
  const cols: ColumnConfig[] = EXCEL_HEADERS.map((label, index) => ({
    id: index,
    label,
    isMono: IS_MONO[index] ?? false,
    visible: DEFAULT_VISIBLE_COLUMN_IDS.has(index),
    pinned: index === COL_NO,
  }));
  const noColIndex = cols.findIndex((c) => c.id === COL_NO);
  if (noColIndex > 0) {
    const [noCol] = cols.splice(noColIndex, 1);
    cols.unshift(noCol);
  }
  const scanColIndex = cols.findIndex((c) => c.id === COL_SCAN_TIME);
  const orderNoIndex = cols.findIndex((c) => c.id === COL_ORDER_NO);
  if (scanColIndex !== -1 && orderNoIndex !== -1 && scanColIndex !== orderNoIndex + 1) {
    const [scanCol] = cols.splice(scanColIndex, 1);
    const updatedOrderNoIdx = cols.findIndex((c) => c.id === COL_ORDER_NO);
    cols.splice(updatedOrderNoIdx + 1, 0, scanCol);
  }
  return cols;
}

function createInitialRecords(): OrderRecord[] {
  return INITIAL_ORDERS_DATA.map((cells, idx) => ({
    id: `init-${idx}-${cells[COL_ORDER_NO] || idx}`,
    cells,
  }));
}

function createInitialSources(): ExcelSourceFile[] {
  return [
    {
      id: 'default-sample',
      filename: INITIAL_SOURCE_FILE,
      records: createInitialRecords(),
      isDefault: true,
    },
  ];
}

interface LookupMatch {
  sourceIndex: number;
  filename: string;
  record: OrderRecord;
}

type OrderLookupIndex = Map<string, LookupMatch[]>;

function buildOrderLookupIndex(sources: ExcelSourceFile[]): OrderLookupIndex {
  const index: OrderLookupIndex = new Map();
  for (let i = 0; i < sources.length; i++) {
    const src = sources[i];
    for (const record of src.records) {
      const key = (record.cells[COL_ORDER_NO] || '').trim().toLowerCase();
      if (!key) continue;
      const entry: LookupMatch = {
        sourceIndex: i,
        filename: src.filename,
        record,
      };
      const existing = index.get(key);
      if (existing) {
        existing.push(entry);
      } else {
        index.set(key, [entry]);
      }
    }
  }
  return index;
}

function lookupOrderInIndex(
  orderNoLower: string,
  index: OrderLookupIndex,
  dateFilter: string = 'all'
): LookupMatch | null {
  const matches = index.get(orderNoLower);
  if (!matches || matches.length === 0) return null;
  if (dateFilter === 'all') {
    return matches[0];
  }
  for (const m of matches) {
    if ((m.record.cells[COL_DATE] || '').trim() === dateFilter) {
      return m;
    }
  }
  return null;
}

function createMissingOrderRecord(orderNo: string): OrderRecord {
  const cells = new Array<string>(EXCEL_HEADERS.length).fill('');
  cells[COL_ORDER_NO] = orderNo;
  cells[COL_DESCRIPTION] = 'No data in Excel';
  return {
    id: `missing-${orderNo}`,
    cells,
    isMissing: true,
  };
}

function assembleOrderedSources(
  rawSources: ExcelSourceFile[],
  order: string[]
): ExcelSourceFile[] {
  const map = new Map<string, ExcelSourceFile>();
  for (const s of rawSources) {
    map.set(s.id, s);
  }
  const assembled: ExcelSourceFile[] = [];
  const seen = new Set<string>();
  for (const id of order) {
    if (seen.has(id)) continue;
    const found = map.get(id);
    if (found) {
      seen.add(id);
      assembled.push(found);
    } else if (id === 'default-sample') {
      seen.add(id);
      assembled.push(createInitialSources()[0]);
    }
  }
  for (const s of rawSources) {
    if (!seen.has(s.id)) {
      seen.add(s.id);
      assembled.push(s);
    }
  }
  return assembled;
}

export default function App() {
  const [excelSources, setExcelSources] = useState<ExcelSourceFile[]>(createInitialSources);
  const [priorStats, setPriorStats] = useState<OrderStats | null>(null);

  const defaultColumns = useMemo(() => createDefaultColumns(), []);
  const [columns, setColumns] = useState<ColumnConfig[]>(defaultColumns);

  const [orderNoInput, setOrderNoInput] = useState('');
  const [searchInput, setSearchInput] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [pulledOrderNos, setPulledOrderNos] = useState<string[]>([]);
  const [scanTimes, setScanTimes] = useState<Record<string, string>>({});
  const [dateFilter, setDateFilter] = useState<string>('all');
  const [sortState, setSortState] = useState<SortState>({
    columnId: null,
    direction: null,
  });

  const [renderedCount, setRenderedCount] = useState<number>(BATCH_SIZE);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(() => new Set());
  const [isImporting, setIsImporting] = useState(false);
  const [orderNoFocusSignal, setOrderNoFocusSignal] = useState<{
    seq: number;
    selectText: boolean;
  }>({ seq: 0, selectText: false });

  const lastInputAtRef = useRef<number>(0);
  const prevInputLenRef = useRef<number>(0);
  const fastStreakRef = useRef<number>(0);

  const [isColumnsModalOpen, setIsColumnsModalOpen] = useState(false);
  const [isExportModalOpen, setIsExportModalOpen] = useState(false);
  const [isDriveModalOpen, setIsDriveModalOpen] = useState(false);
  const [isSheetSyncModalOpen, setIsSheetSyncModalOpen] = useState(false);
  const [isDeleteDataModalOpen, setIsDeleteDataModalOpen] = useState(false);
  const [pendingSheetDelete, setPendingSheetDelete] = useState<{
    records: OrderRecord[];
    localFallbackIds?: string[];
  } | null>(null);
  const [isDeletingFromSheet, setIsDeletingFromSheet] = useState(false);
  const [sheetDeleteError, setSheetDeleteError] = useState<string | null>(null);
  const [sheetSyncConfig, setSheetSyncConfig] = useState<SheetSyncConfig | null>(null);
  const [sheetSyncedCount, setSheetSyncedCount] = useState(0);
  const [viewMode, setViewMode] = useState<'table' | 'sheet'>('table');
  const [sheetOrders, setSheetOrders] = useState<OrderRecord[]>([]);
  const [hasLoadedSheetOrders, setHasLoadedSheetOrders] = useState(false);
  const [isLoadingSheetOrders, setIsLoadingSheetOrders] = useState(false);
  const [sheetNeedsAuth, setSheetNeedsAuth] = useState(false);
  const [recentScans, setRecentScans] = useState<ScanLogEntry[]>([]);
  const [soundEnabled, setSoundEnabled] = useState<boolean>(() => {
    try {
      return window.localStorage.getItem('evaxvet-sound-enabled') !== 'false';
    } catch {
      return true;
    }
  });
  const [orderModalState, setOrderModalState] = useState<{
    isOpen: boolean;
    mode: 'create' | 'edit';
    record: OrderRecord | null;
  }>({
    isOpen: false,
    mode: 'create',
    record: null,
  });

  const [authUser, setAuthUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [isSigningIn, setIsSigningIn] = useState(false);
  const [isAutoConnectingDrive, setIsAutoConnectingDrive] = useState(false);
  const [cloudReady, setCloudReady] = useState(false);

  const activeUid = authUser?.uid ?? null;

  const excelSourcesRef = useRef<ExcelSourceFile[]>(excelSources);
  excelSourcesRef.current = excelSources;
  const pulledOrderNosRef = useRef<string[]>(pulledOrderNos);
  pulledOrderNosRef.current = pulledOrderNos;
  const scanTimesRef = useRef<Record<string, string>>(scanTimes);
  scanTimesRef.current = scanTimes;
  const columnsRef = useRef<ColumnConfig[]>(columns);
  columnsRef.current = columns;
  const dateFilterRef = useRef<string>(dateFilter);
  dateFilterRef.current = dateFilter;
  const sheetSyncConfigRef = useRef<SheetSyncConfig | null>(sheetSyncConfig);
  sheetSyncConfigRef.current = sheetSyncConfig;
  const sheetOrdersRef = useRef<OrderRecord[]>(sheetOrders);
  sheetOrdersRef.current = sheetOrders;
  const hasLoadedSheetOrdersRef = useRef<boolean>(hasLoadedSheetOrders);
  hasLoadedSheetOrdersRef.current = hasLoadedSheetOrders;
  const sheetLastFetchedAtRef = useRef<number>(0);
  const sheetFetchInFlightRef = useRef<Promise<OrderRecord[] | null> | null>(null);
  const sheetSyncQueueRef = useRef<Promise<void>>(Promise.resolve());
  const pendingSheetBatchRef = useRef<OrderRecord[]>([]);
  const pendingSheetBatchTimerRef = useRef<number | null>(null);
  const pendingSheetRetryTimerRef = useRef<number | null>(null);
  const unsyncedSheetRecordsRef = useRef<OrderRecord[]>([]);
  const handleEnsureDriveTokenRef = useRef<
    ((forceAccountSelect?: boolean) => Promise<string | null>) | null
  >(null);
  const recentScansRef = useRef<ScanLogEntry[]>(recentScans);
  recentScansRef.current = recentScans;
  const soundEnabledRef = useRef<boolean>(soundEnabled);
  soundEnabledRef.current = soundEnabled;

  const preAuthDataRef = useRef<{
    excelSources: ExcelSourceFile[];
    pulledOrderNos: string[];
    scanTimes: Record<string, string>;
    columns: ColumnConfig[];
    dateFilter: string;
    selectedIds: string[];
  } | null>(null);

  const cloudReadyRef = useRef(false);
  const lastSyncedSigRef = useRef('');
  const lastMetaRef = useRef<CloudWorkspaceMeta>({
    exists: false,
    updatedAtMs: 0,
    sourcesVersion: 0,
  });
  const inFlightLocalPulledTokensRef = useRef<Set<string>>(new Set());
  const pendingWorkspaceWriteCountRef = useRef<number>(0);
  const pendingSourcesWriteCountRef = useRef<number>(0);

  const [toastMessage, setToastMessage] = useState<{
    text: string;
    tone: 'neutral' | 'error';
    action?: { label: string; onClick: () => void };
  } | null>(null);

  const showToast = useCallback(
    (
      text: string,
      tone: 'neutral' | 'error' = 'neutral',
      action?: { label: string; onClick: () => void }
    ) => {
      setToastMessage({ text, tone, action });
      window.setTimeout(
        () => {
          setToastMessage((prev) => (prev?.text === text ? null : prev));
        },
        action ? 10000 : 4500
      );
    },
    []
  );

  useEffect(() => {
    const unsubAuth = onAuthStateChanged(auth, (user) => {
      setAuthUser(user);
      setAuthReady(true);
    });
    return () => {
      unsubAuth();
    };
  }, []);

  useEffect(() => {
    let cancelled = false;
    void loadPersistedState().then((saved) => {
      if (cancelled || !saved) return;
      if (saved.sheetSyncConfig) {
        setSheetSyncConfig((prev) => prev ?? saved.sheetSyncConfig ?? null);
      }
      if (Array.isArray(saved.recentScans) && saved.recentScans.length > 0) {
        const initialScans = saved.recentScans.slice(0, 10);
        setRecentScans((prev) => (prev.length > 0 ? prev : initialScans));
      }
      if (typeof saved.soundEnabled === 'boolean') {
        soundEnabledRef.current = saved.soundEnabled;
        setSoundEnabled(saved.soundEnabled);
      }
    });
    return () => {
      cancelled = true;
    };
  }, []);

  const applyRemoteSnapshot = useCallback(
    (snapshot: CloudWorkspaceSnapshot, options?: { updateSources?: boolean }) => {
      if (!snapshot.exists || !snapshot.state) return;

      const remoteState = snapshot.state;
      const validColumns = resolveSavedColumns(remoteState.columns, defaultColumns);

      const orderedSources =
        options?.updateSources !== false
          ? assembleOrderedSources(snapshot.sources, remoteState.sourceOrder)
          : excelSourcesRef.current;

      const mergedPulled = [...remoteState.pulledOrderNos];
      const mergedScanTimes: Record<string, string> =
        remoteState.scanTimes && typeof remoteState.scanTimes === 'object'
          ? { ...remoteState.scanTimes }
          : {};
      for (const pendingTok of inFlightLocalPulledTokensRef.current) {
        if (!mergedPulled.includes(pendingTok)) {
          mergedPulled.push(pendingTok);
        }
        if (scanTimesRef.current[pendingTok]) {
          mergedScanTimes[pendingTok] = scanTimesRef.current[pendingTok];
        }
      }

      const addedCount = Math.max(0, mergedPulled.length - pulledOrderNosRef.current.length);
      const isInitialSnapshot = !lastMetaRef.current.exists;
      const incomingSheetConfig =
        remoteState.sheetSyncConfig !== undefined
          ? remoteState.sheetSyncConfig
          : sheetSyncConfigRef.current;
      const resolvedSheetConfig =
        isInitialSnapshot && !incomingSheetConfig && sheetSyncConfigRef.current
          ? sheetSyncConfigRef.current
          : (incomingSheetConfig ?? null);

      lastSyncedSigRef.current = JSON.stringify({
        columns: remoteState.columns,
        dateFilter: remoteState.dateFilter,
        sourceOrder: orderedSources.map((s) => s.id),
        sheetSyncConfig: resolvedSheetConfig,
      });
      lastMetaRef.current = {
        exists: true,
        updatedAtMs: snapshot.updatedAtMs,
        sourcesVersion: snapshot.sourcesVersion,
      };

      if (options?.updateSources !== false) {
        setExcelSources(orderedSources);
      }
      pulledOrderNosRef.current = mergedPulled;
      setPulledOrderNos(mergedPulled);
      scanTimesRef.current = mergedScanTimes;
      setScanTimes(mergedScanTimes);
      if (addedCount > 0) {
        setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, mergedPulled.length));
      }
      setColumns(validColumns);
      setDateFilter(remoteState.dateFilter);
      if (remoteState.sheetSyncConfig !== undefined) {
        sheetSyncConfigRef.current = resolvedSheetConfig;
        setSheetSyncConfig(resolvedSheetConfig);
        void savePersistedKey('sheetSyncConfig', resolvedSheetConfig ?? undefined);
      }
    },
    [defaultColumns]
  );

  useEffect(() => {
    if (!authReady) return;
    let active = true;
    const targetUid = activeUid;
    cloudReadyRef.current = false;
    lastSyncedSigRef.current = '';
    lastMetaRef.current = { exists: false, updatedAtMs: 0, sourcesVersion: 0 };
    inFlightLocalPulledTokensRef.current.clear();
    pendingWorkspaceWriteCountRef.current = 0;
    pendingSourcesWriteCountRef.current = 0;
    setExcelSources([]);
    setCloudReady(false);

    const hydrateFromLocalFallback = async () => {
      const preAuth = targetUid ? preAuthDataRef.current : null;
      preAuthDataRef.current = null;

      const hasPreAuth =
        Boolean(preAuth) &&
        ((preAuth?.excelSources.length ?? 0) > 0 ||
          (preAuth?.pulledOrderNos.length ?? 0) > 0);

      const localSaved = hasPreAuth ? null : await loadPersistedState();
      if (!active) return null;

      const rawSources = hasPreAuth ? preAuth!.excelSources : localSaved?.excelSources;
      const initialSources: ExcelSourceFile[] =
        Array.isArray(rawSources) && rawSources.length > 0
          ? rawSources.map((s, idx) => ({
              ...s,
              id: sanitizeCloudId(s.id, `src-${idx}`),
            }))
          : createInitialSources();

      const rawPulled = hasPreAuth ? preAuth!.pulledOrderNos : localSaved?.pulledOrderNos;
      const initialPulled = Array.isArray(rawPulled) ? rawPulled : [];

      const rawScanTimes = hasPreAuth ? preAuth!.scanTimes : localSaved?.scanTimes;
      const initialScanTimes =
        rawScanTimes && typeof rawScanTimes === 'object' ? { ...rawScanTimes } : {};

      const rawCols = hasPreAuth ? preAuth!.columns : localSaved?.columns;
      const initialCols = resolveSavedColumns(rawCols, defaultColumns);

      const rawDateFilter = hasPreAuth ? preAuth!.dateFilter : localSaved?.dateFilter;
      const initialDateFilter =
        typeof rawDateFilter === 'string' ? rawDateFilter : 'all';

      const initialSheetSyncConfig =
        localSaved?.sheetSyncConfig ?? sheetSyncConfigRef.current ?? null;

      return {
        initialSources,
        initialPulled,
        initialScanTimes,
        initialCols,
        initialDateFilter,
        initialSheetSyncConfig,
      };
    };

    const initializeFromSql = async () => {
      try {
        const snapshot = await fetchWorkspaceSnapshotFromSql();
        if (!active) return;

        if (!snapshot.exists || !snapshot.state) {
          const fallback = await hydrateFromLocalFallback();
          if (!active || !fallback) return;

          const payload: CloudWorkspaceState = {
            pulledOrderNos: fallback.initialPulled,
            scanTimes: fallback.initialScanTimes,
            columns: fallback.initialCols,
            dateFilter: fallback.initialDateFilter,
            sourceOrder: fallback.initialSources.map((s) => s.id),
            hasInitialized: true,
            sheetSyncConfig: fallback.initialSheetSyncConfig,
          };

          lastSyncedSigRef.current = JSON.stringify({
            columns: payload.columns,
            dateFilter: payload.dateFilter,
            sourceOrder: payload.sourceOrder,
            sheetSyncConfig: payload.sheetSyncConfig ?? null,
          });

          pulledOrderNosRef.current = payload.pulledOrderNos;
          scanTimesRef.current = fallback.initialScanTimes;
          sheetSyncConfigRef.current = fallback.initialSheetSyncConfig;
          setExcelSources(fallback.initialSources);
          setPulledOrderNos(payload.pulledOrderNos);
          setScanTimes(fallback.initialScanTimes);
          setColumns(payload.columns);
          setDateFilter(payload.dateFilter);
          setSheetSyncConfig(fallback.initialSheetSyncConfig);
          setRenderedCount((prev) =>
            Math.max(prev, BATCH_SIZE, payload.pulledOrderNos.length)
          );
          setSelectedIds(new Set());
          cloudReadyRef.current = true;
          setCloudReady(true);

          try {
            let latestMeta = await saveWorkspaceStateToSql(payload);
            for (const src of fallback.initialSources) {
              if (!src.isDefault) {
                latestMeta = await saveExcelSourceToSql(src);
              }
            }
            if (active) {
              lastMetaRef.current = latestMeta;
            }
          } catch (syncErr) {
            if (active) {
              showToast(
                syncErr instanceof Error
                  ? syncErr.message
                  : 'PostgreSQL sync error — saved locally.',
                'error'
              );
            }
          }
          return;
        }

        preAuthDataRef.current = null;
        applyRemoteSnapshot(snapshot, { updateSources: true });
        setSelectedIds(new Set());
        cloudReadyRef.current = true;
        setCloudReady(true);
      } catch (err) {
        if (!active) return;
        const fallback = await hydrateFromLocalFallback();
        if (!active || !fallback) return;

        lastSyncedSigRef.current = JSON.stringify({
          columns: fallback.initialCols,
          dateFilter: fallback.initialDateFilter,
          sourceOrder: fallback.initialSources.map((s) => s.id),
          sheetSyncConfig: fallback.initialSheetSyncConfig,
        });
        pulledOrderNosRef.current = fallback.initialPulled;
        scanTimesRef.current = fallback.initialScanTimes;
        sheetSyncConfigRef.current = fallback.initialSheetSyncConfig;
        setExcelSources(fallback.initialSources);
        setPulledOrderNos(fallback.initialPulled);
        setScanTimes(fallback.initialScanTimes);
        setColumns(fallback.initialCols);
        setDateFilter(fallback.initialDateFilter);
        setSheetSyncConfig(fallback.initialSheetSyncConfig);
        setSelectedIds(new Set());
        cloudReadyRef.current = true;
        setCloudReady(true);
        showToast(
          err instanceof Error
            ? `Database temporarily unavailable (${err.message}). Using local cache.`
            : 'Database temporarily unavailable. Using local cache.',
          'error'
        );
      }
    };

    void initializeFromSql();

    return () => {
      active = false;
    };
  }, [authReady, activeUid, defaultColumns, applyRemoteSnapshot, showToast]);

  useEffect(() => {
    if (!authReady || !cloudReady) return;
    let active = true;
    let checking = false;
    let ws: WebSocket | null = null;
    let reconnectTimer: number | null = null;
    let reconnectDelay = 1000;

    const mergeIncomingPulledState = (
      incomingPulled: string[],
      incomingScanTimes: Record<string, string>,
      meta?: CloudWorkspaceMeta
    ) => {
      const mergedPulled = [...incomingPulled];
      const mergedScanTimes: Record<string, string> = { ...incomingScanTimes };
      for (const pendingTok of inFlightLocalPulledTokensRef.current) {
        if (!mergedPulled.includes(pendingTok)) {
          mergedPulled.push(pendingTok);
        }
        if (scanTimesRef.current[pendingTok]) {
          mergedScanTimes[pendingTok] = scanTimesRef.current[pendingTok];
        }
      }
      const addedCount = Math.max(0, mergedPulled.length - pulledOrderNosRef.current.length);
      pulledOrderNosRef.current = mergedPulled;
      scanTimesRef.current = mergedScanTimes;
      setPulledOrderNos(mergedPulled);
      setScanTimes(mergedScanTimes);
      if (addedCount > 0) {
        setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, mergedPulled.length));
      }
      if (meta && meta.exists) {
        lastMetaRef.current = meta;
      }
    };

    const syncSnapshotFromServer = async (updateSources: boolean) => {
      if (!active || checking) return;
      if (
        pendingWorkspaceWriteCountRef.current > 0 ||
        pendingSourcesWriteCountRef.current > 0 ||
        inFlightLocalPulledTokensRef.current.size > 0
      ) {
        return;
      }
      checking = true;
      try {
        const snapshot = await fetchWorkspaceSnapshotFromSql();
        if (!active) return;
        if (
          pendingWorkspaceWriteCountRef.current > 0 ||
          pendingSourcesWriteCountRef.current > 0 ||
          inFlightLocalPulledTokensRef.current.size > 0
        ) {
          return;
        }
        if (snapshot.exists) {
          applyRemoteSnapshot(snapshot, { updateSources });
        }
      } catch {
        // Ignore transient sync fetch errors
      } finally {
        checking = false;
      }
    };

    const checkRemoteChanges = async () => {
      if (!active || checking) return;
      if (document.visibilityState === 'hidden') return;
      if (
        pendingWorkspaceWriteCountRef.current > 0 ||
        pendingSourcesWriteCountRef.current > 0 ||
        inFlightLocalPulledTokensRef.current.size > 0
      ) {
        return;
      }

      checking = true;
      try {
        const meta = await fetchWorkspaceMetaFromSql();
        if (!active || !meta.exists) return;
        if (
          pendingWorkspaceWriteCountRef.current > 0 ||
          pendingSourcesWriteCountRef.current > 0 ||
          inFlightLocalPulledTokensRef.current.size > 0
        ) {
          return;
        }

        const sourcesChanged =
          meta.sourcesVersion !== lastMetaRef.current.sourcesVersion;
        const workspaceChanged =
          meta.updatedAtMs !== lastMetaRef.current.updatedAtMs;

        if (!sourcesChanged && !workspaceChanged) return;

        const snapshot = await fetchWorkspaceSnapshotFromSql();
        if (!active) return;
        if (
          pendingWorkspaceWriteCountRef.current > 0 ||
          pendingSourcesWriteCountRef.current > 0 ||
          inFlightLocalPulledTokensRef.current.size > 0
        ) {
          return;
        }

        if (snapshot.exists) {
          applyRemoteSnapshot(snapshot, { updateSources: sourcesChanged });
        }
      } catch {
        // Ignore transient background poll errors
      } finally {
        checking = false;
      }
    };

    const connectWebSocket = () => {
      if (!active || typeof WebSocket === 'undefined') return;
      const protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
      const socketUrl = `${protocol}//${window.location.host}/ws`;
      let socket: WebSocket;
      try {
        socket = new WebSocket(socketUrl);
      } catch {
        return;
      }
      ws = socket;

      socket.addEventListener('open', () => {
        reconnectDelay = 1000;
        void (async () => {
          let idToken: string | undefined;
          try {
            if (auth.currentUser) {
              idToken = await auth.currentUser.getIdToken();
            }
          } catch {
            // Fall back without token if unavailable
          }
          if (active && socket.readyState === WebSocket.OPEN) {
            socket.send(
              JSON.stringify({
                type: 'auth',
                idToken,
                clientId: CLIENT_ID,
              })
            );
          }
        })();
      });

      socket.addEventListener('message', (event) => {
        if (!active) return;
        try {
          const msg = JSON.parse(String(event.data)) as {
            type?: string;
            originClientId?: string | null;
            pulledOrderNos?: string[];
            scanTimes?: Record<string, string>;
            sourcesChanged?: boolean;
            meta?: CloudWorkspaceMeta | null;
          };
          if (msg.originClientId && msg.originClientId === CLIENT_ID) {
            return;
          }

          if (msg.type === 'joined' && msg.meta?.exists) {
            const sourcesChanged =
              msg.meta.sourcesVersion !== lastMetaRef.current.sourcesVersion;
            const workspaceChanged =
              msg.meta.updatedAtMs !== lastMetaRef.current.updatedAtMs;
            if (sourcesChanged || workspaceChanged) {
              void syncSnapshotFromServer(sourcesChanged);
            }
          } else if (
            (msg.type === 'orders:pulled' || msg.type === 'orders:unpulled') &&
            Array.isArray(msg.pulledOrderNos)
          ) {
            mergeIncomingPulledState(
              msg.pulledOrderNos,
              msg.scanTimes && typeof msg.scanTimes === 'object' ? msg.scanTimes : {},
              msg.meta ?? undefined
            );
          } else if (msg.type === 'orders:cleared') {
            mergeIncomingPulledState([], {}, msg.meta ?? undefined);
          } else if (msg.type === 'workspace:updated') {
            void syncSnapshotFromServer(Boolean(msg.sourcesChanged));
          } else if (msg.type === 'workspace:reset') {
            void syncSnapshotFromServer(true);
          }
        } catch {
          // Ignore malformed WebSocket payloads
        }
      });

      socket.addEventListener('close', () => {
        if (!active) return;
        if (ws === socket) ws = null;
        if (reconnectTimer !== null) {
          window.clearTimeout(reconnectTimer);
        }
        reconnectTimer = window.setTimeout(() => {
          reconnectDelay = Math.min(5000, reconnectDelay * 2);
          connectWebSocket();
        }, reconnectDelay);
      });

      socket.addEventListener('error', () => {
        // close event triggers reconnect
      });
    };

    connectWebSocket();

    const intervalId = window.setInterval(() => {
      void checkRemoteChanges();
    }, 5000);

    const onFocusOrVisible = () => {
      if (document.visibilityState === 'visible') {
        void checkRemoteChanges();
      }
    };
    window.addEventListener('focus', onFocusOrVisible);
    document.addEventListener('visibilitychange', onFocusOrVisible);

    return () => {
      active = false;
      if (reconnectTimer !== null) {
        window.clearTimeout(reconnectTimer);
      }
      if (ws) {
        try {
          ws.close();
        } catch {
          // ignore close errors
        }
        ws = null;
      }
      window.clearInterval(intervalId);
      window.removeEventListener('focus', onFocusOrVisible);
      document.removeEventListener('visibilitychange', onFocusOrVisible);
    };
  }, [authReady, activeUid, cloudReady, applyRemoteSnapshot]);

  useEffect(() => {
    if (!authReady || !cloudReady || !cloudReadyRef.current) return;
    const sourceOrder = excelSources.map((s) => s.id);
    const sig = JSON.stringify({
      columns,
      dateFilter,
      sourceOrder,
      sheetSyncConfig,
    });
    if (sig === lastSyncedSigRef.current) return;
    lastSyncedSigRef.current = sig;

    let fired = false;
    pendingWorkspaceWriteCountRef.current += 1;
    const timer = window.setTimeout(() => {
      fired = true;
      void saveWorkspaceStateToSql({
        pulledOrderNos: pulledOrderNosRef.current,
        scanTimes: scanTimesRef.current,
        columns,
        dateFilter,
        sourceOrder,
        hasInitialized: true,
        sheetSyncConfig,
      })
        .then((meta) => {
          lastMetaRef.current = meta;
        })
        .catch((err) => {
          showToast(
            err instanceof Error ? err.message : 'Failed to sync workspace state.',
            'error'
          );
        })
        .finally(() => {
          pendingWorkspaceWriteCountRef.current = Math.max(
            0,
            pendingWorkspaceWriteCountRef.current - 1
          );
        });
    }, 200);

    return () => {
      window.clearTimeout(timer);
      if (!fired) {
        pendingWorkspaceWriteCountRef.current = Math.max(
          0,
          pendingWorkspaceWriteCountRef.current - 1
        );
      }
    };
  }, [
    authReady,
    activeUid,
    cloudReady,
    columns,
    dateFilter,
    excelSources,
    sheetSyncConfig,
    showToast,
  ]);

  useEffect(() => {
    if (!authReady || !cloudReady || !cloudReadyRef.current) return;
    const timer = window.setTimeout(() => {
      void savePersistedKey('excelSources', excelSources);
      void savePersistedKey('pulledOrderNos', pulledOrderNos);
      void savePersistedKey('scanTimes', scanTimes);
      void savePersistedKey('columns', columns);
      void savePersistedKey('dateFilter', dateFilter);
      void savePersistedKey('sheetSyncConfig', sheetSyncConfig ?? undefined);
    }, 500);
    return () => window.clearTimeout(timer);
  }, [
    authReady,
    cloudReady,
    excelSources,
    pulledOrderNos,
    scanTimes,
    columns,
    dateFilter,
    sheetSyncConfig,
  ]);

  useEffect(() => {
    if (!isDeleteDataModalOpen) return;
    function onKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        setIsDeleteDataModalOpen(false);
      }
    }
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isDeleteDataModalOpen]);

  const doubleAudioRef = useRef<HTMLAudioElement | null>(null);
  const wrongAudioRef = useRef<HTMLAudioElement | null>(null);
  const okAudioRef = useRef<HTMLAudioElement | null>(null);

  useEffect(() => {
    if (typeof Audio === 'undefined') return;
    if (!doubleAudioRef.current) {
      const a = new Audio('/assets/aistudio/Double_ee6bb3b2.mp3');
      a.preload = 'auto';
      doubleAudioRef.current = a;
    }
    if (!wrongAudioRef.current) {
      const a = new Audio('/assets/aistudio/Wrong_74e9b502.mp3');
      a.preload = 'auto';
      wrongAudioRef.current = a;
    }
    if (!okAudioRef.current) {
      const a = new Audio('/assets/aistudio/OK_20663ed2.mp3');
      a.preload = 'auto';
      okAudioRef.current = a;
    }
  }, []);

  const playAlertSound = useCallback((type: 'double' | 'wrong' | 'ok') => {
    if (!soundEnabledRef.current) {
      for (const audioRef of [doubleAudioRef, wrongAudioRef, okAudioRef]) {
        if (audioRef.current && !audioRef.current.paused) {
          audioRef.current.pause();
          audioRef.current.currentTime = 0;
        }
      }
      return;
    }
    try {
      const src =
        type === 'double'
          ? '/assets/aistudio/Double_ee6bb3b2.mp3'
          : type === 'wrong'
            ? '/assets/aistudio/Wrong_74e9b502.mp3'
            : '/assets/aistudio/OK_20663ed2.mp3';
      const ref =
        type === 'double'
          ? doubleAudioRef
          : type === 'wrong'
            ? wrongAudioRef
            : okAudioRef;

      for (const otherRef of [doubleAudioRef, wrongAudioRef, okAudioRef]) {
        if (otherRef !== ref && otherRef.current && !otherRef.current.paused) {
          otherRef.current.pause();
          otherRef.current.currentTime = 0;
        }
      }

      if (!ref.current) {
        const a = new Audio(src);
        a.preload = 'auto';
        ref.current = a;
      }
      const audio = ref.current;
      audio.currentTime = 0;
      const playPromise = audio.play();
      if (playPromise && typeof playPromise.catch === 'function') {
        playPromise.catch(() => {
          // Ignore browser autoplay restrictions when triggered outside direct user gesture
        });
      }
    } catch {
      // Ignore audio playback errors
    }
  }, []);

  const handleToggleSound = useCallback(() => {
    const next = !soundEnabledRef.current;
    soundEnabledRef.current = next;
    setSoundEnabled(next);
    if (!next) {
      for (const audioRef of [doubleAudioRef, wrongAudioRef, okAudioRef]) {
        if (audioRef.current && !audioRef.current.paused) {
          audioRef.current.pause();
          audioRef.current.currentTime = 0;
        }
      }
    }
    try {
      window.localStorage.setItem('evaxvet-sound-enabled', String(next));
    } catch {
      // Ignore storage restrictions
    }
    void savePersistedKey('soundEnabled', next);
    showToast(next ? 'Notification sound turned ON.' : 'Notification sound muted.');
  }, [showToast]);

  const allSourceOrders = useMemo(
    () => excelSources.flatMap((s) => s.records),
    [excelSources]
  );

  const orderLookupIndex = useMemo(
    () => buildOrderLookupIndex(excelSources),
    [excelSources]
  );
  const orderLookupIndexRef = useRef<OrderLookupIndex>(orderLookupIndex);
  orderLookupIndexRef.current = orderLookupIndex;

  const availableDates = useMemo(() => {
    const unique = new Set<string>();
    for (const order of allSourceOrders) {
      const d = (order.cells[COL_DATE] || '').trim();
      if (d) unique.add(d);
    }
    for (const order of sheetOrders) {
      const d = (order.cells[COL_DATE] || '').trim();
      if (d) unique.add(d);
    }
    return Array.from(unique).sort((a, b) => b.localeCompare(a));
  }, [allSourceOrders, sheetOrders]);

  const sortOrdersList = useCallback(
    (list: OrderRecord[]): OrderRecord[] => {
      if (sortState.columnId === null || sortState.direction === null) {
        return list;
      }
      const colId = sortState.columnId;
      const dir = sortState.direction === 'asc' ? 1 : -1;
      const isMono = IS_MONO[colId];

      return [...list].sort((a, b) => {
        const va = (a.cells[colId] ?? '').trim();
        const vb = (b.cells[colId] ?? '').trim();
        if (va === vb) return 0;
        if (!va) return 1;
        if (!vb) return -1;

        if (isMono) {
          const na = Number(va);
          const nb = Number(vb);
          if (!Number.isNaN(na) && !Number.isNaN(nb)) {
            return (na - nb) * dir;
          }
        }
        return va.localeCompare(vb) * dir;
      });
    },
    [sortState]
  );

  const sheetMatchedOrders = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [];
    const matched = sheetOrders.filter((rec) => {
      if (dateFilter !== 'all' && (rec.cells[COL_DATE] || '').trim() !== dateFilter) {
        return false;
      }
      return rec.cells.some((cell) => String(cell ?? '').toLowerCase().includes(q));
    });
    return sortOrdersList(matched);
  }, [sheetOrders, searchQuery, dateFilter, sortOrdersList]);

  // Waterfall lookup: prioritize File 1 (index 0) when pulling scanned Order Nos.; search ONLY queries Google Sheet (never Import Excel)
  const { filteredOrders, pulledTableOrders, sheetMatchCount } = useMemo(() => {
    const inputTokens = orderNoInput
      .trim()
      .split(/[\s,;]+/)
      .map((t) => t.trim().toLowerCase())
      .filter(Boolean);

    const orderedKeys: string[] = [...pulledOrderNos];
    for (const tok of inputTokens) {
      if (!orderedKeys.includes(tok)) {
        orderedKeys.push(tok);
      }
    }

    const attachScanTime = (rec: OrderRecord): OrderRecord => {
      const orderNoKey = (rec.cells[COL_ORDER_NO] || '').trim().toLowerCase();
      const recordedScanTime =
        (orderNoKey ? scanTimes[orderNoKey] : '') ||
        rec.cells[COL_SCAN_TIME] ||
        '';
      if (
        (rec.cells[COL_SCAN_TIME] ?? '') === recordedScanTime &&
        rec.cells.length >= EXCEL_HEADERS.length
      ) {
        return rec;
      }
      const nextCells = [...rec.cells];
      while (nextCells.length < EXCEL_HEADERS.length) {
        nextCells.push('');
      }
      nextCells[COL_SCAN_TIME] = recordedScanTime;
      return { ...rec, cells: nextCells };
    };

    const q = searchQuery.trim().toLowerCase();
    const matchesSearch = (record: OrderRecord): boolean => {
      if (!q) return true;
      return record.cells.some((cell) =>
        String(cell ?? '').toLowerCase().includes(q)
      );
    };

    const pulledSet = new Set(pulledOrderNos);
    const seenOrderNos = new Set<string>();
    const allPulledRows: OrderRecord[] = [];
    const matchedPulledRows: OrderRecord[] = [];

    for (const key of orderedKeys) {
      if (seenOrderNos.has(key)) continue;
      const hit = lookupOrderInIndex(key, orderLookupIndex, dateFilter);
      if (hit) {
        seenOrderNos.add(key);
        const enriched = attachScanTime(hit.record);
        allPulledRows.push(enriched);
        if (matchesSearch(enriched)) {
          matchedPulledRows.push(enriched);
        }
      } else if (pulledSet.has(key) && dateFilter === 'all') {
        seenOrderNos.add(key);
        const missingRec = attachScanTime(createMissingOrderRecord(key));
        allPulledRows.push(missingRec);
        if (matchesSearch(missingRec)) {
          matchedPulledRows.push(missingRec);
        }
      }
    }

    if (viewMode === 'sheet') {
      return {
        filteredOrders: sheetMatchedOrders,
        pulledTableOrders: allPulledRows,
        sheetMatchCount: sheetMatchedOrders.length,
      };
    }

    if (orderedKeys.length === 0) {
      if (!q) {
        return {
          filteredOrders: [] as OrderRecord[],
          pulledTableOrders: [] as OrderRecord[],
          sheetMatchCount: 0,
        };
      }
      return {
        filteredOrders: sheetMatchedOrders,
        pulledTableOrders: [] as OrderRecord[],
        sheetMatchCount: sheetMatchedOrders.length,
      };
    }

    return {
      filteredOrders: sortOrdersList(matchedPulledRows),
      pulledTableOrders: allPulledRows,
      sheetMatchCount: q ? sheetMatchedOrders.length : 0,
    };
  }, [
    viewMode,
    sheetMatchedOrders,
    orderLookupIndex,
    orderNoInput,
    pulledOrderNos,
    scanTimes,
    dateFilter,
    searchQuery,
    sortOrdersList,
  ]);

  const stats = useMemo(
    () => computeOrderStats(filteredOrders.map((r) => r.cells)),
    [filteredOrders]
  );

  const visibleColumns = useMemo(
    () => columns.filter((c) => c.visible),
    [columns]
  );

  const selectedOrdersList = useMemo(
    () => filteredOrders.filter((r) => selectedIds.has(r.id)),
    [filteredOrders, selectedIds]
  );

  const selectedFilteredCount = selectedOrdersList.length;

  const allFilteredSelected =
    filteredOrders.length > 0 && selectedFilteredCount === filteredOrders.length;

  const nextOrderNo = useMemo(() => {
    let maxNo = 1072750;
    for (const r of allSourceOrders) {
      const n = parseInt(r.cells[COL_ORDER_NO] || '0', 10);
      if (!Number.isNaN(n) && n > maxNo) {
        maxNo = n;
      }
    }
    return String(maxNo + 1);
  }, [allSourceOrders]);

  const handleOrderNoInputChange = (val: string) => {
    const now = performance.now();
    const delta = val.length - prevInputLenRef.current;
    if (val.trim() === '') {
      fastStreakRef.current = 0;
    } else if (delta > 0 && now - lastInputAtRef.current < 65) {
      fastStreakRef.current += delta;
    } else {
      fastStreakRef.current = 0;
    }
    lastInputAtRef.current = now;
    prevInputLenRef.current = val.length;

    setOrderNoInput(val);
    setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, pulledOrderNosRef.current.length));
  };

  const loadOrdersFromConfiguredSheet = useCallback(
    async (options?: { silent?: boolean; force?: boolean }): Promise<OrderRecord[] | null> => {
      const cfg = sheetSyncConfigRef.current;
      if (!cfg?.spreadsheetId || !cfg.enabled) {
        setSheetOrders([]);
        setHasLoadedSheetOrders(false);
        hasLoadedSheetOrdersRef.current = false;
        setSheetNeedsAuth(false);
        return [];
      }

      if (
        !options?.force &&
        hasLoadedSheetOrdersRef.current &&
        Date.now() - sheetLastFetchedAtRef.current < 15_000
      ) {
        return sheetOrdersRef.current;
      }

      if (sheetFetchInFlightRef.current) {
        return sheetFetchInFlightRef.current;
      }

      const task = (async (): Promise<OrderRecord[] | null> => {
        setIsLoadingSheetOrders(true);
        try {
          let token = getDriveAccessToken();
          if (!token && authUser?.email) {
            token = await trySilentDriveReconnect();
          }
          if (!token) {
            setSheetNeedsAuth(true);
            if (!options?.silent) {
              showToast('Sign in with Google to load orders from Google Sheet.', 'error');
            }
            return null;
          }

          setSheetNeedsAuth(false);
          try {
            const res = await fetchOrdersFromGoogleSheet(token, {
              spreadsheetId: cfg.spreadsheetId,
              sheetName: cfg.sheetName,
            });
            setSheetOrders(res.records);
            setHasLoadedSheetOrders(true);
            hasLoadedSheetOrdersRef.current = true;
            sheetLastFetchedAtRef.current = Date.now();
            return res.records;
          } catch (err) {
            if (err instanceof DriveAuthError) {
              clearDriveAccessToken();
              const refreshed = await trySilentDriveReconnect();
              if (refreshed) {
                const retryRes = await fetchOrdersFromGoogleSheet(refreshed, {
                  spreadsheetId: cfg.spreadsheetId,
                  sheetName: cfg.sheetName,
                });
                setSheetOrders(retryRes.records);
                setHasLoadedSheetOrders(true);
                hasLoadedSheetOrdersRef.current = true;
                setSheetNeedsAuth(false);
                sheetLastFetchedAtRef.current = Date.now();
                return retryRes.records;
              }
              setSheetNeedsAuth(true);
              if (!options?.silent) {
                showToast('Google Sheet permission expired. Please sign in again.', 'error');
              }
              return null;
            }
            if (!options?.silent) {
              showToast(
                err instanceof Error
                  ? err.message
                  : 'Failed to load orders from Google Sheet.',
                'error'
              );
            }
            return null;
          }
        } finally {
          setIsLoadingSheetOrders(false);
          sheetFetchInFlightRef.current = null;
        }
      })();

      sheetFetchInFlightRef.current = task;
      return task;
    },
    [authUser?.email, showToast]
  );

  // Lazy-load Google Sheet: clear cached sheet rows when target config or account changes;
  // actual Google Sheet rows are fetched only on Search or Refresh.
  useEffect(() => {
    if (!cloudReady) return;
    setSheetOrders([]);
    setHasLoadedSheetOrders(false);
    hasLoadedSheetOrdersRef.current = false;
    setSheetNeedsAuth(false);
    sheetLastFetchedAtRef.current = 0;
  }, [
    cloudReady,
    authUser?.email,
    sheetSyncConfig?.enabled,
    sheetSyncConfig?.spreadsheetId,
    sheetSyncConfig?.sheetName,
  ]);

  const mergeRecordsIntoBuffer = useCallback(
    (buffer: OrderRecord[], incoming: OrderRecord[]) => {
      const seen = new Set(
        buffer.map((r) => (r.cells[COL_ORDER_NO] || '').trim().toLowerCase() || r.id)
      );
      for (const rec of incoming) {
        const key = (rec.cells[COL_ORDER_NO] || '').trim().toLowerCase() || rec.id;
        if (!seen.has(key)) {
          seen.add(key);
          buffer.push(rec);
        }
      }
    },
    []
  );

  const runSheetAppendBatch = useCallback(
    (batch: OrderRecord[], configSnapshot?: SheetSyncConfig | null) => {
      const cfg = configSnapshot ?? sheetSyncConfigRef.current;
      if (!cfg?.enabled || batch.length === 0) return;

      const colsToSave =
        cfg.saveAllColumns !== false
          ? columnsRef.current
          : columnsRef.current.filter((c) => c.visible);

      const applySyncedRowsToUi = (syncedRecords: OrderRecord[], appendedCount: number) => {
        setSheetNeedsAuth(false);
        if (appendedCount <= 0) return;
        setSheetSyncedCount((prev) => prev + appendedCount);
        setSheetOrders((prev) => {
          const existingNos = new Set(
            prev
              .map((r) => (r.cells[COL_ORDER_NO] || '').trim().toLowerCase())
              .filter(Boolean)
          );
          const freshRows: OrderRecord[] = [];
          for (const rec of syncedRecords) {
            const orderNoKey = (rec.cells[COL_ORDER_NO] || '').trim().toLowerCase();
            if (orderNoKey && existingNos.has(orderNoKey)) continue;
            if (orderNoKey) existingNos.add(orderNoKey);
            const padded = [...rec.cells];
            while (padded.length < EXCEL_HEADERS.length) {
              padded.push('');
            }
            freshRows.push({
              ...rec,
              id: `gsheet-live-${Date.now()}-${orderNoKey || freshRows.length}`,
              cells: padded,
            });
          }
          return freshRows.length > 0 ? [...freshRows.reverse(), ...prev] : prev;
        });
      };

      const promptReconnect = () => {
        setSheetNeedsAuth(true);
        const queuedCount = unsyncedSheetRecordsRef.current.length;
        showToast(
          `Google Sheet session expired (${queuedCount} pending). Click Reconnect to auto-save.`,
          'error',
          {
            label: 'Reconnect',
            onClick: () => {
              void handleEnsureDriveTokenRef.current?.(false);
            },
          }
        );
      };

      sheetSyncQueueRef.current = sheetSyncQueueRef.current.then(async () => {
        const currentCfg = sheetSyncConfigRef.current;
        if (!currentCfg?.enabled || currentCfg.spreadsheetId !== cfg.spreadsheetId) {
          return;
        }

        let activeToken = getDriveAccessToken();
        if (!activeToken && authUser?.email) {
          activeToken = await trySilentDriveReconnect();
        }
        if (!activeToken) {
          mergeRecordsIntoBuffer(unsyncedSheetRecordsRef.current, batch);
          promptReconnect();
          return;
        }

        const attemptAppend = async (token: string) => {
          return appendOrdersToGoogleSheet(token, {
            spreadsheetId: cfg.spreadsheetId,
            sheetName: cfg.sheetName,
            columns: colsToSave,
            records: batch,
            deduplicateByOrderNo: true,
          });
        };

        try {
          const res = await attemptAppend(activeToken);
          applySyncedRowsToUi(batch, res.appendedCount);
        } catch (err) {
          if (err instanceof DriveAuthError) {
            clearDriveAccessToken();
            const refreshed = authUser?.email ? await trySilentDriveReconnect() : null;
            if (refreshed) {
              try {
                const retryRes = await attemptAppend(refreshed);
                applySyncedRowsToUi(batch, retryRes.appendedCount);
                return;
              } catch (retryErr) {
                if (!(retryErr instanceof DriveAuthError)) {
                  mergeRecordsIntoBuffer(unsyncedSheetRecordsRef.current, batch);
                  showToast(
                    retryErr instanceof Error
                      ? `Google Sheet auto-save paused: ${retryErr.message}`
                      : 'Google Sheet auto-save paused.',
                    'error'
                  );
                  return;
                }
              }
            }
            mergeRecordsIntoBuffer(unsyncedSheetRecordsRef.current, batch);
            promptReconnect();
          } else if (err instanceof SheetRateLimitError) {
            mergeRecordsIntoBuffer(unsyncedSheetRecordsRef.current, batch);
            if (pendingSheetRetryTimerRef.current !== null) {
              window.clearTimeout(pendingSheetRetryTimerRef.current);
            }
            pendingSheetRetryTimerRef.current = window.setTimeout(() => {
              pendingSheetRetryTimerRef.current = null;
              const retryBatch = unsyncedSheetRecordsRef.current.splice(0);
              if (retryBatch.length > 0 && sheetSyncConfigRef.current?.enabled) {
                runSheetAppendBatch(retryBatch, sheetSyncConfigRef.current);
              }
            }, 8000);
            showToast(
              'Google Sheets busy — queued scans will retry automatically in a few seconds.',
              'neutral'
            );
          } else {
            mergeRecordsIntoBuffer(unsyncedSheetRecordsRef.current, batch);
            showToast(
              err instanceof Error
                ? `Google Sheet auto-save failed: ${err.message}`
                : 'Google Sheet auto-save failed.',
              'error'
            );
          }
        }
      });
    },
    [authUser?.email, mergeRecordsIntoBuffer, showToast]
  );

  const flushPendingSheetBatch = useCallback(
    (configSnapshot?: SheetSyncConfig | null) => {
      if (pendingSheetBatchTimerRef.current !== null) {
        window.clearTimeout(pendingSheetBatchTimerRef.current);
        pendingSheetBatchTimerRef.current = null;
      }
      if (pendingSheetBatchRef.current.length === 0) return;
      const batch = pendingSheetBatchRef.current.splice(0);
      runSheetAppendBatch(batch, configSnapshot);
    },
    [runSheetAppendBatch]
  );

  const flushUnsyncedSheetRecords = useCallback(() => {
    const cfg = sheetSyncConfigRef.current;
    if (!cfg?.enabled) return;
    if (pendingSheetBatchRef.current.length > 0) {
      flushPendingSheetBatch(cfg);
    }
    if (unsyncedSheetRecordsRef.current.length > 0) {
      const pending = unsyncedSheetRecordsRef.current.splice(0);
      runSheetAppendBatch(pending, cfg);
    }
  }, [flushPendingSheetBatch, runSheetAppendBatch]);

  const enqueueSheetAppend = useCallback(
    (recordsToSync: OrderRecord[], configSnapshot?: SheetSyncConfig | null) => {
      const cfg = configSnapshot ?? sheetSyncConfigRef.current;
      if (!cfg?.enabled || recordsToSync.length === 0) return;

      mergeRecordsIntoBuffer(pendingSheetBatchRef.current, recordsToSync);

      if (pendingSheetBatchRef.current.length >= 15) {
        flushPendingSheetBatch(cfg);
        return;
      }

      if (pendingSheetBatchTimerRef.current !== null) {
        window.clearTimeout(pendingSheetBatchTimerRef.current);
      }
      pendingSheetBatchTimerRef.current = window.setTimeout(() => {
        flushPendingSheetBatch(cfg);
      }, 650);
    },
    [flushPendingSheetBatch, mergeRecordsIntoBuffer]
  );

  useEffect(() => {
    return () => {
      if (pendingSheetBatchTimerRef.current !== null) {
        window.clearTimeout(pendingSheetBatchTimerRef.current);
      }
      if (pendingSheetRetryTimerRef.current !== null) {
        window.clearTimeout(pendingSheetRetryTimerRef.current);
      }
    };
  }, []);

  const handlePullOrderNo = useCallback(() => {
    const tokens = orderNoInput
      .trim()
      .split(/[\s,;]+/)
      .map((t) => t.trim().toLowerCase())
      .filter(Boolean);

    if (tokens.length === 0) return;

    const existingPulledSet = new Set(pulledOrderNosRef.current);
    const newTokens: string[] = [];
    const newTokensSet = new Set<string>();
    const foundTokens: string[] = [];
    const duplicateTokens: string[] = [];
    const missingTokens: string[] = [];
    const hitSources = new Set<string>();
    const recordsForSheet: OrderRecord[] = [];
    const activeSheetCfg = sheetSyncConfigRef.current;
    const scanNow = Date.now();
    const scanTimestamp = formatScanDateTime(scanNow);
    const newScanEntries: ScanLogEntry[] = [];

    const withSheetScanTime = (rec: OrderRecord): OrderRecord => {
      const nextCells = [...rec.cells];
      while (nextCells.length < EXCEL_HEADERS.length) {
        nextCells.push('');
      }
      if (!nextCells[COL_SCAN_TIME]) {
        nextCells[COL_SCAN_TIME] = scanTimestamp;
      }
      return { ...rec, cells: nextCells };
    };

    for (let i = 0; i < tokens.length; i++) {
      const tok = tokens[i];
      const hit = lookupOrderInIndex(tok, orderLookupIndex);
      const alreadyPulled = existingPulledSet.has(tok) || newTokensSet.has(tok);
      if (alreadyPulled) {
        duplicateTokens.push(tok);
        newScanEntries.push({
          id: `scan-${scanNow}-${i}-${tok}`,
          orderNo: hit?.record.cells[COL_ORDER_NO] || tok,
          scannedAt: scanNow,
          status: 'duplicate',
          sourceLabel: 'Already in table',
          customerName: hit?.record.cells[COL_CUSTOMER_NAME] || undefined,
          total: hit?.record.cells[COL_TOTAL] || undefined,
        });
      } else if (hit) {
        foundTokens.push(tok);
        newTokens.push(tok);
        newTokensSet.add(tok);
        hitSources.add(`File ${hit.sourceIndex + 1} (${hit.filename})`);
        recordsForSheet.push(withSheetScanTime(hit.record));
        newScanEntries.push({
          id: `scan-${scanNow}-${i}-${tok}`,
          orderNo: hit.record.cells[COL_ORDER_NO] || tok,
          scannedAt: scanNow,
          status: 'found',
          sourceLabel: hit.filename,
          customerName: hit.record.cells[COL_CUSTOMER_NAME] || undefined,
          total: hit.record.cells[COL_TOTAL] || undefined,
        });
      } else {
        missingTokens.push(tok);
        newTokens.push(tok);
        if (activeSheetCfg?.enabled && activeSheetCfg.includeMissing) {
          recordsForSheet.push(withSheetScanTime(createMissingOrderRecord(tok)));
        }
        newScanEntries.push({
          id: `scan-${scanNow}-${i}-${tok}`,
          orderNo: tok,
          scannedAt: scanNow,
          status: 'missing',
          sourceLabel: 'No data in Excel',
        });
      }
    }

    if (newScanEntries.length > 0) {
      const nextRecentScans = [
        ...newScanEntries.reverse(),
        ...recentScansRef.current,
      ].slice(0, 10);
      recentScansRef.current = nextRecentScans;
      setRecentScans(nextRecentScans);
      void savePersistedKey('recentScans', nextRecentScans);
    }

    if (newTokens.length > 0) {
      const nextPulled = [...pulledOrderNosRef.current];
      const addedScanTimes: Record<string, string> = {};
      for (const tok of newTokens) {
        if (!nextPulled.includes(tok)) nextPulled.push(tok);
        inFlightLocalPulledTokensRef.current.add(tok);
        addedScanTimes[tok] = scanTimestamp;
      }
      pulledOrderNosRef.current = nextPulled;

      const nextScanTimes = { ...scanTimesRef.current, ...addedScanTimes };
      scanTimesRef.current = nextScanTimes;

      const sourceOrder = excelSourcesRef.current.map((s) => s.id);

      setPulledOrderNos(nextPulled);
      setScanTimes(nextScanTimes);
      void savePersistedKey('pulledOrderNos', nextPulled);
      void savePersistedKey('scanTimes', nextScanTimes);

      if (cloudReadyRef.current) {
        void appendPulledOrdersToSql(
          newTokens,
          {
            pulledOrderNos: nextPulled,
            scanTimes: nextScanTimes,
            columns: columnsRef.current,
            dateFilter: dateFilterRef.current,
            sourceOrder,
            hasInitialized: true,
            sheetSyncConfig: sheetSyncConfigRef.current,
          },
          addedScanTimes
        )
          .then((res) => {
            lastMetaRef.current = res.meta;
            const stillInFlight = new Set(inFlightLocalPulledTokensRef.current);
            for (const tok of newTokens) {
              stillInFlight.delete(tok);
            }
            const mergedPulled = [...res.pulledOrderNos];
            const mergedScanTimes: Record<string, string> = { ...res.scanTimes };
            for (const pendingTok of stillInFlight) {
              if (!mergedPulled.includes(pendingTok)) {
                mergedPulled.push(pendingTok);
              }
              if (scanTimesRef.current[pendingTok]) {
                mergedScanTimes[pendingTok] = scanTimesRef.current[pendingTok];
              }
            }
            pulledOrderNosRef.current = mergedPulled;
            scanTimesRef.current = mergedScanTimes;
            setPulledOrderNos(mergedPulled);
            setScanTimes(mergedScanTimes);
            setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, mergedPulled.length));

            const racedDuplicates = newTokens.filter((tok) =>
              res.duplicateTokens.includes(tok)
            );
            if (racedDuplicates.length > 0) {
              playAlertSound('double');
              showToast(
                `Order "${racedDuplicates.join(', ')}" was already scanned on another device.`,
                'error'
              );
            }

            if (activeSheetCfg?.enabled && recordsForSheet.length > 0) {
              const addedSet = new Set(res.addedTokens);
              const nonDuplicateRecords = recordsForSheet.filter((rec) => {
                const k = (rec.cells[COL_ORDER_NO] || '').trim().toLowerCase();
                return k ? addedSet.has(k) : true;
              });
              if (nonDuplicateRecords.length > 0) {
                enqueueSheetAppend(nonDuplicateRecords, activeSheetCfg);
              }
            }
          })
          .catch((err) => {
            if (activeSheetCfg?.enabled && recordsForSheet.length > 0) {
              enqueueSheetAppend(recordsForSheet, activeSheetCfg);
            }
            showToast(
              err instanceof Error ? err.message : 'Failed to auto-sync order code.',
              'error'
            );
          })
          .finally(() => {
            for (const tok of newTokens) {
              inFlightLocalPulledTokensRef.current.delete(tok);
            }
          });
      } else {
        if (activeSheetCfg?.enabled && recordsForSheet.length > 0) {
          enqueueSheetAppend(recordsForSheet, activeSheetCfg);
        }
        for (const tok of newTokens) {
          inFlightLocalPulledTokensRef.current.delete(tok);
        }
      }
    }

    fastStreakRef.current = 0;
    prevInputLenRef.current = 0;
    setOrderNoInput('');
    setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, pulledOrderNosRef.current.length));
    setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));

    if (missingTokens.length > 0) {
      playAlertSound('wrong');
      const sourceDesc = Array.from(hitSources).join(', ');
      showToast(
        foundTokens.length > 0
          ? `Pulled ${foundTokens.length} order(s) from ${sourceDesc}. Saved missing Order No.: ${missingTokens.join(', ')}.`
          : `Saved Order No. "${missingTokens.join(', ')}" (no data in Excel).`,
        'error'
      );
      return;
    }

    if (duplicateTokens.length > 0) {
      playAlertSound('double');
      showToast(
        newTokens.length > 0
          ? `Pulled ${newTokens.length} order(s). Duplicate Order No.: ${duplicateTokens.join(', ')}.`
          : `Duplicate Order No. "${duplicateTokens.join(', ')}" — already in table.`,
        'error'
      );
      return;
    }

    playAlertSound('ok');
    const sourceDesc = Array.from(hitSources).join(', ');
    showToast(
      `Pulled ${newTokens.length} ${newTokens.length === 1 ? 'order' : 'orders'} from ${sourceDesc}.`
    );
  }, [orderNoInput, orderLookupIndex, showToast, playAlertSound, enqueueSheetAppend]);

  // Auto-pull scanned barcodes (even without trailing Enter/Tab) or exact Order No. matches
  useEffect(() => {
    const trimmed = orderNoInput.trim();
    if (!trimmed) return;

    const tokens = trimmed
      .split(/[\s,;]+/)
      .map((t) => t.trim().toLowerCase())
      .filter(Boolean);
    if (tokens.length === 0) return;

    const allMatched = tokens.every(
      (tok) => lookupOrderInIndex(tok, orderLookupIndex) !== null
    );
    const isScannerBurst = fastStreakRef.current >= 3;

    if (!allMatched && fastStreakRef.current < 4) {
      return;
    }

    const delayMs = allMatched ? (isScannerBurst ? 80 : 250) : 220;
    const timer = window.setTimeout(() => {
      handlePullOrderNo();
    }, delayMs);

    return () => window.clearTimeout(timer);
  }, [orderNoInput, orderLookupIndex, handlePullOrderNo]);

  const handleSearchSubmit = useCallback(() => {
    const trimmed = searchInput.trim();
    setSearchQuery(trimmed);
    setRenderedCount(BATCH_SIZE);
    if (
      trimmed &&
      cloudReadyRef.current &&
      sheetSyncConfigRef.current?.enabled &&
      sheetSyncConfigRef.current.spreadsheetId
    ) {
      const isStale =
        !hasLoadedSheetOrdersRef.current ||
        Date.now() - sheetLastFetchedAtRef.current > 15_000;
      if (isStale) {
        void loadOrdersFromConfiguredSheet({ silent: false });
      }
    }
  }, [searchInput, loadOrdersFromConfiguredSheet]);

  const handleDateFilterChange = (date: string) => {
    setDateFilter(date);
    setRenderedCount(BATCH_SIZE);
  };

  const handleToggleSort = (columnId: number) => {
    if (columnId === COL_NO) {
      setSortState({ columnId: null, direction: null });
      return;
    }
    setSortState((prev) => {
      if (prev.columnId !== columnId) {
        return { columnId, direction: 'asc' };
      }
      if (prev.direction === 'asc') {
        return { columnId, direction: 'desc' };
      }
      return { columnId: null, direction: null };
    });
  };

  const handleToggleSelectAll = () => {
    if (allFilteredSelected) {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const r of filteredOrders) next.delete(r.id);
        return next;
      });
    } else {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const r of filteredOrders) next.add(r.id);
        return next;
      });
    }
  };

  const handleToggleRowSelection = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) {
        next.delete(id);
      } else {
        next.add(id);
      }
      return next;
    });
  };

  const handleBulkMarkPrinted = (printed: boolean) => {
    const val = printed ? '1' : '0';
    const currentSources = excelSourcesRef.current;
    const touched: {
      updated: ExcelSourceFile;
      wasDefault: boolean;
      updates: { recordKey: string; cells: string[] }[];
    }[] = [];

    const nextSources = currentSources.map((src) => {
      const updates: { recordKey: string; cells: string[] }[] = [];
      const nextRecords = src.records.map((r) => {
        if (!selectedIds.has(r.id)) return r;
        const nextCells = [...r.cells];
        nextCells[COL_PRINTED] = val;
        updates.push({ recordKey: r.id, cells: nextCells });
        return { ...r, cells: nextCells };
      });
      if (updates.length === 0) return src;
      const updated: ExcelSourceFile = { ...src, isDefault: false, records: nextRecords };
      touched.push({
        updated,
        wasDefault: Boolean(src.isDefault),
        updates,
      });
      return updated;
    });

    setExcelSources(nextSources);
    for (const item of touched) {
      pendingSourcesWriteCountRef.current += 1;
      const op = item.wasDefault
        ? saveExcelSourceToSql(item.updated)
        : updateSourceRowsInSql(item.updated.id, item.updates);
      op.then((meta) => {
        lastMetaRef.current = meta;
      })
        .catch((err) => {
          showToast(err instanceof Error ? err.message : 'Database sync error.', 'error');
        })
        .finally(() => {
          pendingSourcesWriteCountRef.current = Math.max(
            0,
            pendingSourcesWriteCountRef.current - 1
          );
        });
    }
    showToast(
      `Marked ${selectedIds.size} ${selectedIds.size === 1 ? 'order' : 'orders'} as ${printed ? 'Printed' : 'Unprinted'}.`
    );
  };

  const handleBulkMarkCheckout = () => {
    const nowTime = `${new Date().toISOString().slice(0, 10)} ${new Date()
      .toTimeString()
      .slice(0, 5)}`;
    const currentSources = excelSourcesRef.current;
    const touched: {
      updated: ExcelSourceFile;
      wasDefault: boolean;
      updates: { recordKey: string; cells: string[] }[];
    }[] = [];

    const nextSources = currentSources.map((src) => {
      const updates: { recordKey: string; cells: string[] }[] = [];
      const nextRecords = src.records.map((r) => {
        if (!selectedIds.has(r.id)) return r;
        const nextCells = [...r.cells];
        nextCells[COL_CHECKOUT] = '1';
        if (!nextCells[34]) nextCells[34] = nowTime;
        updates.push({ recordKey: r.id, cells: nextCells });
        return { ...r, cells: nextCells };
      });
      if (updates.length === 0) return src;
      const updated: ExcelSourceFile = { ...src, isDefault: false, records: nextRecords };
      touched.push({
        updated,
        wasDefault: Boolean(src.isDefault),
        updates,
      });
      return updated;
    });

    setExcelSources(nextSources);
    for (const item of touched) {
      pendingSourcesWriteCountRef.current += 1;
      const op = item.wasDefault
        ? saveExcelSourceToSql(item.updated)
        : updateSourceRowsInSql(item.updated.id, item.updates);
      op.then((meta) => {
        lastMetaRef.current = meta;
      })
        .catch((err) => {
          showToast(err instanceof Error ? err.message : 'Database sync error.', 'error');
        })
        .finally(() => {
          pendingSourcesWriteCountRef.current = Math.max(
            0,
            pendingSourcesWriteCountRef.current - 1
          );
        });
    }
    showToast(
      `Marked ${selectedIds.size} ${selectedIds.size === 1 ? 'order' : 'orders'} as Checked Out.`
    );
  };

  const handleBulkDeleteSelected = () => {
    const selectedRows = filteredOrders.filter((r) => selectedIds.has(r.id));
    const sheetTargets = selectedRows.filter((r) => r.id.startsWith('gsheet-'));
    if (sheetTargets.length > 0 || viewMode === 'sheet') {
      if (sheetTargets.length === 0) {
        showToast('Click row(s) in Google Sheet view to select which order to delete.', 'error');
        return;
      }
      setSheetDeleteError(null);
      setPendingSheetDelete({
        records: sheetTargets,
        localFallbackIds: selectedRows
          .filter((r) => !r.id.startsWith('gsheet-'))
          .map((r) => r.id),
      });
      return;
    }

    const count = selectedIds.size;
    const deletedOrderNos = new Set(
      selectedRows.map((r) => (r.cells[COL_ORDER_NO] || '').trim().toLowerCase())
    );
    for (const no of deletedOrderNos) {
      inFlightLocalPulledTokensRef.current.delete(no);
    }
    const nextPulledAfterBulkDelete = pulledOrderNosRef.current.filter(
      (no) => !deletedOrderNos.has(no)
    );
    pulledOrderNosRef.current = nextPulledAfterBulkDelete;
    setPulledOrderNos(nextPulledAfterBulkDelete);
    const nextScanTimesAfterBulkDelete = { ...scanTimesRef.current };
    for (const no of deletedOrderNos) {
      delete nextScanTimesAfterBulkDelete[no];
    }
    scanTimesRef.current = nextScanTimesAfterBulkDelete;
    setScanTimes(nextScanTimesAfterBulkDelete);
    const currentTokens = orderNoInput
      .trim()
      .split(/[\s,;]+/)
      .map((t) => t.trim().toLowerCase())
      .filter(Boolean);
    if (currentTokens.some((t) => deletedOrderNos.has(t))) {
      const remaining = currentTokens.filter((t) => !deletedOrderNos.has(t)).join(' ');
      fastStreakRef.current = 0;
      prevInputLenRef.current = remaining.length;
      setOrderNoInput(remaining);
    }
    setSelectedIds(new Set());
    setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));
    if (cloudReadyRef.current && deletedOrderNos.size > 0) {
      pendingWorkspaceWriteCountRef.current += 1;
      void removePulledOrdersInSql(Array.from(deletedOrderNos))
        .then((res) => {
          lastMetaRef.current = res.meta;
        })
        .catch((err) => {
          showToast(err instanceof Error ? err.message : 'Failed to sync deleted orders.', 'error');
        })
        .finally(() => {
          pendingWorkspaceWriteCountRef.current = Math.max(
            0,
            pendingWorkspaceWriteCountRef.current - 1
          );
        });
    }
    showToast(`Removed ${count} ${count === 1 ? 'order' : 'orders'} from view.`);
  };

  const handleDeleteOrderAction = () => {
    if (selectedIds.size > 0) {
      handleBulkDeleteSelected();
      return;
    }

    if (filteredOrders.length === 1) {
      const singleTarget = filteredOrders[0];
      if (singleTarget.id.startsWith('gsheet-') || viewMode === 'sheet') {
        setSheetDeleteError(null);
        setPendingSheetDelete({ records: [singleTarget] });
        return;
      }

      const targetOrderNo = (singleTarget.cells[COL_ORDER_NO] || '')
        .trim()
        .toLowerCase();
      inFlightLocalPulledTokensRef.current.delete(targetOrderNo);
      const nextPulledAfterSingleDelete = pulledOrderNosRef.current.filter(
        (no) => no !== targetOrderNo
      );
      pulledOrderNosRef.current = nextPulledAfterSingleDelete;
      setPulledOrderNos(nextPulledAfterSingleDelete);
      const nextScanTimesAfterSingleDelete = { ...scanTimesRef.current };
      delete nextScanTimesAfterSingleDelete[targetOrderNo];
      scanTimesRef.current = nextScanTimesAfterSingleDelete;
      setScanTimes(nextScanTimesAfterSingleDelete);
      fastStreakRef.current = 0;
      prevInputLenRef.current = 0;
      setOrderNoInput('');
      setSelectedIds(new Set());
      setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));
      if (cloudReadyRef.current && targetOrderNo) {
        pendingWorkspaceWriteCountRef.current += 1;
        void removePulledOrdersInSql([targetOrderNo])
          .then((res) => {
            lastMetaRef.current = res.meta;
          })
          .catch((err) => {
            showToast(err instanceof Error ? err.message : 'Failed to sync deleted order.', 'error');
          })
          .finally(() => {
            pendingWorkspaceWriteCountRef.current = Math.max(
              0,
              pendingWorkspaceWriteCountRef.current - 1
            );
          });
      }
      showToast('Removed 1 order from view.');
      return;
    }

    if (filteredOrders.length === 0 && orderNoInput.trim() !== '') {
      fastStreakRef.current = 0;
      prevInputLenRef.current = 0;
      setOrderNoInput('');
      setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));
      return;
    }

    if (filteredOrders.length > 1) {
      showToast('Click row(s) in the table to select which order to delete.', 'error');
    }
  };

  const handleImportFiles = async (files: File[]) => {
    if (files.length === 0) return;
    setIsImporting(true);
    try {
      const parsedSources: ExcelSourceFile[] = [];
      const stamp = Date.now();
      let totalLoaded = 0;

      for (let fIdx = 0; fIdx < files.length; fIdx++) {
        const file = files[fIdx];
        const parsedRows = await parseSpreadsheetFile(file);
        if (parsedRows.length === 0) continue;

        const records: OrderRecord[] = parsedRows.map((cells, rIdx) => ({
          id: `imp-${stamp}-${fIdx}-${rIdx}`,
          cells,
        }));
        totalLoaded += records.length;
        parsedSources.push({
          id: sanitizeCloudId(`src-${stamp}-${fIdx}`),
          filename: file.name,
          records,
          isDefault: false,
        });
      }

      if (parsedSources.length === 0) {
        showToast('No data rows found in the selected Excel file(s).', 'error');
        return;
      }

      setPriorStats(computeOrderStats(allSourceOrders.map((r) => r.cells)));

      const prevSources = excelSourcesRef.current;
      const onlyDefault = prevSources.length === 1 && prevSources[0].isDefault;
      const base = onlyDefault ? [] : [...prevSources];
      const removedIds: string[] = onlyDefault ? [prevSources[0].id] : [];
      const sourcesToSave: ExcelSourceFile[] = [];

      for (const incoming of parsedSources) {
        const existingIdx = base.findIndex(
          (b) => b.filename.toLowerCase() === incoming.filename.toLowerCase()
        );
        if (existingIdx !== -1) {
          const reused: ExcelSourceFile = {
            ...incoming,
            id: sanitizeCloudId(base[existingIdx].id, 'src'),
          };
          base[existingIdx] = reused;
          sourcesToSave.push(reused);
        } else {
          base.push(incoming);
          sourcesToSave.push(incoming);
        }
      }

      setExcelSources(base);

      pendingSourcesWriteCountRef.current += 1;
      let syncedAllToSql = true;
      try {
        for (const rId of removedIds) {
          lastMetaRef.current = await deleteExcelSourceInSql(rId);
        }
        for (const src of sourcesToSave) {
          lastMetaRef.current = await saveExcelSourceToSql(src);
        }
      } catch (syncErr) {
        syncedAllToSql = false;
        showToast(
          syncErr instanceof Error
            ? syncErr.message
            : 'Failed to save spreadsheet to PostgreSQL.',
          'error'
        );
      } finally {
        pendingSourcesWriteCountRef.current = Math.max(
          0,
          pendingSourcesWriteCountRef.current - 1
        );
      }

      setSelectedIds(new Set());
      setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, pulledOrderNosRef.current.length));
      if (syncedAllToSql) {
        showToast(
          `Loaded ${parsedSources.length} Excel ${parsedSources.length === 1 ? 'file' : 'files'} (${totalLoaded.toLocaleString('en-US')} orders). File 1 is searched first.`
        );
      }
    } catch (err) {
      showToast(
        err instanceof Error ? err.message : 'Failed to parse spreadsheet file.',
        'error'
      );
    } finally {
      setIsImporting(false);
    }
  };

  const handleImportDriveRows = async (file: DriveFileItem, parsedRows: OrderRow[]) => {
    if (parsedRows.length === 0) return;

    const stamp = Date.now();
    const records: OrderRecord[] = parsedRows.map((cells, rIdx) => {
      const isMissingRow =
        (cells[COL_DESCRIPTION] || '').trim() === 'No data in Excel' &&
        !(cells[COL_DATE] || '').trim() &&
        !(cells[COL_CUSTOMER_NAME] || '').trim() &&
        !(cells[COL_FB_NAME] || '').trim();
      return {
        id: `drv-${stamp}-${rIdx}`,
        cells,
        ...(isMissingRow ? { isMissing: true } : {}),
      };
    });

    const restoredOrderNos: string[] = [];
    const restoredSeen = new Set<string>();
    for (const r of records) {
      const no = (r.cells[COL_ORDER_NO] || '').trim().toLowerCase();
      if (no && !restoredSeen.has(no)) {
        restoredSeen.add(no);
        restoredOrderNos.push(no);
      }
    }

    if (restoredOrderNos.length === 0) {
      showToast(`No "Order No." values found in "${file.name}".`, 'error');
      return;
    }

    const incoming: ExcelSourceFile = {
      id: sanitizeCloudId(`drive-${file.id}`),
      filename: `${file.name} (Drive)`,
      records,
      isDefault: false,
    };

    const prevSources = excelSourcesRef.current;
    const onlyDefault = prevSources.length === 1 && prevSources[0].isDefault;
    const base = onlyDefault ? [] : [...prevSources];
    const removedIds: string[] = onlyDefault ? [prevSources[0].id] : [];

    const existingIdx = base.findIndex(
      (b) => b.id === incoming.id || b.filename.toLowerCase() === incoming.filename.toLowerCase()
    );
    if (existingIdx !== -1) {
      base[existingIdx] = {
        ...incoming,
        id: sanitizeCloudId(base[existingIdx].id, 'drive'),
      };
    } else {
      base.push(incoming);
    }

    const savedSource = existingIdx !== -1 ? base[existingIdx] : incoming;

    const existingPulledSet = new Set(pulledOrderNosRef.current);
    const newTokens = restoredOrderNos.filter((no) => !existingPulledSet.has(no));
    const nextPulled = [...pulledOrderNosRef.current, ...newTokens];
    const restoreTimestamp = formatScanDateTime();
    const restoredScanTimes: Record<string, string> = {};
    for (const r of records) {
      const no = (r.cells[COL_ORDER_NO] || '').trim().toLowerCase();
      const existingCellScanTime = (r.cells[COL_SCAN_TIME] || '').trim();
      if (no && (existingCellScanTime || newTokens.includes(no))) {
        restoredScanTimes[no] = existingCellScanTime || restoreTimestamp;
      }
    }
    const nextScanTimes = { ...scanTimesRef.current, ...restoredScanTimes };
    const sourceOrder = base.map((s) => s.id);
    const prevDateFilter = dateFilterRef.current;

    for (const tok of newTokens) {
      inFlightLocalPulledTokensRef.current.add(tok);
    }
    pulledOrderNosRef.current = nextPulled;
    scanTimesRef.current = nextScanTimes;
    dateFilterRef.current = 'all';

    lastSyncedSigRef.current = JSON.stringify({
      columns: columnsRef.current,
      dateFilter: 'all',
      sourceOrder,
      sheetSyncConfig: sheetSyncConfigRef.current,
    });

    setExcelSources(base);
    setDateFilter('all');
    setPulledOrderNos(nextPulled);
    setScanTimes(nextScanTimes);
    setSelectedIds(new Set());
    setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, nextPulled.length));
    void savePersistedKey('pulledOrderNos', nextPulled);
    void savePersistedKey('scanTimes', nextScanTimes);
    void savePersistedKey('dateFilter', 'all');

    pendingSourcesWriteCountRef.current += 1;
    let syncedAllToSql = true;
    try {
      for (const rId of removedIds) {
        lastMetaRef.current = await deleteExcelSourceInSql(rId);
      }
      lastMetaRef.current = await saveExcelSourceToSql(savedSource);
      if (cloudReadyRef.current) {
        if (newTokens.length > 0) {
          const res = await appendPulledOrdersToSql(
            newTokens,
            {
              pulledOrderNos: nextPulled,
              scanTimes: nextScanTimes,
              columns: columnsRef.current,
              dateFilter: 'all',
              sourceOrder,
              hasInitialized: true,
              sheetSyncConfig: sheetSyncConfigRef.current,
            },
            restoredScanTimes
          );
          lastMetaRef.current = res.meta;
        } else if (prevDateFilter !== 'all') {
          lastMetaRef.current = await saveWorkspaceStateToSql({
            pulledOrderNos: nextPulled,
            scanTimes: nextScanTimes,
            columns: columnsRef.current,
            dateFilter: 'all',
            sourceOrder,
            hasInitialized: true,
            sheetSyncConfig: sheetSyncConfigRef.current,
          });
        }
      }
    } catch (syncErr) {
      syncedAllToSql = false;
      showToast(
        syncErr instanceof Error
          ? syncErr.message
          : 'Failed to sync restored Google Drive orders to PostgreSQL.',
        'error'
      );
    } finally {
      for (const tok of newTokens) {
        inFlightLocalPulledTokensRef.current.delete(tok);
      }
      pendingSourcesWriteCountRef.current = Math.max(
        0,
        pendingSourcesWriteCountRef.current - 1
      );
    }

    if (syncedAllToSql) {
      showToast(
        `Restored ${restoredOrderNos.length.toLocaleString('en-US')} ${restoredOrderNos.length === 1 ? 'order' : 'orders'} from "${file.name}" into the table.`
      );
    }
  };

  const handleMoveSource = (index: number, direction: -1 | 1) => {
    const prev = excelSourcesRef.current;
    const target = index + direction;
    if (target < 0 || target >= prev.length) return;
    const next = [...prev];
    const [moved] = next.splice(index, 1);
    next.splice(target, 0, moved);
    setExcelSources(next);

    pendingSourcesWriteCountRef.current += 1;
    void reorderExcelSourcesInSql(next.map((s) => s.id))
      .then((meta) => {
        lastMetaRef.current = meta;
      })
      .catch(() => {
        // workspace state sync also updates sourceOrder
      })
      .finally(() => {
        pendingSourcesWriteCountRef.current = Math.max(
          0,
          pendingSourcesWriteCountRef.current - 1
        );
      });
  };

  const handleRemoveSource = (id: string) => {
    const prev = excelSourcesRef.current;
    const removed = prev.find((s) => s.id === id);
    if (!removed) return;
    setExcelSources(prev.filter((s) => s.id !== id));
    if (!removed.isDefault) {
      pendingSourcesWriteCountRef.current += 1;
      deleteExcelSourceInSql(id)
        .then((meta) => {
          lastMetaRef.current = meta;
        })
        .catch((err) => {
          showToast(err instanceof Error ? err.message : 'Database delete failed.', 'error');
        })
        .finally(() => {
          pendingSourcesWriteCountRef.current = Math.max(
            0,
            pendingSourcesWriteCountRef.current - 1
          );
        });
    }
    showToast(`Deleted "${removed.filename}".`);
  };

  const handleClearAllSources = async () => {
    const prevSources = excelSourcesRef.current;
    if (prevSources.length === 0) return;
    setExcelSources([]);
    setPriorStats(null);
    setSelectedIds(new Set());
    pendingSourcesWriteCountRef.current += 1;
    try {
      for (const src of prevSources) {
        if (!src.isDefault) {
          lastMetaRef.current = await deleteExcelSourceInSql(src.id);
        }
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Database delete failed.', 'error');
    } finally {
      pendingSourcesWriteCountRef.current = Math.max(
        0,
        pendingSourcesWriteCountRef.current - 1
      );
    }
    showToast('Deleted all imported Excel data.');
  };

  const handleResetSources = async () => {
    const prevSources = excelSourcesRef.current;
    const fresh = createInitialSources();
    inFlightLocalPulledTokensRef.current.clear();
    setExcelSources(fresh);
    pulledOrderNosRef.current = [];
    setPulledOrderNos([]);
    scanTimesRef.current = {};
    setScanTimes({});
    setOrderNoInput('');
    setSelectedIds(new Set());
    pendingSourcesWriteCountRef.current += 1;
    try {
      if (cloudReadyRef.current) {
        lastMetaRef.current = (await clearPulledOrdersInSql()).meta;
      }
      for (const oldSrc of prevSources) {
        if (!oldSrc.isDefault) {
          lastMetaRef.current = await deleteExcelSourceInSql(oldSrc.id);
        }
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Database reset failed.', 'error');
    } finally {
      pendingSourcesWriteCountRef.current = Math.max(
        0,
        pendingSourcesWriteCountRef.current - 1
      );
    }
    showToast('Reset Excel sources to default sample.');
  };

  const handleSaveOrder = (cells: string[], existingId?: string) => {
    if (existingId && existingId.startsWith('gsheet-')) {
      setSheetOrders((prev) =>
        prev.map((r) => (r.id === existingId ? { ...r, cells } : r))
      );
      showToast(`Updated Order #${cells[COL_ORDER_NO]} in view.`);
      return;
    }

    const currentSources = excelSourcesRef.current;
    const resolvedExistingId =
      existingId && !existingId.startsWith('missing-') ? existingId : undefined;
    if (resolvedExistingId) {
      let touchedSource: ExcelSourceFile | null = null;
      let wasDefault = false;

      const nextSources = currentSources.map((src) => {
        const recIndex = src.records.findIndex((r) => r.id === resolvedExistingId);
        if (recIndex === -1) return src;
        const nextRecords = [...src.records];
        nextRecords[recIndex] = { ...nextRecords[recIndex], cells };
        wasDefault = Boolean(src.isDefault);
        const updated = { ...src, isDefault: false, records: nextRecords };
        touchedSource = updated;
        return updated;
      });

      setExcelSources(nextSources);
      if (touchedSource) {
        const srcToSync: ExcelSourceFile = touchedSource;
        pendingSourcesWriteCountRef.current += 1;
        const op = wasDefault
          ? saveExcelSourceToSql(srcToSync)
          : updateSourceRowsInSql(srcToSync.id, [{ recordKey: resolvedExistingId, cells }]);
        op.then((meta) => {
          lastMetaRef.current = meta;
        })
          .catch((err) => {
            showToast(err instanceof Error ? err.message : 'Database save failed.', 'error');
          })
          .finally(() => {
            pendingSourcesWriteCountRef.current = Math.max(
              0,
              pendingSourcesWriteCountRef.current - 1
            );
          });
      }
      showToast(`Updated Order #${cells[COL_ORDER_NO]}.`);
    } else {
      const entryScanTime = (cells[COL_SCAN_TIME] || '').trim() || formatScanDateTime();
      const cellsWithScanTime = [...cells];
      while (cellsWithScanTime.length < EXCEL_HEADERS.length) {
        cellsWithScanTime.push('');
      }
      cellsWithScanTime[COL_SCAN_TIME] = entryScanTime;

      const newRecord: OrderRecord = {
        id: `new-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        cells: cellsWithScanTime,
      };
      let nextSources: ExcelSourceFile[];
      let wasDefault = false;
      let isBrandNewSource = false;
      if (currentSources.length === 0) {
        isBrandNewSource = true;
        nextSources = [
          {
            id: sanitizeCloudId(`manual-${Date.now()}`),
            filename: 'Manual Orders',
            records: [newRecord],
            isDefault: false,
          },
        ];
      } else {
        nextSources = [...currentSources];
        wasDefault = Boolean(nextSources[0].isDefault);
        nextSources[0] = {
          ...nextSources[0],
          isDefault: false,
          records: [newRecord, ...nextSources[0].records],
        };
      }
      setExcelSources(nextSources);
      if (nextSources.length > 0) {
        const targetSrc = nextSources[0];
        pendingSourcesWriteCountRef.current += 1;
        const syncPromise =
          wasDefault || isBrandNewSource
            ? saveExcelSourceToSql(targetSrc)
            : prependOrderRowInSql(targetSrc.id, newRecord);
        syncPromise
          .then((meta) => {
            lastMetaRef.current = meta;
          })
          .catch((err) => {
            showToast(err instanceof Error ? err.message : 'Database save failed.', 'error');
          })
          .finally(() => {
            pendingSourcesWriteCountRef.current = Math.max(
              0,
              pendingSourcesWriteCountRef.current - 1
            );
          });
      }
      const createdNo = (cellsWithScanTime[COL_ORDER_NO] || '').trim().toLowerCase();
      if (createdNo && !pulledOrderNosRef.current.includes(createdNo)) {
        const nextPulled = [...pulledOrderNosRef.current, createdNo];
        const addedScanTimes = { [createdNo]: entryScanTime };
        const nextScanTimes = { ...scanTimesRef.current, ...addedScanTimes };
        pulledOrderNosRef.current = nextPulled;
        scanTimesRef.current = nextScanTimes;
        inFlightLocalPulledTokensRef.current.add(createdNo);
        const sourceOrder = nextSources.map((s) => s.id);
        setPulledOrderNos(nextPulled);
        setScanTimes(nextScanTimes);
        setRenderedCount((prev) => Math.max(prev, BATCH_SIZE, nextPulled.length));
        void savePersistedKey('pulledOrderNos', nextPulled);
        void savePersistedKey('scanTimes', nextScanTimes);
        if (sheetSyncConfigRef.current?.enabled) {
          enqueueSheetAppend([newRecord], sheetSyncConfigRef.current);
        }
        if (cloudReadyRef.current) {
          void appendPulledOrdersToSql(
            [createdNo],
            {
              pulledOrderNos: nextPulled,
              scanTimes: nextScanTimes,
              columns: columnsRef.current,
              dateFilter: dateFilterRef.current,
              sourceOrder,
              hasInitialized: true,
              sheetSyncConfig: sheetSyncConfigRef.current,
            },
            addedScanTimes
          )
            .then((res) => {
              lastMetaRef.current = res.meta;
              pulledOrderNosRef.current = res.pulledOrderNos;
              scanTimesRef.current = res.scanTimes;
              setPulledOrderNos(res.pulledOrderNos);
              setScanTimes(res.scanTimes);
            })
            .finally(() => {
              inFlightLocalPulledTokensRef.current.delete(createdNo);
            });
        } else {
          inFlightLocalPulledTokensRef.current.delete(createdNo);
        }
      }
      showToast(`Created Order #${cellsWithScanTime[COL_ORDER_NO]}.`);
    }
  };

  const handleDeleteOrder = (id: string) => {
    if (id.startsWith('gsheet-')) {
      const targetRecord =
        sheetOrdersRef.current.find((r) => r.id === id) ??
        filteredOrders.find((r) => r.id === id) ??
        (orderModalState.record?.id === id ? orderModalState.record : null);
      if (targetRecord) {
        setSheetDeleteError(null);
        setPendingSheetDelete({ records: [targetRecord] });
      } else {
        showToast('Google Sheet row was not found.', 'error');
      }
      return;
    }

    if (id.startsWith('missing-')) {
      const targetOrderNo = id.slice('missing-'.length).trim().toLowerCase();
      inFlightLocalPulledTokensRef.current.delete(targetOrderNo);
      const nextPulled = pulledOrderNosRef.current.filter((no) => no !== targetOrderNo);
      pulledOrderNosRef.current = nextPulled;
      setPulledOrderNos(nextPulled);
      const nextScanTimes = { ...scanTimesRef.current };
      delete nextScanTimes[targetOrderNo];
      scanTimesRef.current = nextScanTimes;
      setScanTimes(nextScanTimes);
      setSelectedIds((prev) => {
        const next = new Set(prev);
        next.delete(id);
        return next;
      });
      if (cloudReadyRef.current && targetOrderNo) {
        pendingWorkspaceWriteCountRef.current += 1;
        void removePulledOrdersInSql([targetOrderNo])
          .then((res) => {
            lastMetaRef.current = res.meta;
          })
          .finally(() => {
            pendingWorkspaceWriteCountRef.current = Math.max(
              0,
              pendingWorkspaceWriteCountRef.current - 1
            );
          });
      }
      showToast('Order deleted.');
      return;
    }

    const currentSources = excelSourcesRef.current;
    let touchedSource: ExcelSourceFile | null = null;
    let wasDefault = false;

    const nextSources = currentSources.map((src) => {
      const idx = src.records.findIndex((r) => r.id === id);
      if (idx === -1) return src;
      wasDefault = Boolean(src.isDefault);
      const updated = {
        ...src,
        isDefault: false,
        records: src.records.filter((r) => r.id !== id),
      };
      touchedSource = updated;
      return updated;
    });
    setExcelSources(nextSources);
    if (touchedSource) {
      const srcToSync: ExcelSourceFile = touchedSource;
      pendingSourcesWriteCountRef.current += 1;
      const op = wasDefault
        ? saveExcelSourceToSql(srcToSync)
        : deleteOrderRowInSql(srcToSync.id, id);
      op.then((meta) => {
        lastMetaRef.current = meta;
      })
        .catch((err) => {
          showToast(err instanceof Error ? err.message : 'Database delete failed.', 'error');
        })
        .finally(() => {
          pendingSourcesWriteCountRef.current = Math.max(
            0,
            pendingSourcesWriteCountRef.current - 1
          );
        });
    }
    setSelectedIds((prev) => {
      const next = new Set(prev);
      next.delete(id);
      return next;
    });
    showToast('Order deleted.');
  };

  const handleClearFilters = () => {
    fastStreakRef.current = 0;
    prevInputLenRef.current = 0;
    inFlightLocalPulledTokensRef.current.clear();
    setOrderNoInput('');
    setSearchInput('');
    setSearchQuery('');
    pulledOrderNosRef.current = [];
    setPulledOrderNos([]);
    scanTimesRef.current = {};
    setScanTimes({});
    setSelectedIds(new Set());
    setDateFilter('all');
    setSortState({ columnId: null, direction: null });
    setRenderedCount(BATCH_SIZE);
    setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));
    if (cloudReadyRef.current) {
      pendingWorkspaceWriteCountRef.current += 1;
      void clearPulledOrdersInSql()
        .then((res) => {
          lastMetaRef.current = res.meta;
        })
        .finally(() => {
          pendingWorkspaceWriteCountRef.current = Math.max(
            0,
            pendingWorkspaceWriteCountRef.current - 1
          );
        });
    }
  };

  const handleClearTableOrdersOnly = () => {
    fastStreakRef.current = 0;
    prevInputLenRef.current = 0;
    inFlightLocalPulledTokensRef.current.clear();
    setOrderNoInput('');
    setSearchInput('');
    setSearchQuery('');
    pulledOrderNosRef.current = [];
    setPulledOrderNos([]);
    scanTimesRef.current = {};
    setScanTimes({});
    setSelectedIds(new Set());
    setDateFilter('all');
    setSortState({ columnId: null, direction: null });
    setRenderedCount(BATCH_SIZE);
    setIsDeleteDataModalOpen(false);
    setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));
    if (cloudReadyRef.current) {
      pendingWorkspaceWriteCountRef.current += 1;
      void clearPulledOrdersInSql()
        .then((res) => {
          lastMetaRef.current = res.meta;
        })
        .catch((err) => {
          showToast(err instanceof Error ? err.message : 'Failed to clear table orders.', 'error');
        })
        .finally(() => {
          pendingWorkspaceWriteCountRef.current = Math.max(
            0,
            pendingWorkspaceWriteCountRef.current - 1
          );
        });
    }
    showToast('Cleared table orders. Imported Excel files are still kept.');
  };

  const handleDeleteAllData = async () => {
    fastStreakRef.current = 0;
    prevInputLenRef.current = 0;
    inFlightLocalPulledTokensRef.current.clear();
    pendingWorkspaceWriteCountRef.current = 0;
    setOrderNoInput('');
    setSearchInput('');
    setSearchQuery('');
    pulledOrderNosRef.current = [];
    setPulledOrderNos([]);
    scanTimesRef.current = {};
    setScanTimes({});
    setSelectedIds(new Set());
    setDateFilter('all');
    setSortState({ columnId: null, direction: null });
    setRenderedCount(BATCH_SIZE);
    setExcelSources([]);
    setPriorStats(null);
    recentScansRef.current = [];
    setRecentScans([]);
    sheetSyncConfigRef.current = null;
    setSheetSyncConfig(null);
    setSheetOrders([]);
    setSheetNeedsAuth(false);
    pendingSheetBatchRef.current = [];
    unsyncedSheetRecordsRef.current = [];
    if (pendingSheetBatchTimerRef.current !== null) {
      window.clearTimeout(pendingSheetBatchTimerRef.current);
      pendingSheetBatchTimerRef.current = null;
    }
    if (pendingSheetRetryTimerRef.current !== null) {
      window.clearTimeout(pendingSheetRetryTimerRef.current);
      pendingSheetRetryTimerRef.current = null;
    }
    setViewMode('table');
    setIsDeleteDataModalOpen(false);
    setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));
    void clearPersistedState();

    lastSyncedSigRef.current = JSON.stringify({
      columns,
      dateFilter: 'all',
      sourceOrder: [],
      sheetSyncConfig: null,
    });
    pendingSourcesWriteCountRef.current += 1;
    try {
      lastMetaRef.current = await resetWorkspaceInSql(columns);
    } catch (err) {
      showToast(
        err instanceof Error ? err.message : 'Failed to delete database data.',
        'error'
      );
    } finally {
      pendingSourcesWriteCountRef.current = Math.max(
        0,
        pendingSourcesWriteCountRef.current - 1
      );
    }
    showToast('Deleted all saved orders and imported Excel data.');
  };

  const handleEnsureDriveToken = useCallback(
    async (forceAccountSelect = false): Promise<string | null> => {
      if (!forceAccountSelect) {
        const existingToken = getDriveAccessToken();
        if (existingToken) {
          setSheetNeedsAuth(false);
          flushUnsyncedSheetRecords();
          return existingToken;
        }
      }

      setIsSigningIn(true);
      if (!authUser) {
        preAuthDataRef.current = {
          excelSources: excelSourcesRef.current,
          pulledOrderNos: pulledOrderNosRef.current,
          scanTimes: scanTimesRef.current,
          columns: columnsRef.current,
          dateFilter: dateFilterRef.current,
          selectedIds: Array.from(selectedIds),
        };
      }
      try {
        const result = await signInWithGoogleDrive({ forceAccountSelect });
        if (result.accessToken) {
          setSheetNeedsAuth(false);
          flushUnsyncedSheetRecords();
        }
        return result.accessToken;
      } catch (err) {
        preAuthDataRef.current = null;
        throw err;
      } finally {
        setIsSigningIn(false);
      }
    },
    [authUser, selectedIds, flushUnsyncedSheetRecords]
  );
  handleEnsureDriveTokenRef.current = handleEnsureDriveToken;

  const executeConfirmedSheetDelete = useCallback(async () => {
    if (!pendingSheetDelete || pendingSheetDelete.records.length === 0) return;
    const cfg = sheetSyncConfigRef.current;
    if (!cfg?.spreadsheetId || !cfg.sheetName) {
      setSheetDeleteError('No Google Sheet is configured.');
      return;
    }

    setIsDeletingFromSheet(true);
    setSheetDeleteError(null);
    try {
      let token = getDriveAccessToken();
      if (!token && authUser?.email) {
        token = await trySilentDriveReconnect();
      }
      if (!token) {
        token = await handleEnsureDriveToken(false);
      }
      if (!token) {
        setSheetDeleteError('Google sign-in is required to delete rows from Google Sheet.');
        return;
      }

      await sheetSyncQueueRef.current.catch(() => {});

      const targets = pendingSheetDelete.records;
      let res: { deletedCount: number };
      try {
        res = await deleteOrdersFromGoogleSheet(token, {
          spreadsheetId: cfg.spreadsheetId,
          sheetName: cfg.sheetName,
          targetRecords: targets,
        });
      } catch (err) {
        if (err instanceof DriveAuthError) {
          clearDriveAccessToken();
          const refreshed = await handleEnsureDriveToken(false);
          if (!refreshed) {
            setSheetNeedsAuth(true);
            setSheetDeleteError('Google Sheet permission expired. Please sign in again.');
            return;
          }
          res = await deleteOrdersFromGoogleSheet(refreshed, {
            spreadsheetId: cfg.spreadsheetId,
            sheetName: cfg.sheetName,
            targetRecords: targets,
          });
        } else {
          throw err;
        }
      }

      const targetIdSet = new Set(targets.map((r) => r.id));
      setSheetOrders((prev) => prev.filter((r) => !targetIdSet.has(r.id)));
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const id of targetIdSet) next.delete(id);
        for (const id of pendingSheetDelete.localFallbackIds ?? []) next.delete(id);
        return next;
      });

      await loadOrdersFromConfiguredSheet({ silent: true, force: true });

      setPendingSheetDelete(null);
      setOrderNoFocusSignal((prev) => ({ seq: prev.seq + 1, selectText: false }));
      showToast(
        res.deletedCount > 0
          ? `Deleted ${res.deletedCount} ${res.deletedCount === 1 ? 'order' : 'orders'} from Google Sheet.`
          : 'Row was not found in Google Sheet — refreshed list.'
      );
    } catch (err) {
      setSheetDeleteError(
        err instanceof Error ? err.message : 'Failed to delete row(s) from Google Sheet.'
      );
    } finally {
      setIsDeletingFromSheet(false);
    }
  }, [
    pendingSheetDelete,
    authUser?.email,
    handleEnsureDriveToken,
    loadOrdersFromConfiguredSheet,
    showToast,
  ]);

  const handleOpenDriveModal = useCallback(() => {
    setIsDriveModalOpen(true);
    if (!getDriveAccessToken() && authUser?.email) {
      setIsAutoConnectingDrive(true);
      void trySilentDriveReconnect().finally(() => {
        setIsAutoConnectingDrive(false);
      });
    }
  }, [authUser]);

  const handleOpenSheetSyncModal = useCallback(() => {
    setIsSheetSyncModalOpen(true);
    if (!getDriveAccessToken() && authUser?.email) {
      setIsAutoConnectingDrive(true);
      void trySilentDriveReconnect().finally(() => {
        setIsAutoConnectingDrive(false);
      });
    }
  }, [authUser]);

  const handleGoogleSignIn = async () => {
    setIsSigningIn(true);
    preAuthDataRef.current = {
      excelSources: excelSourcesRef.current,
      pulledOrderNos,
      scanTimes,
      columns,
      dateFilter,
      selectedIds: Array.from(selectedIds),
    };
    try {
      const result = await signInWithGoogleDrive();
      if (result.accessToken) {
        setSheetNeedsAuth(false);
        flushUnsyncedSheetRecords();
      }
      showToast(
        `Signed in as ${result.user.email || 'Google account'}. Data & Google Drive connected.`
      );
    } catch (err) {
      preAuthDataRef.current = null;
      const message = err instanceof Error ? err.message : 'Sign in cancelled.';
      if (!message.includes('popup-closed-by-user')) {
        showToast(message, 'error');
      }
    } finally {
      setIsSigningIn(false);
    }
  };

  const handleSignOut = async () => {
    preAuthDataRef.current = null;
    try {
      await signOutGoogle();
      showToast('Signed out. Using shared public workspace.');
    } catch (err) {
      showToast(
        err instanceof Error ? err.message : 'Failed to sign out.',
        'error'
      );
    }
  };

  const handleSelectRecentScan = useCallback(
    (entry: ScanLogEntry) => {
      const key = entry.orderNo.trim().toLowerCase();
      const hit = lookupOrderInIndex(key, orderLookupIndexRef.current, 'all');
      if (hit) {
        setOrderModalState({ isOpen: true, mode: 'edit', record: hit.record });
        return;
      }
      const sheetHit = sheetOrdersRef.current.find(
        (r) => (r.cells[COL_ORDER_NO] || '').trim().toLowerCase() === key
      );
      if (sheetHit) {
        setOrderModalState({ isOpen: true, mode: 'edit', record: sheetHit });
        return;
      }
      showToast(
        `Order "${entry.orderNo}" has no matching record in loaded Excel files or Google Sheet.`,
        'error'
      );
    },
    [showToast]
  );

  const handleClearRecentScans = useCallback(() => {
    recentScansRef.current = [];
    setRecentScans([]);
    void savePersistedKey('recentScans', []);
  }, []);

  const hasOrderNoInput = orderNoInput.trim() !== '';
  const hasSavedData =
    pulledOrderNos.length > 0 || excelSources.length > 0 || hasOrderNoInput;
  const sourceSummaries = useMemo(
    () =>
      excelSources.map((s) => ({
        filename: s.filename,
        count: s.records.length,
      })),
    [excelSources]
  );

  if (!authReady || !cloudReady) {
    return (
      <main className="min-h-screen w-full flex items-center justify-center p-4 bg-background">
        <div className="bg-surface border border-line border-t-2 border-t-accent rounded-lg px-6 py-5 shadow-sm flex items-center gap-3">
          <span className="material-symbols-outlined text-xl text-primary animate-spin" aria-hidden="true">
            progress_activity
          </span>
          <span className="font-body text-body-md text-ink">
            Loading synced orders...
          </span>
        </div>
      </main>
    );
  }

  return (
    <main className="min-h-screen md:h-dvh md:overflow-hidden w-full p-3 md:p-4 flex flex-col gap-3">
      {/* Header List Toolbar */}
      <ListToolbar
        totalFilteredCount={filteredOrders.length}
        selectedCount={selectedIds.size}
        allSelected={allFilteredSelected}
        onToggleSelectAll={handleToggleSelectAll}
        dateFilter={dateFilter}
        availableDates={availableDates}
        onDateFilterChange={handleDateFilterChange}
        orderNoInput={orderNoInput}
        onOrderNoInputChange={handleOrderNoInputChange}
        onPullOrderNo={handlePullOrderNo}
        orderNoFocusSignal={orderNoFocusSignal}
        onDeleteOrderAction={handleDeleteOrderAction}
        hasSavedData={hasSavedData}
        onOpenDeleteDataModal={() => setIsDeleteDataModalOpen(true)}
        onOpenColumnsModal={() => setIsColumnsModalOpen(true)}
        onOpenExportModal={() => setIsExportModalOpen(true)}
        onOpenDriveModal={handleOpenDriveModal}
        onOpenSheetSyncModal={handleOpenSheetSyncModal}
        isSheetAutoSaveEnabled={Boolean(sheetSyncConfig?.enabled)}
        onImportFiles={handleImportFiles}
        excelSources={excelSources}
        onMoveSource={handleMoveSource}
        onRemoveSource={handleRemoveSource}
        onClearAllSources={handleClearAllSources}
        onResetSources={handleResetSources}
        onBulkSelectAllFiltered={() =>
          setSelectedIds(new Set(filteredOrders.map((r) => r.id)))
        }
        onBulkClearSelection={() => setSelectedIds(new Set())}
        onBulkMarkPrinted={handleBulkMarkPrinted}
        onBulkMarkCheckout={handleBulkMarkCheckout}
        onBulkDeleteSelected={handleBulkDeleteSelected}
        userEmail={authUser?.email ?? null}
        isSigningIn={isSigningIn}
        onSignIn={handleGoogleSignIn}
        onSignOut={handleSignOut}
        soundEnabled={soundEnabled}
        onToggleSound={handleToggleSound}
      />

      {/* 1. Stat Tiles */}
      <StatTiles
        stats={stats}
        priorStats={priorStats}
        searchQuery={searchInput}
        onSearchQueryChange={(q) => {
          setSearchInput(q);
          if (searchQuery !== '') {
            setSearchQuery('');
            setRenderedCount(BATCH_SIZE);
          }
        }}
        onSearchSubmit={handleSearchSubmit}
        onClearSearch={() => {
          setSearchInput('');
          setSearchQuery('');
          setRenderedCount(BATCH_SIZE);
        }}
        viewMode={viewMode}
        onViewModeChange={(mode) => {
          setViewMode(mode);
          setSelectedIds(new Set());
          setRenderedCount(BATCH_SIZE);
          if (
            mode === 'sheet' &&
            sheetSyncConfig?.enabled &&
            searchQuery.trim() &&
            (!hasLoadedSheetOrdersRef.current ||
              Date.now() - sheetLastFetchedAtRef.current > 15_000)
          ) {
            void loadOrdersFromConfiguredSheet({ silent: false });
          }
        }}
        tableCount={pulledOrderNos.length}
        sheetCount={hasLoadedSheetOrders ? sheetOrders.length : undefined}
        isSheetConfigured={Boolean(sheetSyncConfig?.enabled && sheetSyncConfig?.spreadsheetId)}
        isLoadingSheetOrders={isLoadingSheetOrders}
        onRefreshSheetOrders={() =>
          void loadOrdersFromConfiguredSheet({ silent: false, force: true })
        }
        onNewOrder={() =>
          setOrderModalState({ isOpen: true, mode: 'create', record: null })
        }
      />

      {/* 2. Data Table & Secondary Recent Scans Panel */}
      <div className="flex-1 min-h-0 flex flex-col lg:flex-row gap-3">
        <OrderDataTable
          orders={filteredOrders}
          renderedCount={renderedCount}
          onLoadMore={() =>
            setRenderedCount((prev) =>
              Math.min(filteredOrders.length, prev + BATCH_SIZE)
            )
          }
          visibleColumns={visibleColumns}
          selectedIds={selectedIds}
          onToggleRowSelection={handleToggleRowSelection}
          onInspectOrder={(record) =>
            setOrderModalState({ isOpen: true, mode: 'edit', record })
          }
          sortState={sortState}
          onToggleSort={handleToggleSort}
          onClearFilters={handleClearFilters}
          hasOrderNoInput={hasOrderNoInput}
          orderNoInput={orderNoInput}
          searchQuery={searchQuery}
          onClearSearch={() => {
            setSearchInput('');
            setSearchQuery('');
            setRenderedCount(BATCH_SIZE);
          }}
          sourceSummaries={sourceSummaries}
          isImporting={isImporting}
          viewMode={viewMode}
          sheetMatchCount={sheetMatchCount}
          sheetTotalCount={sheetOrders.length}
          hasLoadedSheetOrders={hasLoadedSheetOrders}
          onSwitchToSheetView={() => {
            setViewMode('sheet');
            setSelectedIds(new Set());
            setRenderedCount(BATCH_SIZE);
          }}
          isSheetConfigured={Boolean(sheetSyncConfig?.enabled && sheetSyncConfig?.spreadsheetId)}
          sheetNeedsAuth={sheetNeedsAuth}
          isLoadingSheetOrders={isLoadingSheetOrders}
          sheetTitle={sheetSyncConfig?.spreadsheetTitle}
          onOpenSheetSetup={handleOpenSheetSyncModal}
          onConnectSheetAuth={() => {
            void handleEnsureDriveToken(false).then((tok) => {
              if (tok) {
                void loadOrdersFromConfiguredSheet({ silent: false, force: true });
              }
            });
          }}
        />

        <RecentScansPanel
          entries={recentScans}
          onSelectEntry={handleSelectRecentScan}
          onClearLog={handleClearRecentScans}
        />
      </div>

      {/* Modals */}
      <ColumnCustomizationModal
        isOpen={isColumnsModalOpen}
        columns={columns}
        defaultColumns={defaultColumns}
        onClose={() => setIsColumnsModalOpen(false)}
        onApply={(updated) => {
          setColumns(updated);
          setIsColumnsModalOpen(false);
          const visibleCount = updated.filter((c) => c.visible).length;
          showToast(`Updated layout: ${visibleCount} of ${updated.length} columns visible.`);
        }}
      />

      <ExportDataModal
        isOpen={isExportModalOpen}
        allOrders={allSourceOrders}
        filteredOrders={filteredOrders}
        selectedOrders={selectedOrdersList}
        columns={columns}
        onClose={() => setIsExportModalOpen(false)}
        onExportComplete={(filename, rowCount) => {
          showToast(
            `Exported ${rowCount.toLocaleString('en-US')} orders to ${filename}.`
          );
        }}
        onEnsureDriveToken={handleEnsureDriveToken}
        onDriveExportComplete={(result, rowCount) => {
          showToast(
            `Exported ${rowCount.toLocaleString('en-US')} orders to Google Drive (${result.name}).`
          );
        }}
        onTelegramExportComplete={(message) => {
          showToast(message);
        }}
      />

      <GoogleDriveModal
        isOpen={isDriveModalOpen}
        userEmail={authUser?.email ?? null}
        isAutoConnecting={isAutoConnectingDrive}
        onClose={() => setIsDriveModalOpen(false)}
        onConnectDrive={handleEnsureDriveToken}
        onImportDriveRows={handleImportDriveRows}
      />

      <GoogleSheetSyncModal
        isOpen={isSheetSyncModalOpen}
        userEmail={authUser?.email ?? null}
        isAutoConnecting={isAutoConnectingDrive}
        config={sheetSyncConfig}
        syncedCount={sheetSyncedCount}
        sheetOrdersCount={hasLoadedSheetOrders ? sheetOrders.length : undefined}
        isLoadingSheetOrders={isLoadingSheetOrders}
        onRefreshSheetOrders={() =>
          void loadOrdersFromConfiguredSheet({ silent: false, force: true })
        }
        currentTableOrders={pulledTableOrders}
        visibleColumns={visibleColumns}
        allColumns={columns}
        onClose={() => setIsSheetSyncModalOpen(false)}
        onConnectGoogle={handleEnsureDriveToken}
        onSaveConfig={(nextConfig) => {
          sheetSyncConfigRef.current = nextConfig;
          setSheetSyncConfig(nextConfig);
          void savePersistedKey('sheetSyncConfig', nextConfig);
          showToast(
            `Google Sheet Auto-Save ON → "${nextConfig.spreadsheetTitle}" (${nextConfig.sheetName}).`
          );
          flushUnsyncedSheetRecords();
        }}
        onDisableAutoSave={() => {
          const disabledConfig = sheetSyncConfig
            ? { ...sheetSyncConfig, enabled: false }
            : null;
          sheetSyncConfigRef.current = disabledConfig;
          setSheetSyncConfig(disabledConfig);
          setSheetOrders([]);
          setHasLoadedSheetOrders(false);
          hasLoadedSheetOrdersRef.current = false;
          setSheetNeedsAuth(false);
          pendingSheetBatchRef.current = [];
          unsyncedSheetRecordsRef.current = [];
          if (pendingSheetBatchTimerRef.current !== null) {
            window.clearTimeout(pendingSheetBatchTimerRef.current);
            pendingSheetBatchTimerRef.current = null;
          }
          void savePersistedKey('sheetSyncConfig', disabledConfig ?? undefined);
          showToast('Google Sheet Auto-Save turned off.');
        }}
        onManualSyncComplete={(appendedCount, skippedDuplicates) => {
          if (appendedCount > 0) {
            setSheetSyncedCount((prev) => prev + appendedCount);
          }
          showToast(
            skippedDuplicates > 0
              ? `Saved ${appendedCount} order(s) to Google Sheet (${skippedDuplicates} already existed).`
              : `Saved ${appendedCount} order(s) to Google Sheet.`
          );
        }}
      />

      <OrderFormModal
        isOpen={orderModalState.isOpen}
        mode={orderModalState.mode}
        initialRecord={orderModalState.record}
        nextOrderNo={nextOrderNo}
        onClose={() =>
          setOrderModalState({ isOpen: false, mode: 'create', record: null })
        }
        onSave={handleSaveOrder}
        onDelete={handleDeleteOrder}
      />

      <DeleteSheetPinModal
        isOpen={Boolean(pendingSheetDelete)}
        targetRecords={pendingSheetDelete?.records ?? []}
        sheetTitle={sheetSyncConfig?.spreadsheetTitle}
        sheetName={sheetSyncConfig?.sheetName}
        isDeleting={isDeletingFromSheet}
        errorMessage={sheetDeleteError}
        onClose={() => {
          if (!isDeletingFromSheet) {
            setPendingSheetDelete(null);
            setSheetDeleteError(null);
          }
        }}
        onConfirmDelete={executeConfirmedSheetDelete}
      />

      {isDeleteDataModalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="delete-data-modal-title"
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-ink/45 backdrop-blur-[1px]"
          onClick={() => setIsDeleteDataModalOpen(false)}
        >
          <div
            className="w-full max-w-md bg-surface border border-line rounded-lg shadow-xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-5 py-4 border-b border-line flex items-center justify-between gap-3">
              <div className="flex items-center gap-2">
                <span
                  className="material-symbols-outlined text-xl text-danger"
                  aria-hidden="true"
                >
                  delete_forever
                </span>
                <h2
                  id="delete-data-modal-title"
                  className="font-heading text-heading-sm text-ink"
                >
                  Delete Saved Data
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setIsDeleteDataModalOpen(false)}
                aria-label="Close modal"
                className="p-1 rounded text-ink-2 hover:bg-surface-2 hover:text-ink"
              >
                <span className="material-symbols-outlined text-lg" aria-hidden="true">
                  close
                </span>
              </button>
            </div>

            <div className="px-5 py-4 flex flex-col gap-3">
              <p className="font-body text-body-sm text-ink-2">
                All scanned orders and imported Excel files are automatically saved and
                synced across browsers until you delete them here.
              </p>

              <div className="rounded-md bg-surface-2 border border-line px-3 py-2.5 font-mono text-mono-sm text-ink flex items-center justify-between">
                <span>Table orders: {pulledOrderNos.length}</span>
                <span>Excel files: {excelSources.length}</span>
              </div>

              <div className="flex flex-col gap-2 pt-1">
                <button
                  type="button"
                  disabled={pulledOrderNos.length === 0 && !hasOrderNoInput}
                  onClick={handleClearTableOrdersOnly}
                  className="w-full px-3.5 py-2 rounded bg-surface border border-line text-left hover:bg-surface-2 disabled:opacity-40 disabled:cursor-not-allowed flex items-center justify-between gap-2"
                >
                  <div>
                    <div className="font-label text-label-md text-ink">
                      Clear Table Orders Only
                    </div>
                    <div className="font-body text-xs text-ink-2">
                      Keep imported Excel files for scanning new orders
                    </div>
                  </div>
                  <span className="material-symbols-outlined text-lg text-ink-2" aria-hidden="true">
                    cleaning_services
                  </span>
                </button>

                <button
                  type="button"
                  onClick={handleDeleteAllData}
                  className="w-full px-3.5 py-2 rounded bg-danger-soft border border-danger/35 text-left hover:bg-danger hover:text-on-danger group flex items-center justify-between gap-2 transition-colors duration-state-change"
                >
                  <div>
                    <div className="font-label text-label-md text-danger group-hover:text-on-danger">
                      Delete All Saved Data
                    </div>
                    <div className="font-body text-xs text-ink-2 group-hover:text-on-danger/85">
                      Remove all table orders and imported Excel files
                    </div>
                  </div>
                  <span className="material-symbols-outlined text-lg text-danger group-hover:text-on-danger" aria-hidden="true">
                    delete_forever
                  </span>
                </button>
              </div>
            </div>

            <div className="px-5 py-3 bg-surface-2 border-t border-line flex justify-end">
              <button
                type="button"
                onClick={() => setIsDeleteDataModalOpen(false)}
                className="px-3.5 py-1.5 rounded bg-surface border border-line font-label text-label-md text-ink hover:bg-surface-2"
              >
                Cancel
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Notification Toast */}
      {toastMessage && (
        <div
          role="status"
          aria-live="polite"
          className={`fixed bottom-6 right-6 z-50 flex items-center gap-3 px-4 py-2.5 rounded-md border shadow-lg ${
            toastMessage.tone === 'error'
              ? 'bg-danger-soft border-danger/40 text-ink'
              : 'bg-secondary border-accent/70 text-on-secondary'
          }`}
        >
          <span className="font-body text-body-sm">{toastMessage.text}</span>
          {toastMessage.action && (
            <button
              type="button"
              onClick={() => {
                const fn = toastMessage.action?.onClick;
                setToastMessage(null);
                fn?.();
              }}
              className="px-2.5 py-1 rounded bg-accent text-on-accent font-label text-xs font-semibold hover:bg-accent-hover whitespace-nowrap shrink-0"
            >
              {toastMessage.action.label}
            </button>
          )}
          <button
            type="button"
            onClick={() => setToastMessage(null)}
            aria-label="Dismiss notification"
            className="opacity-75 hover:opacity-100"
          >
            <span className="material-symbols-outlined text-base" aria-hidden="true">
              close
            </span>
          </button>
        </div>
      )}
    </main>
  );
}
