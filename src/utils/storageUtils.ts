import {
  ColumnConfig,
  ExcelSourceFile,
  SavedScanRecord,
  ScanLogEntry,
  SheetSyncConfig,
} from '@/src/types/orders';

const DB_NAME = 'excel-order-dashboard-db';
const DB_VERSION = 1;
const STORE_NAME = 'app_state';

export interface PersistedDashboardState {
  excelSources?: ExcelSourceFile[];
  pulledOrderNos?: string[];
  scanTimes?: Record<string, string>;
  columns?: ColumnConfig[];
  dateFilter?: string;
  selectedIds?: string[];
  sheetSyncConfig?: SheetSyncConfig;
  recentScans?: ScanLogEntry[];
  savedScans?: SavedScanRecord[];
}

export type PersistedKey = keyof PersistedDashboardState;

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof window === 'undefined' || !('indexedDB' in window)) {
      reject(new Error('IndexedDB not available'));
      return;
    }
    const request = window.indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('Failed to open IndexedDB'));
  });
}

export async function loadPersistedState(): Promise<PersistedDashboardState> {
  try {
    const db = await openDatabase();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const keys: PersistedKey[] = [
        'excelSources',
        'pulledOrderNos',
        'scanTimes',
        'columns',
        'dateFilter',
        'selectedIds',
        'sheetSyncConfig',
        'recentScans',
        'savedScans',
      ];
      const result: PersistedDashboardState = {};

      for (const key of keys) {
        const req = store.get(key);
        req.onsuccess = () => {
          if (req.result !== undefined) {
            (result as Record<string, unknown>)[key] = req.result;
          }
        };
      }

      tx.oncomplete = () => {
        db.close();
        resolve(result);
      };
      tx.onerror = () => {
        db.close();
        reject(tx.error ?? new Error('Failed to read IndexedDB'));
      };
    });
  } catch {
    return {};
  }
}

export async function savePersistedKey<K extends PersistedKey>(
  key: K,
  value: PersistedDashboardState[K]
): Promise<void> {
  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.put(value, key);
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        reject(tx.error ?? new Error('Failed to save IndexedDB key'));
      };
    });
  } catch {
    // Ignore storage quota or private browsing restrictions
  }
}

export async function clearPersistedState(): Promise<void> {
  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.clear();
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        reject(tx.error ?? new Error('Failed to clear IndexedDB'));
      };
    });
  } catch {
    // Ignore storage errors
  }
}
