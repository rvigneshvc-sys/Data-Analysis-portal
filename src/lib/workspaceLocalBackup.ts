import type {
  MailSchedule,
  SavedDatasetView,
  SemanticModel,
  WorkspaceSyncState,
} from '../types/analytics';

export interface LocalWorkspaceBackup {
  savedAt: string;
  revision: number;
  columns: string[];
  rowTuples: unknown[][];
  isCustomDatasetActive: boolean;
  activeDatasetLabel: string;
  activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  modelSourceColumnsMap: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
  semanticModels: SemanticModel[];
  savedViews: SavedDatasetView[];
  mailSchedules: MailSchedule[];
  config: WorkspaceSyncState['config'];
}

const IDB_NAME = 'ent-analytics-workspace-backup';
const IDB_STORE = 'snapshots';
const BACKUP_KEY = 'active';
const MAX_RESTORE_CHUNK_BYTES = 1_100_000;
const MAX_RESTORE_CHUNK_ROWS = 3_000;

function openBackupDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Failed to open backup store'));
  });
}

export async function saveBackupSnapshot(snapshot: LocalWorkspaceBackup): Promise<void> {
  try {
    const db = await openBackupDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(snapshot, BACKUP_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore IndexedDB quota/privacy mode errors
  }
}

export async function loadBackupSnapshot(): Promise<LocalWorkspaceBackup | null> {
  try {
    const db = await openBackupDb();
    const snapshot = await new Promise<LocalWorkspaceBackup | null>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(BACKUP_KEY);
      req.onsuccess = () => resolve((req.result as LocalWorkspaceBackup | undefined) ?? null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return snapshot;
  } catch {
    return null;
  }
}

export async function clearWorkspaceBackup(): Promise<void> {
  try {
    const db = await openBackupDb();
    await new Promise<void>((resolve) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).delete(BACKUP_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    });
    db.close();
  } catch {
    // ignore
  }
}

export function hasMeaningfulBackupData(backup: LocalWorkspaceBackup | null): backup is LocalWorkspaceBackup {
  if (!backup) return false;
  return (
    backup.rowTuples.length > 0 ||
    backup.semanticModels.length > 0 ||
    backup.savedViews.length > 0 ||
    backup.mailSchedules.length > 0 ||
    (backup.config?.formulas?.length || 0) > 0
  );
}

export function chunkBackupTuples(rowTuples: unknown[][]): unknown[][][] {
  if (!rowTuples.length) return [];
  const chunks: unknown[][][] = [];
  let currentBatch: unknown[][] = [];
  let currentBytes = 1024;

  for (const tuple of rowTuples) {
    const rowBytes = JSON.stringify(tuple).length + 2;
    if (
      currentBatch.length > 0 &&
      (currentBytes + rowBytes > MAX_RESTORE_CHUNK_BYTES || currentBatch.length >= MAX_RESTORE_CHUNK_ROWS)
    ) {
      chunks.push(currentBatch);
      currentBatch = [];
      currentBytes = 1024;
    }
    currentBatch.push(tuple);
    currentBytes += rowBytes;
  }

  if (currentBatch.length > 0) {
    chunks.push(currentBatch);
  }

  return chunks;
}
