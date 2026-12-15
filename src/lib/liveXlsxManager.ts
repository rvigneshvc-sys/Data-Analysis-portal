import * as XLSX from 'xlsx';
import {
  deleteSemanticModel,
  syncCloudXlsxUrlApi,
  updateWorkspaceConfigApi,
  uploadDatasetFile,
} from './apiClient';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import type { LiveXlsxConnection, SelectedColumnSpec } from '../types/analytics';

interface FileSystemPermissionDescriptorLike {
  mode?: 'read' | 'readwrite';
}

export interface FileSystemFileHandleLike {
  name: string;
  getFile: () => Promise<File>;
  queryPermission?: (descriptor?: FileSystemPermissionDescriptorLike) => Promise<PermissionState>;
  requestPermission?: (descriptor?: FileSystemPermissionDescriptorLike) => Promise<PermissionState>;
}

const IDB_NAME = 'ent-analytics-live-xlsx';
const IDB_STORE = 'file-handles';

const localHandles = new Map<string, FileSystemFileHandleLike>();
const lastCheckTimestamps = new Map<string, number>();
const syncingIds = new Set<string>();

function openHandleDb(): Promise<IDBDatabase> {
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
    req.onerror = () => reject(req.error || new Error('Failed to open handle store'));
  });
}

async function saveFileHandleToIdb(connId: string, handle: FileSystemFileHandleLike): Promise<void> {
  try {
    const db = await openHandleDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(handle, connId);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore IndexedDB quota/privacy errors; in-memory handle remains active for the session
  }
}

async function loadFileHandleFromIdb(connId: string): Promise<FileSystemFileHandleLike | null> {
  try {
    const db = await openHandleDb();
    const handle = await new Promise<FileSystemFileHandleLike | null>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(connId);
      req.onsuccess = () => resolve((req.result as FileSystemFileHandleLike | undefined) ?? null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return handle;
  } catch {
    return null;
  }
}

export async function removePersistedFileHandle(connId: string): Promise<void> {
  localHandles.delete(connId);
  lastCheckTimestamps.delete(connId);
  try {
    const db = await openHandleDb();
    await new Promise<void>((resolve) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).delete(connId);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    });
    db.close();
  } catch {
    // ignore
  }
}

export function clearAllLocalFileHandles(): void {
  localHandles.clear();
  lastCheckTimestamps.clear();
}

export function hasActiveLocalHandle(connId: string): boolean {
  return localHandles.has(connId);
}

export function isLocalFileWatcherSupported(): boolean {
  return typeof window !== 'undefined' && typeof (window as unknown as { showOpenFilePicker?: unknown }).showOpenFilePicker === 'function';
}

export function isRunningInsideIframe(): boolean {
  try {
    return typeof window !== 'undefined' && window.self !== window.top;
  } catch {
    return true;
  }
}

async function computeBufferHash(buf: ArrayBuffer): Promise<string> {
  try {
    if (typeof crypto !== 'undefined' && crypto.subtle) {
      const digest = await crypto.subtle.digest('SHA-256', buf);
      return Array.from(new Uint8Array(digest))
        .map((b) => b.toString(16).padStart(2, '0'))
        .join('');
    }
  } catch {
    // fallback below
  }
  const view = new Uint8Array(buf);
  return `${view.byteLength}-${view[0] || 0}-${view[view.length - 1] || 0}`;
}

function makeSheetSlug(sheetName: string, idx: number): string {
  return sheetName.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 20) || `s${idx}`;
}

function parseWorkbookSheets(
  buf: ArrayBuffer,
  opts?: { selectedSheets?: string[]; syncAllSheets?: boolean }
): {
  availableSheets: string[];
  sheets: Array<{ name: string; rows: Array<Record<string, unknown>> }>;
} {
  const wb = XLSX.read(buf, { type: 'array' });
  const availableSheets = wb.SheetNames || [];
  if (!availableSheets.length) {
    throw new Error('No worksheets detected inside the Excel file.');
  }

  const useAll =
    opts?.syncAllSheets === true ||
    (opts?.syncAllSheets !== false && (!opts?.selectedSheets || opts.selectedSheets.length === 0));

  const candidateSheets = useAll
    ? availableSheets
    : (opts?.selectedSheets || []).filter((s) => availableSheets.includes(s));

  const list = candidateSheets.length > 0 ? candidateSheets : [availableSheets[0]];
  const sheets: Array<{ name: string; rows: Array<Record<string, unknown>> }> = [];

  for (const name of list) {
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws);
    const rows = rawRows.filter((r) =>
      Object.values(r).some((v) => v !== null && v !== undefined && String(v).trim() !== '')
    );
    if (rows.length > 0) {
      sheets.push({ name, rows });
    }
  }

  if (!sheets.length) {
    throw new Error('No non-empty worksheets detected inside the Excel file.');
  }
  return { availableSheets, sheets };
}

function pushConnectionListToWorkspace(nextList: LiveXlsxConnection[]): void {
  const state = useAnalyticsStore.getState();
  state.setLiveConnections(nextList);
  if (state.user && state.user.role !== 'Viewer') {
    updateWorkspaceConfigApi({ liveConnections: nextList })
      .then((res) => {
        useAnalyticsStore.getState().setWorkspaceMeta({
          revision: res.revision,
          updatedAt: res.updatedAt,
          updatedBy: res.updatedBy,
          storageMode: res.storageMode,
        });
      })
      .catch(() => {});
  }
}

export interface InspectedLocalXlsxSheet {
  name: string;
  rows: Array<Record<string, unknown>>;
  columns: string[];
}

export interface InspectedLocalXlsxWorkbook {
  handle: FileSystemFileHandleLike;
  fileName: string;
  baseName: string;
  lastModifiedMs: number;
  hash: string;
  availableSheets: string[];
  sheets: InspectedLocalXlsxSheet[];
}

export async function inspectLocalXlsxFile(): Promise<InspectedLocalXlsxWorkbook> {
  if (!isLocalFileWatcherSupported()) {
    throw new Error('UNSUPPORTED_BROWSER');
  }

  let handles: FileSystemFileHandleLike[];
  try {
    const picker = (window as unknown as {
      showOpenFilePicker: (opts?: unknown) => Promise<FileSystemFileHandleLike[]>;
    }).showOpenFilePicker;
    handles = await picker({
      multiple: false,
      types: [
        {
          description: 'Excel & CSV Workbooks',
          accept: {
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
            'application/vnd.ms-excel': ['.xls'],
            'text/csv': ['.csv'],
          },
        },
      ],
    });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      throw new Error('CANCELLED');
    }
    if (err instanceof DOMException && err.name === 'SecurityError') {
      throw new Error('IFRAME_PICKER_BLOCKED');
    }
    throw err;
  }

  const handle = handles?.[0];
  if (!handle) throw new Error('CANCELLED');

  const file = await handle.getFile();
  const buf = await file.arrayBuffer();
  const hash = await computeBufferHash(buf);
  const wb = XLSX.read(buf, { type: 'array' });
  const availableSheets = wb.SheetNames || [];
  if (!availableSheets.length) {
    throw new Error('No worksheets detected inside the Excel file.');
  }

  const sheets: InspectedLocalXlsxSheet[] = availableSheets.map((name) => {
    const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(wb.Sheets[name]);
    const rows = rawRows.filter((r) =>
      Object.values(r).some((v) => v !== null && v !== undefined && String(v).trim() !== '')
    );
    const columns = rows[0] ? Object.keys(rows[0]).filter((k) => !k.startsWith('_')) : [];
    return { name, rows, columns };
  });

  if (!sheets.some((s) => s.rows.length > 0)) {
    throw new Error('No data rows detected in any worksheet of this file.');
  }

  return {
    handle,
    fileName: file.name,
    baseName: (file.name.replace(/\.[^.]+$/, '') || 'Live Excel Workbook').slice(0, 72),
    lastModifiedMs: file.lastModified,
    hash,
    availableSheets,
    sheets,
  };
}

export async function connectLocalXlsxFromHandle(params: {
  inspected: InspectedLocalXlsxWorkbook;
  mode: 'replace' | 'append';
  intervalSeconds: number;
  selectedSheets?: string[];
  syncAllSheets?: boolean;
  onDataUpdated?: () => void;
}): Promise<LiveXlsxConnection> {
  const { inspected } = params;
  const effectiveSyncAll = Boolean(params.syncAllSheets);

  const chosenSheets = effectiveSyncAll
    ? inspected.sheets.filter((s) => s.rows.length > 0)
    : inspected.sheets.filter(
        (s) => s.rows.length > 0 && (params.selectedSheets || []).includes(s.name)
      );

  const finalSheets =
    chosenSheets.length > 0
      ? chosenSheets
      : inspected.sheets.filter((s) => s.rows.length > 0).slice(0, 1);

  if (!finalSheets.length) {
    throw new Error('Select at least one non-empty worksheet to live watch.');
  }

  const cleanName = inspected.baseName;
  const baseTs = Date.now();
  const connId = `conn-local-${baseTs}`;
  const isMultiSheet = finalSheets.length > 1 || inspected.availableSheets.length > 1;

  const sheetModels: Record<string, string> = {};
  const sheetRowCounts: Record<string, number> = {};
  const createdModelIds: string[] = [];
  const createdCols: SelectedColumnSpec[] = [];
  let totalRows = 0;
  let lastRevision: number | undefined;

  for (let idx = 0; idx < finalSheets.length; idx++) {
    const sheet = finalSheets[idx];
    const generatedModelId = `live-xlsx-${baseTs}-${idx}-${makeSheetSlug(sheet.name, idx)}`;
    const sheetDisplayName = isMultiSheet ? `${cleanName} · ${sheet.name}`.slice(0, 80) : cleanName;
    const isFirstReplace = idx === 0 && params.mode === 'replace';

    const uploadRes = await uploadDatasetFile({
      datasetName: sheetDisplayName,
      rows: sheet.rows,
      mode: isFirstReplace ? 'replace' : 'upsert-model',
      targetModelId: isFirstReplace ? undefined : generatedModelId,
      sheetName: sheet.name,
      isLiveSync: true,
    });

    const finalModelId = uploadRes.modelId || generatedModelId;
    sheetModels[sheet.name] = finalModelId;
    sheetRowCounts[sheet.name] = sheet.rows.length;
    totalRows += sheet.rows.length;
    createdModelIds.push(finalModelId);
    if (typeof uploadRes.revision === 'number') {
      lastRevision = uploadRes.revision;
    }

    (uploadRes.sourceColumns || []).forEach((sc, cIdx) => {
      createdCols.push({
        id: `live-${finalModelId}-${cIdx}`,
        modelId: finalModelId,
        tableName: sheet.name,
        columnName: sc.name,
        alias: sc.name,
        dataType: sc.dataType,
        format: sc.dataType === 'number' ? 'number' : undefined,
      });
    });
  }

  const state = useAnalyticsStore.getState();
  state.setSelectedModels(
    params.mode === 'append'
      ? Array.from(new Set([...state.selectedModels, ...createdModelIds]))
      : createdModelIds
  );
  if (createdCols.length > 0) {
    state.setSelectedColumns(
      params.mode === 'append' ? [...state.selectedColumns, ...createdCols] : createdCols
    );
  }
  if (typeof lastRevision === 'number') {
    state.setWorkspaceMeta({ revision: lastRevision });
  }

  const selectedSheetNames = finalSheets.map((s) => s.name);
  const conn: LiveXlsxConnection = {
    id: connId,
    name: cleanName,
    sourceType: 'local-file',
    modelId: createdModelIds[0],
    sheetName: selectedSheetNames[0],
    availableSheets: inspected.availableSheets,
    selectedSheets: selectedSheetNames,
    syncAllSheets: effectiveSyncAll,
    sheetModels,
    sheetRowCounts,
    intervalSeconds: Math.max(2, params.intervalSeconds),
    mode: params.mode,
    enabled: true,
    status: 'watching',
    lastModifiedMs: inspected.lastModifiedMs,
    lastHash: inspected.hash,
    lastSyncedAt: new Date().toISOString(),
    lastRowCount: totalRows,
    createdBy: state.user?.email,
  };

  localHandles.set(connId, inspected.handle);
  lastCheckTimestamps.set(connId, Date.now());
  await saveFileHandleToIdb(connId, inspected.handle);

  const baseList = params.mode === 'replace' ? [] : state.liveConnections.filter((c) => c.id !== connId);
  pushConnectionListToWorkspace([...baseList, conn]);
  params.onDataUpdated?.();
  return conn;
}

export async function connectLocalXlsxFile(params: {
  mode: 'replace' | 'append';
  intervalSeconds: number;
  sheetName?: string;
  selectedSheets?: string[];
  syncAllSheets?: boolean;
  onDataUpdated?: () => void;
}): Promise<LiveXlsxConnection> {
  const inspected = await inspectLocalXlsxFile();
  return connectLocalXlsxFromHandle({
    inspected,
    mode: params.mode,
    intervalSeconds: params.intervalSeconds,
    selectedSheets: params.selectedSheets || (params.sheetName ? [params.sheetName] : undefined),
    syncAllSheets: params.syncAllSheets ?? !params.sheetName,
    onDataUpdated: params.onDataUpdated,
  });
}

export async function reconnectLocalXlsxFile(
  connId: string,
  onDataUpdated?: () => void
): Promise<boolean> {
  const handle = localHandles.get(connId) || (await loadFileHandleFromIdb(connId));
  if (!handle) return false;

  if (handle.queryPermission && handle.requestPermission) {
    let perm = await handle.queryPermission({ mode: 'read' });
    if (perm !== 'granted') {
      perm = await handle.requestPermission({ mode: 'read' });
    }
    if (perm !== 'granted') return false;
  }

  localHandles.set(connId, handle);
  await syncLocalConnectionNow(connId, { force: true, onDataUpdated });
  return true;
}

export async function hydrateSavedLocalHandles(): Promise<void> {
  const conns = useAnalyticsStore.getState().liveConnections;
  for (const conn of conns) {
    if (conn.sourceType !== 'local-file' || localHandles.has(conn.id)) continue;
    const saved = await loadFileHandleFromIdb(conn.id);
    if (!saved) continue;
    try {
      const perm = saved.queryPermission ? await saved.queryPermission({ mode: 'read' }) : 'granted';
      if (perm === 'granted') {
        localHandles.set(conn.id, saved);
      } else {
        const updated = useAnalyticsStore
          .getState()
          .liveConnections.map((c) => (c.id === conn.id ? { ...c, status: 'needs-permission' as const } : c));
        useAnalyticsStore.getState().setLiveConnections(updated);
      }
    } catch {
      // ignore permission check failures
    }
  }
}

export async function syncLocalConnectionNow(
  connId: string,
  opts?: {
    force?: boolean;
    sheetOverride?: string;
    selectedSheetsOverride?: string[];
    syncAllSheetsOverride?: boolean;
    onDataUpdated?: () => void;
  }
): Promise<boolean> {
  if (syncingIds.has(connId)) return false;
  const state = useAnalyticsStore.getState();
  const conn = state.liveConnections.find((c) => c.id === connId);
  if (!conn || conn.sourceType !== 'local-file') return false;

  const handle = localHandles.get(connId);
  if (!handle) {
    if (conn.status !== 'needs-permission') {
      state.setLiveConnections(
        state.liveConnections.map((c) => (c.id === connId ? { ...c, status: 'needs-permission' } : c))
      );
    }
    return false;
  }

  syncingIds.add(connId);
  lastCheckTimestamps.set(connId, Date.now());

  try {
    const file = await handle.getFile();
    const hasSheetChange = Boolean(
      opts?.sheetOverride || opts?.selectedSheetsOverride || typeof opts?.syncAllSheetsOverride === 'boolean'
    );

    const unchangedMeta = !opts?.force && !hasSheetChange && conn.lastModifiedMs === file.lastModified;
    if (unchangedMeta) {
      return false;
    }

    const buf = await file.arrayBuffer();
    const hash = await computeBufferHash(buf);
    if (!opts?.force && !hasSheetChange && conn.lastHash === hash) {
      const next = useAnalyticsStore
        .getState()
        .liveConnections.map((c) =>
          c.id === connId ? { ...c, lastModifiedMs: file.lastModified, status: 'watching' as const } : c
        );
      useAnalyticsStore.getState().setLiveConnections(next);
      return false;
    }

    state.setLiveConnections(
      state.liveConnections.map((c) => (c.id === connId ? { ...c, status: 'syncing', lastError: undefined } : c))
    );

    const nextSyncAll =
      typeof opts?.syncAllSheetsOverride === 'boolean'
        ? opts.syncAllSheetsOverride
        : opts?.sheetOverride || opts?.selectedSheetsOverride
          ? false
          : conn.syncAllSheets ?? false;

    const targetSheets = opts?.selectedSheetsOverride
      ? opts.selectedSheetsOverride
      : opts?.sheetOverride
        ? [opts.sheetOverride]
        : conn.selectedSheets && conn.selectedSheets.length > 0
          ? conn.selectedSheets
          : conn.sheetName
            ? [conn.sheetName]
            : undefined;

    const parsed = parseWorkbookSheets(buf, {
      selectedSheets: targetSheets,
      syncAllSheets: nextSyncAll,
    });

    const knownSheetModels: Record<string, string> = { ...(conn.sheetModels || {}) };
    if (conn.sheetName && !knownSheetModels[conn.sheetName] && conn.modelId) {
      knownSheetModels[conn.sheetName] = conn.modelId;
    }

    const activeNames = new Set(parsed.sheets.map((s) => s.name));
    const removedModelIds: string[] = [];
    for (const [oldSheet, oldModelId] of Object.entries(knownSheetModels)) {
      if (!activeNames.has(oldSheet)) {
        removedModelIds.push(oldModelId);
        await deleteSemanticModel(oldModelId).catch(() => {});
      }
    }

    const baseTs = Date.now();
    const nextSheetModels: Record<string, string> = {};
    const nextSheetRowCounts: Record<string, number> = {};
    const activeModelIds: string[] = [];
    const addedColumns: SelectedColumnSpec[] = [];
    const isMultiSheet = parsed.sheets.length > 1 || parsed.availableSheets.length > 1;
    let totalRows = 0;
    let lastRevision: number | undefined;

    for (let idx = 0; idx < parsed.sheets.length; idx++) {
      const sheet = parsed.sheets[idx];
      const sheetModelId =
        knownSheetModels[sheet.name] || `live-xlsx-${baseTs}-${idx}-${makeSheetSlug(sheet.name, idx)}`;
      const sheetDisplayName = isMultiSheet ? `${conn.name} · ${sheet.name}`.slice(0, 80) : conn.name;

      const uploadRes = await uploadDatasetFile({
        datasetName: sheetDisplayName,
        rows: sheet.rows,
        mode: 'upsert-model',
        targetModelId: sheetModelId,
        sheetName: sheet.name,
        isLiveSync: true,
      });

      const finalId = uploadRes.modelId || sheetModelId;
      nextSheetModels[sheet.name] = finalId;
      nextSheetRowCounts[sheet.name] = sheet.rows.length;
      activeModelIds.push(finalId);
      totalRows += sheet.rows.length;
      if (typeof uploadRes.revision === 'number') {
        lastRevision = uploadRes.revision;
      }

      if (!knownSheetModels[sheet.name] && uploadRes.sourceColumns) {
        uploadRes.sourceColumns.forEach((sc, cIdx) => {
          addedColumns.push({
            id: `live-${finalId}-${cIdx}`,
            modelId: finalId,
            tableName: sheet.name,
            columnName: sc.name,
            alias: sc.name,
            dataType: sc.dataType,
            format: sc.dataType === 'number' ? 'number' : undefined,
          });
        });
      }
    }

    const storeAfter = useAnalyticsStore.getState();
    const removedSet = new Set(removedModelIds);
    const nextSelectedModels = Array.from(
      new Set([...storeAfter.selectedModels.filter((m) => !removedSet.has(m)), ...activeModelIds])
    );
    const nextSelectedCols = [
      ...storeAfter.selectedColumns.filter((c) => !removedSet.has(c.modelId)),
      ...addedColumns.filter(
        (ac) => !storeAfter.selectedColumns.some((ec) => ec.modelId === ac.modelId && ec.columnName === ac.columnName)
      ),
    ];
    storeAfter.setSelectedModels(nextSelectedModels);
    storeAfter.setSelectedColumns(nextSelectedCols);

    if (typeof lastRevision === 'number') {
      storeAfter.setWorkspaceMeta({ revision: lastRevision });
    }

    const selectedSheetNames = parsed.sheets.map((s) => s.name);
    const latestConns = useAnalyticsStore.getState().liveConnections.map((c) =>
      c.id === connId
        ? {
            ...c,
            modelId: activeModelIds[0],
            sheetName: selectedSheetNames[0],
            availableSheets: parsed.availableSheets,
            selectedSheets: selectedSheetNames,
            syncAllSheets: nextSyncAll,
            sheetModels: nextSheetModels,
            sheetRowCounts: nextSheetRowCounts,
            lastModifiedMs: file.lastModified,
            lastHash: hash,
            lastSyncedAt: new Date().toISOString(),
            lastRowCount: totalRows,
            status: 'watching' as const,
            lastError: undefined,
          }
        : c
    );
    storeAfter.setLiveConnections(latestConns);
    if (storeAfter.user && storeAfter.user.role !== 'Viewer') {
      const configPatch: {
        liveConnections: LiveXlsxConnection[];
        selectedModels?: string[];
        selectedColumns?: SelectedColumnSpec[];
      } = { liveConnections: latestConns };
      if (removedModelIds.length > 0 || addedColumns.length > 0) {
        configPatch.selectedModels = nextSelectedModels;
        configPatch.selectedColumns = nextSelectedCols;
      }
      updateWorkspaceConfigApi(configPatch)
        .then((res) => {
          useAnalyticsStore.getState().setWorkspaceMeta({
            revision: res.revision,
            updatedAt: res.updatedAt,
            updatedBy: res.updatedBy,
            storageMode: res.storageMode,
          });
        })
        .catch(() => {});
    }
    opts?.onDataUpdated?.();
    return true;
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Unable to read local Excel file';
    const next = useAnalyticsStore
      .getState()
      .liveConnections.map((c) =>
        c.id === connId
          ? {
              ...c,
              status: c.enabled ? ('error' as const) : ('paused' as const),
              lastError: msg.includes('locked') || msg.includes('permission')
                ? 'Waiting for Excel save lock to release...'
                : msg,
            }
          : c
      );
    useAnalyticsStore.getState().setLiveConnections(next);
    return false;
  } finally {
    syncingIds.delete(connId);
  }
}

export async function syncCloudConnectionNow(
  connId: string,
  opts?: {
    force?: boolean;
    sheetOverride?: string;
    selectedSheetsOverride?: string[];
    syncAllSheetsOverride?: boolean;
    onDataUpdated?: () => void;
  }
): Promise<boolean> {
  if (syncingIds.has(connId)) return false;
  const state = useAnalyticsStore.getState();
  const conn = state.liveConnections.find((c) => c.id === connId);
  if (!conn || conn.sourceType !== 'cloud-url' || !conn.url) return false;

  syncingIds.add(connId);
  lastCheckTimestamps.set(connId, Date.now());

  const nextSyncAll =
    typeof opts?.syncAllSheetsOverride === 'boolean'
      ? opts.syncAllSheetsOverride
      : opts?.sheetOverride || opts?.selectedSheetsOverride
        ? false
        : conn.syncAllSheets ?? true;

  const targetSheetNames = opts?.selectedSheetsOverride
    ? opts.selectedSheetsOverride
    : opts?.sheetOverride
      ? [opts.sheetOverride]
      : nextSyncAll
        ? undefined
        : conn.selectedSheets && conn.selectedSheets.length > 0
          ? conn.selectedSheets
          : conn.sheetName
            ? [conn.sheetName]
            : undefined;

  const hasSheetChange = Boolean(
    opts?.sheetOverride || opts?.selectedSheetsOverride || typeof opts?.syncAllSheetsOverride === 'boolean'
  );

  try {
    const res = await syncCloudXlsxUrlApi({
      connectionId: conn.id,
      name: conn.name,
      url: conn.url,
      sheetName: opts?.sheetOverride || (!nextSyncAll ? conn.sheetName : undefined),
      sheetNames: targetSheetNames,
      syncAllSheets: nextSyncAll,
      sheetModels: conn.sheetModels,
      intervalSeconds: conn.intervalSeconds,
      mode: conn.mode,
      targetModelId: conn.modelId,
      previousHash: conn.lastHash,
      force: Boolean(opts?.force || hasSheetChange),
    });

    if (res.updated && typeof res.revision === 'number') {
      const latest = useAnalyticsStore.getState();
      latest.setWorkspaceMeta({ revision: res.revision });
      if (res.connection) {
        const next = latest.liveConnections.map((c) => (c.id === connId ? res.connection! : c));
        latest.setLiveConnections(next);
      }
      opts?.onDataUpdated?.();
      return true;
    }

    return false;
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Cloud XLSX sync failed';
    const next = useAnalyticsStore
      .getState()
      .liveConnections.map((c) =>
        c.id === connId ? { ...c, status: 'error' as const, lastError: msg } : c
      );
    useAnalyticsStore.getState().setLiveConnections(next);
    return false;
  } finally {
    syncingIds.delete(connId);
  }
}

export async function updateLiveConnectionSheets(
  connId: string,
  params: { selectedSheets?: string[]; syncAllSheets?: boolean; onDataUpdated?: () => void }
): Promise<boolean> {
  const conn = useAnalyticsStore.getState().liveConnections.find((c) => c.id === connId);
  if (!conn) return false;

  if (conn.sourceType === 'local-file') {
    if (!localHandles.has(connId)) {
      const saved = await loadFileHandleFromIdb(connId);
      if (saved) {
        if (saved.queryPermission && saved.requestPermission) {
          let perm = await saved.queryPermission({ mode: 'read' });
          if (perm !== 'granted') {
            perm = await saved.requestPermission({ mode: 'read' });
          }
          if (perm === 'granted') {
            localHandles.set(connId, saved);
          }
        } else {
          localHandles.set(connId, saved);
        }
      }
    }
    return syncLocalConnectionNow(connId, {
      force: true,
      selectedSheetsOverride: params.selectedSheets,
      syncAllSheetsOverride: params.syncAllSheets,
      onDataUpdated: params.onDataUpdated,
    });
  }
  return syncCloudConnectionNow(connId, {
    force: true,
    selectedSheetsOverride: params.selectedSheets,
    syncAllSheetsOverride: params.syncAllSheets,
    onDataUpdated: params.onDataUpdated,
  });
}

export async function pollDueLiveConnections(onDataUpdated?: () => void): Promise<void> {
  const state = useAnalyticsStore.getState();
  if (!state.user || state.user.role === 'Viewer') return;

  const now = Date.now();
  for (const conn of state.liveConnections) {
    if (!conn.enabled) continue;
    const intervalMs = Math.max(2000, conn.intervalSeconds * 1000);
    const lastCheck = lastCheckTimestamps.get(conn.id) || 0;
    if (now - lastCheck < intervalMs) continue;

    if (conn.sourceType === 'local-file') {
      await syncLocalConnectionNow(conn.id, { onDataUpdated });
    } else if (conn.sourceType === 'cloud-url') {
      await syncCloudConnectionNow(conn.id, { onDataUpdated });
    }
  }
}
