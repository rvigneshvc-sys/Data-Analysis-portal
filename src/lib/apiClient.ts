import type {
  AiInsightCard,
  AnalyticsFilterState,
  AuditLogEntry,
  AuthUser,
  CalculatedField,
  CascadingOptions,
  ChartPayloads,
  ConditionalFormatRule,
  DataQualityProfileResponse,
  DatasetJoinSpec,
  GridPageResponse,
  KpiSummary,
  LiveXlsxConnection,
  MailSchedule,
  PivotResponse,
  SavedDatasetView,
  SelectedColumnSpec,
  SemanticModel,
  UserRole,
  WorkspaceSyncState,
} from '../types/analytics';
import {
  chunkBackupTuples,
  clearWorkspaceBackup,
  hasMeaningfulBackupData,
  loadBackupSnapshot,
  saveBackupSnapshot,
  type LocalWorkspaceBackup,
} from './workspaceLocalBackup';

let memorySessionToken: string | null = null;
let currentUserId = 'usr-admin-01';

export function setSessionToken(token: string | null): void {
  memorySessionToken = token;
}

export function getSessionToken(): string | null {
  return memorySessionToken;
}

async function apiFetch<T>(url: string, init?: RequestInit, allowRetry = true): Promise<T> {
  const headers = new Headers(init?.headers || {});
  if (!headers.has('Content-Type') && !(init?.body instanceof FormData)) {
    headers.set('Content-Type', 'application/json');
  }
  if (memorySessionToken) {
    headers.set('Authorization', `Bearer ${memorySessionToken}`);
  }

  const resp = await fetch(url, { ...init, headers });
  if (
    resp.status === 401 &&
    allowRetry &&
    !url.startsWith('/api/auth/login') &&
    !url.startsWith('/api/powerbi/service/')
  ) {
    await loginSession(currentUserId);
    return apiFetch<T>(url, init, false);
  }

  const rawText = await resp.text();
  const contentType = resp.headers.get('content-type') || '';
  const looksLikeHtml =
    contentType.includes('text/html') || rawText.trimStart().toLowerCase().startsWith('<!doctype') || rawText.trimStart().startsWith('<html');

  if (!resp.ok) {
    let message = resp.status === 413 ? 'Request entity too large (413)' : `Request failed (${resp.status})`;
    if (!looksLikeHtml && rawText) {
      try {
        const errJson = JSON.parse(rawText) as { error?: string };
        if (errJson.error) message = errJson.error;
      } catch {
        // ignore non-json error body
      }
    } else if (looksLikeHtml) {
      message =
        resp.status === 413
          ? 'Request payload exceeded the server size limit (413).'
          : `API route (${url}) returned HTML (${resp.status}) instead of JSON. Check backend server or deployment routing.`;
    }
    throw new Error(message);
  }

  if (looksLikeHtml) {
    throw new Error(
      `API route (${url}) returned HTML instead of JSON. Redeploy or hard-refresh so /api requests reach the backend service.`
    );
  }

  try {
    return JSON.parse(rawText) as T;
  } catch {
    throw new Error(`Invalid JSON response from ${url}`);
  }
}

export async function fetchDirectory(): Promise<{ entraConfigured: boolean; users: AuthUser[] }> {
  return apiFetch('/api/auth/directory');
}

export async function loginSession(userId?: string): Promise<{
  token: string;
  user: AuthUser;
  workspaceState?: WorkspaceSyncState;
}> {
  if (userId) currentUserId = userId;
  const res = await apiFetch<{ token: string; user: AuthUser; workspaceState?: WorkspaceSyncState }>('/api/auth/login', {
    method: 'POST',
    body: JSON.stringify({ userId: currentUserId }),
  }, false);
  setSessionToken(res.token);
  return res;
}

export async function createDirectoryUserApi(payload: {
  name: string;
  email: string;
  role: UserRole;
}): Promise<{ user: AuthUser }> {
  return apiFetch('/api/auth/users', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function updateDirectoryUserRoleApi(
  userId: string,
  role: UserRole
): Promise<{ user: AuthUser }> {
  return apiFetch(`/api/auth/users/${encodeURIComponent(userId)}/role`, {
    method: 'PATCH',
    body: JSON.stringify({ role }),
  });
}

export async function deleteDirectoryUserApi(userId: string): Promise<{ deleted: boolean }> {
  return apiFetch(`/api/auth/users/${encodeURIComponent(userId)}`, {
    method: 'DELETE',
  });
}

export async function fetchWorkspaceRevision(): Promise<{
  revision: number;
  dataRevision: number;
  updatedAt: string;
  updatedBy: string;
  eventType: string;
  storageMode: 'cloud-kv' | 'server-file' | 'memory-only';
  supportsSse: boolean;
}> {
  return apiFetch('/api/workspace/revision');
}

export async function fetchWorkspaceState(): Promise<WorkspaceSyncState> {
  return apiFetch('/api/workspace/state');
}

export async function updateWorkspaceConfigApi(payload: {
  selectedModels?: string[];
  selectedColumns?: SelectedColumnSpec[];
  joins?: DatasetJoinSpec[];
  formulas?: CalculatedField[];
  formattingRules?: ConditionalFormatRule[];
  liveConnections?: LiveXlsxConnection[];
}): Promise<{
  revision: number;
  updatedAt: string;
  updatedBy: string;
  storageMode: 'cloud-kv' | 'server-file' | 'memory-only';
  config: WorkspaceSyncState['config'];
}> {
  const res = await apiFetch<{
    revision: number;
    updatedAt: string;
    updatedBy: string;
    storageMode: 'cloud-kv' | 'server-file' | 'memory-only';
    config: WorkspaceSyncState['config'];
  }>('/api/workspace/config', {
    method: 'PUT',
    body: JSON.stringify(payload),
  });
  if (res.storageMode !== 'cloud-kv') {
    scheduleWorkspaceBackup(400);
  }
  return res;
}

export interface WorkspaceSnapshotPageResponse {
  totalRows: number;
  offset: number;
  limit: number;
  hasMore: boolean;
  columns: string[];
  rowTuples: unknown[][];
  revision: number;
  storageMode: 'cloud-kv' | 'server-file' | 'memory-only';
  isCustomDatasetActive?: boolean;
  activeDatasetLabel?: string;
  activeSourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  modelSourceColumnsMap?: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
  savedViews?: SavedDatasetView[];
  semanticModels?: SemanticModel[];
  mailSchedules?: MailSchedule[];
  config?: WorkspaceSyncState['config'];
}

export async function fetchWorkspaceSnapshotPage(offset = 0, limit = 4000): Promise<WorkspaceSnapshotPageResponse> {
  return apiFetch(`/api/workspace/snapshot?offset=${encodeURIComponent(String(offset))}&limit=${encodeURIComponent(String(limit))}`);
}

export async function restoreWorkspaceChunkApi(payload: {
  mode: 'replace' | 'append-rows';
  columns: string[];
  rowTuples: unknown[][];
  isFinalChunk: boolean;
  isCustomDatasetActive?: boolean;
  activeDatasetLabel?: string;
  activeSourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  modelSourceColumnsMap?: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
  semanticModels?: SemanticModel[];
  savedViews?: SavedDatasetView[];
  mailSchedules?: MailSchedule[];
  config?: WorkspaceSyncState['config'];
}): Promise<{
  restored: boolean;
  alreadyHydrated?: boolean;
  partial?: boolean;
  rowCount?: number;
  workspaceState?: WorkspaceSyncState;
}> {
  return apiFetch('/api/workspace/restore', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

let backupTimer: ReturnType<typeof setTimeout> | null = null;
let backupGeneration = 0;
let backupInFlight: Promise<void> | null = null;
let restoreInFlight: Promise<WorkspaceSyncState | null> | null = null;

export async function clearWorkspaceBackupNow(): Promise<void> {
  backupGeneration += 1;
  if (backupTimer) {
    clearTimeout(backupTimer);
    backupTimer = null;
  }
  await clearWorkspaceBackup();
}

export async function saveWorkspaceBackupFromServer(): Promise<void> {
  if (backupInFlight) {
    return backupInFlight;
  }
  const startGen = backupGeneration;

  backupInFlight = (async () => {
    try {
      const limit = 4000;
      const firstPage = await fetchWorkspaceSnapshotPage(0, limit);
      if (backupGeneration !== startGen) return;

      // Persistent Cloud KV already survives serverless cold resets; avoid extra IndexedDB writes
      if (firstPage.storageMode === 'cloud-kv') {
        return;
      }

      const hasAnyMeta =
        (firstPage.semanticModels?.length || 0) > 0 ||
        (firstPage.savedViews?.length || 0) > 0 ||
        (firstPage.mailSchedules?.length || 0) > 0 ||
        (firstPage.config?.formulas?.length || 0) > 0;

      // Never wipe an existing local backup if we accidentally hit an unhydrated cold container
      if (firstPage.totalRows === 0 && !hasAnyMeta) {
        return;
      }

      const allTuples: unknown[][] = [...(firstPage.rowTuples || [])];
      let hasMore = Boolean(firstPage.hasMore);
      let offset = (firstPage.offset || 0) + (firstPage.rowTuples?.length || 0);

      while (hasMore) {
        if (backupGeneration !== startGen) return;
        const nextPage = await fetchWorkspaceSnapshotPage(offset, limit);
        if (backupGeneration !== startGen) return;
        if (Array.isArray(nextPage.rowTuples) && nextPage.rowTuples.length > 0) {
          allTuples.push(...nextPage.rowTuples);
          offset += nextPage.rowTuples.length;
          hasMore = Boolean(nextPage.hasMore);
        } else {
          hasMore = false;
        }
      }

      if (backupGeneration !== startGen) return;

      const snapshot: LocalWorkspaceBackup = {
        savedAt: new Date().toISOString(),
        revision: firstPage.revision,
        columns: firstPage.columns || [],
        rowTuples: allTuples,
        isCustomDatasetActive: Boolean(firstPage.isCustomDatasetActive),
        activeDatasetLabel: firstPage.activeDatasetLabel || 'No dataset loaded',
        activeSourceColumns: firstPage.activeSourceColumns || [],
        modelSourceColumnsMap: firstPage.modelSourceColumnsMap || {},
        semanticModels: firstPage.semanticModels || [],
        savedViews: firstPage.savedViews || [],
        mailSchedules: firstPage.mailSchedules || [],
        config: firstPage.config || {
          selectedModels: [],
          selectedColumns: [],
          joins: [],
          formulas: [],
          formattingRules: [],
          liveConnections: [],
        },
      };

      await saveBackupSnapshot(snapshot);
    } catch {
      // ignore background backup failures
    } finally {
      backupInFlight = null;
    }
  })();

  return backupInFlight;
}

export function scheduleWorkspaceBackup(delayMs = 300): void {
  if (typeof window === 'undefined') return;
  if (backupTimer) {
    clearTimeout(backupTimer);
  }
  backupTimer = setTimeout(() => {
    backupTimer = null;
    void saveWorkspaceBackupFromServer();
  }, delayMs);
}

export async function restoreWorkspaceBackupToServer(): Promise<WorkspaceSyncState | null> {
  if (restoreInFlight) {
    return restoreInFlight;
  }

  restoreInFlight = (async () => {
    try {
      const backup = await loadBackupSnapshot();
      if (!hasMeaningfulBackupData(backup)) {
        return null;
      }

      const chunks = chunkBackupTuples(backup.rowTuples);
      if (chunks.length === 0) {
        const res = await restoreWorkspaceChunkApi({
          mode: 'replace',
          columns: backup.columns,
          rowTuples: [],
          isFinalChunk: true,
          isCustomDatasetActive: backup.isCustomDatasetActive,
          activeDatasetLabel: backup.activeDatasetLabel,
          activeSourceColumns: backup.activeSourceColumns,
          modelSourceColumnsMap: backup.modelSourceColumnsMap,
          semanticModels: backup.semanticModels,
          savedViews: backup.savedViews,
          mailSchedules: backup.mailSchedules,
          config: backup.config,
        });
        return res.workspaceState || null;
      }

      let finalState: WorkspaceSyncState | null = null;
      for (let idx = 0; idx < chunks.length; idx++) {
        const isFinalChunk = idx === chunks.length - 1;
        const res = await restoreWorkspaceChunkApi({
          mode: idx === 0 ? 'replace' : 'append-rows',
          columns: backup.columns,
          rowTuples: chunks[idx],
          isFinalChunk,
          ...(isFinalChunk
            ? {
                isCustomDatasetActive: backup.isCustomDatasetActive,
                activeDatasetLabel: backup.activeDatasetLabel,
                activeSourceColumns: backup.activeSourceColumns,
                modelSourceColumnsMap: backup.modelSourceColumnsMap,
                semanticModels: backup.semanticModels,
                savedViews: backup.savedViews,
                mailSchedules: backup.mailSchedules,
                config: backup.config,
              }
            : {}),
        });

        if (res.alreadyHydrated && res.workspaceState) {
          return res.workspaceState;
        }
        if (isFinalChunk && res.workspaceState) {
          finalState = res.workspaceState;
        }
      }
      return finalState;
    } catch {
      return null;
    } finally {
      restoreInFlight = null;
    }
  })();

  return restoreInFlight;
}

export function openWorkspaceEventSource(
  onUpdate: (evt: { revision: number; updatedAt: string; updatedBy: string; eventType: string; storageMode: 'cloud-kv' | 'server-file' | 'memory-only' }) => void
): () => void {
  if (typeof window === 'undefined' || typeof EventSource === 'undefined' || !memorySessionToken) {
    return () => {};
  }
  const url = `/api/workspace/events?token=${encodeURIComponent(memorySessionToken)}`;
  const es = new EventSource(url);
  let closed = false;

  const cleanup = () => {
    if (closed) return;
    closed = true;
    es.removeEventListener('connected', handleEvent as EventListener);
    es.removeEventListener('workspace-updated', handleEvent as EventListener);
    es.removeEventListener('serverless', handleServerless as EventListener);
    es.onerror = null;
    es.close();
  };

  const handleEvent = (e: MessageEvent) => {
    try {
      const parsed = JSON.parse(e.data);
      if (parsed && typeof parsed.revision === 'number') {
        onUpdate(parsed);
      }
    } catch {
      // ignore malformed event payload
    }
  };

  const handleServerless = (e: MessageEvent) => {
    handleEvent(e);
    cleanup();
  };

  es.addEventListener('connected', handleEvent as EventListener);
  es.addEventListener('workspace-updated', handleEvent as EventListener);
  es.addEventListener('serverless', handleServerless as EventListener);
  es.onerror = () => {
    // Prevent endless SSE reconnect spam if auth rotated or serverless proxy closed the stream;
    // revision polling in App.tsx continues syncing automatically.
    cleanup();
  };

  return cleanup;
}

export async function fetchSemanticModels(): Promise<{
  models: Array<SemanticModel & { hasAccess: boolean }>;
  datasetStatus?: {
    isCustomDatasetActive: boolean;
    activeDatasetLabel: string;
    rowCount: number;
    sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  };
}> {
  return apiFetch('/api/powerbi/models');
}

const MAX_UPLOAD_CHUNK_BYTES = 1_200_000;
const MAX_UPLOAD_CHUNK_ROWS = 3_000;

function encodeRowsIntoCompactChunks(rows: Array<Record<string, unknown>>): {
  columns: string[];
  chunks: unknown[][][];
} {
  const capped = rows.slice(0, 50_000);
  const colSet = new Set<string>();
  for (const r of capped) {
    for (const k of Object.keys(r)) {
      if (!k.startsWith('_') && k !== '__proto__' && k !== 'constructor' && k !== 'prototype') {
        colSet.add(k);
      }
    }
  }
  const columns = Array.from(colSet);
  if (columns.length === 0 || capped.length === 0) {
    return { columns: [], chunks: [] };
  }

  const chunks: unknown[][][] = [];
  let currentBatch: unknown[][] = [];
  let currentBytes = 1024;

  for (const row of capped) {
    const tuple: unknown[] = new Array(columns.length);
    let lastNonNullIdx = -1;
    for (let i = 0; i < columns.length; i++) {
      const val = row[columns[i]];
      if (val !== undefined && val !== null) {
        tuple[i] = val;
        lastNonNullIdx = i;
      } else {
        tuple[i] = null;
      }
    }
    const trimmedTuple = lastNonNullIdx >= 0 ? tuple.slice(0, lastNonNullIdx + 1) : [];
    const rowBytes = JSON.stringify(trimmedTuple).length + 2;

    if (
      currentBatch.length > 0 &&
      (currentBytes + rowBytes > MAX_UPLOAD_CHUNK_BYTES || currentBatch.length >= MAX_UPLOAD_CHUNK_ROWS)
    ) {
      chunks.push(currentBatch);
      currentBatch = [];
      currentBytes = 1024;
    }

    currentBatch.push(trimmedTuple);
    currentBytes += rowBytes;
  }

  if (currentBatch.length > 0) {
    chunks.push(currentBatch);
  }

  return { columns, chunks };
}

export async function uploadDatasetFile(payload: {
  datasetName: string;
  rows: Array<Record<string, unknown>>;
  mode: 'replace' | 'append' | 'upsert-model' | 'append-model';
  targetModelId?: string;
  sheetName?: string;
  isLiveSync?: boolean;
}): Promise<{
  modelId: string;
  revision?: number;
  rowCount: number;
  modelRowCount?: number;
  datasetLabel: string;
  sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
}> {
  const { columns, chunks } = encodeRowsIntoCompactChunks(payload.rows);
  if (columns.length === 0 || chunks.length === 0) {
    const res = await apiFetch<{
      modelId: string;
      revision?: number;
      rowCount: number;
      modelRowCount?: number;
      datasetLabel: string;
      sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
    }>('/api/datasets/upload', {
      method: 'POST',
      body: JSON.stringify(payload),
    });
    scheduleWorkspaceBackup(200);
    return res;
  }

  let activeModelId = payload.targetModelId;
  let lastResult: {
    modelId: string;
    revision?: number;
    rowCount: number;
    modelRowCount?: number;
    datasetLabel: string;
    sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  } | null = null;

  for (let idx = 0; idx < chunks.length; idx++) {
    const res = await apiFetch<{
      modelId: string;
      revision?: number;
      rowCount: number;
      modelRowCount?: number;
      datasetLabel: string;
      sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
    }>('/api/datasets/upload', {
      method: 'POST',
      body: JSON.stringify({
        datasetName: payload.datasetName,
        columns,
        rowTuples: chunks[idx],
        mode: idx === 0 ? payload.mode : 'append-model',
        targetModelId: activeModelId,
        sheetName: payload.sheetName,
        isLiveSync: payload.isLiveSync,
        chunkIndex: idx,
        totalChunks: chunks.length,
      }),
    });
    activeModelId = res.modelId || activeModelId;
    lastResult = res;
  }

  scheduleWorkspaceBackup(200);
  return lastResult!;
}

export async function syncCloudXlsxUrlApi(payload: {
  connectionId?: string;
  name?: string;
  url: string;
  sheetName?: string;
  sheetNames?: string[];
  syncAllSheets?: boolean;
  sheetModels?: Record<string, string>;
  intervalSeconds?: number;
  mode?: 'replace' | 'append';
  targetModelId?: string;
  previousHash?: string;
  force?: boolean;
}): Promise<{
  updated: boolean;
  revision?: number;
  modelId?: string;
  modelIds?: string[];
  connection?: LiveXlsxConnection;
  contentHash?: string;
  availableSheets?: string[];
  activeSheet?: string;
  rowCount: number;
  datasetLabel?: string;
  sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  sheetsSummary?: Array<{ name: string; modelId: string; rowCount: number }>;
}> {
  const res = await apiFetch<{
    updated: boolean;
    revision?: number;
    modelId?: string;
    modelIds?: string[];
    connection?: LiveXlsxConnection;
    contentHash?: string;
    availableSheets?: string[];
    activeSheet?: string;
    rowCount: number;
    datasetLabel?: string;
    sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
    sheetsSummary?: Array<{ name: string; modelId: string; rowCount: number }>;
  }>('/api/datasets/live-url/sync', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
  if (res.updated) {
    scheduleWorkspaceBackup(200);
  }
  return res;
}

export async function clearAllDatasets(): Promise<{
  rowCount: number;
  datasetLabel: string;
  revision?: number;
}> {
  await clearWorkspaceBackupNow();
  return apiFetch('/api/datasets/clear', {
    method: 'POST',
  });
}

export async function deleteSemanticModel(modelId: string): Promise<{
  removed: boolean;
  revision?: number;
  rowCount: number;
  datasetLabel: string;
  sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
}> {
  const res = await apiFetch<{
    removed: boolean;
    revision?: number;
    rowCount: number;
    datasetLabel: string;
    sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  }>(`/api/datasets/models/${encodeURIComponent(modelId)}`, {
    method: 'DELETE',
  });
  if (res.rowCount === 0) {
    await clearWorkspaceBackupNow();
  } else {
    scheduleWorkspaceBackup(250);
  }
  return res;
}

export async function generateDaxPreview(payload: {
  columns: SelectedColumnSpec[];
  filters: AnalyticsFilterState;
  joins: DatasetJoinSpec[];
  topN?: number;
}): Promise<{ dax: string }> {
  return apiFetch('/api/powerbi/generate-dax', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function executeDaxQuery(payload: {
  datasetId: string;
  modelId: string;
  columns: SelectedColumnSpec[];
  filters: AnalyticsFilterState;
  joins: DatasetJoinSpec[];
  customDax?: string;
}): Promise<{
  dax: string;
  mode: string;
  liveExecuted: boolean;
  message: string;
  previewRows: Array<Record<string, string | number>>;
  totalRows: number;
  queryTimeMs: number;
}> {
  return apiFetch('/api/powerbi/execute-dax', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function fetchAnalyticsSummary(filters: AnalyticsFilterState): Promise<{
  kpis: KpiSummary;
  charts: ChartPayloads;
  cascading: CascadingOptions;
  insights: AiInsightCard[];
  datasetRowCount?: number;
}> {
  return apiFetch('/api/analytics/summary', {
    method: 'POST',
    body: JSON.stringify({ filters }),
  });
}

export async function fetchPivotMatrix(payload: {
  filters: AnalyticsFilterState;
  rowField: string;
  colField: string;
  valueField: string;
  formulas?: CalculatedField[];
  joins?: DatasetJoinSpec[];
}): Promise<PivotResponse> {
  return apiFetch('/api/analytics/pivot', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function fetchGridPage(payload: {
  filters: AnalyticsFilterState;
  page: number;
  pageSize: number;
  sortBy?: string;
  sortDir?: 'asc' | 'desc';
  selectedColumns?: SelectedColumnSpec[];
  formulas?: CalculatedField[];
  joins?: DatasetJoinSpec[];
  groupBy?: string[];
}): Promise<GridPageResponse> {
  return apiFetch('/api/analytics/grid', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function fetchColumnProfile(filters: AnalyticsFilterState): Promise<DataQualityProfileResponse> {
  return apiFetch('/api/analytics/profile', {
    method: 'POST',
    body: JSON.stringify({ filters }),
  });
}

export async function fetchArrowStreamBuffer(
  filters: AnalyticsFilterState,
  limit = 25_000,
  joins?: DatasetJoinSpec[],
  allowRetry = true
): Promise<Uint8Array> {
  const headers = new Headers({ 'Content-Type': 'application/json' });
  if (memorySessionToken) {
    headers.set('Authorization', `Bearer ${memorySessionToken}`);
  }
  const resp = await fetch('/api/analytics/arrow', {
    method: 'POST',
    headers,
    body: JSON.stringify({ filters, limit, joins }),
  });
  if (resp.status === 401 && allowRetry) {
    await loginSession(currentUserId);
    return fetchArrowStreamBuffer(filters, limit, joins, false);
  }
  if (!resp.ok) {
    throw new Error(`Arrow stream failed (${resp.status})`);
  }
  const buf = await resp.arrayBuffer();
  return new Uint8Array(buf);
}

export async function fetchSavedViews(): Promise<{ views: SavedDatasetView[] }> {
  return apiFetch('/api/views');
}

export async function saveDatasetView(view: SavedDatasetView): Promise<{ view: SavedDatasetView }> {
  const res = await apiFetch<{ view: SavedDatasetView }>('/api/views', {
    method: 'POST',
    body: JSON.stringify(view),
  });
  scheduleWorkspaceBackup(350);
  return res;
}

export async function deleteSavedViewApi(id: string): Promise<{ deleted: boolean }> {
  const res = await apiFetch<{ deleted: boolean }>(`/api/views/${encodeURIComponent(id)}`, {
    method: 'DELETE',
  });
  scheduleWorkspaceBackup(350);
  return res;
}

export async function fetchGeminiInsights(filters: AnalyticsFilterState): Promise<{
  insights: AiInsightCard[];
  source: 'gemini' | 'statistical';
}> {
  return apiFetch('/api/ai/insights', {
    method: 'POST',
    body: JSON.stringify({ filters }),
  });
}

export async function askAiQuestion(
  question: string,
  filters: AnalyticsFilterState
): Promise<{
  answer: string;
  suggestedFilters?: Partial<AnalyticsFilterState>;
  source: 'gemini' | 'statistical';
}> {
  return apiFetch('/api/ai/ask', {
    method: 'POST',
    body: JSON.stringify({ question, filters }),
  });
}

export async function fetchMailSchedules(): Promise<{ schedules: MailSchedule[] }> {
  return apiFetch('/api/mailer/schedules');
}

export async function createMailScheduleApi(payload: {
  name: string;
  frequency: 'Daily' | 'Weekly' | 'Monthly';
  format: 'HTML' | 'CSV' | 'Excel';
  provider: 'Gmail' | 'SMTP' | 'Outlook';
  recipients: string[];
  viewId: string;
  columns?: string[];
}): Promise<{ schedule: MailSchedule }> {
  const res = await apiFetch<{ schedule: MailSchedule }>('/api/mailer/schedules', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
  scheduleWorkspaceBackup(350);
  return res;
}

export async function toggleMailScheduleApi(id: string): Promise<{ schedule: MailSchedule }> {
  const res = await apiFetch<{ schedule: MailSchedule }>(`/api/mailer/schedules/${encodeURIComponent(id)}/toggle`, {
    method: 'POST',
  });
  scheduleWorkspaceBackup(350);
  return res;
}

export async function deleteMailScheduleApi(id: string): Promise<{ deleted: boolean }> {
  const res = await apiFetch<{ deleted: boolean }>(`/api/mailer/schedules/${encodeURIComponent(id)}`, {
    method: 'DELETE',
  });
  scheduleWorkspaceBackup(350);
  return res;
}

export async function runMailScheduleNowApi(id: string): Promise<{
  delivered: boolean;
  mode: string;
  message: string;
  previewHtml?: string;
}> {
  return apiFetch(`/api/mailer/schedules/${encodeURIComponent(id)}/run`, {
    method: 'POST',
  });
}

export async function fetchAuditLogs(): Promise<{ logs: AuditLogEntry[] }> {
  return apiFetch('/api/audit/logs');
}

export async function clearAuditLogsApi(): Promise<{ cleared: boolean }> {
  return apiFetch('/api/audit/logs', {
    method: 'DELETE',
  });
}

export async function fetchPowerBiServiceStatus(): Promise<{
  connected: boolean;
  accountEmail?: string;
  accountName?: string;
  authSource?: string;
  expiresAt?: string;
}> {
  return apiFetch('/api/powerbi/service/status');
}

export async function disconnectPowerBiService(): Promise<{ connected: boolean }> {
  return apiFetch('/api/powerbi/service/disconnect', { method: 'POST' });
}

export async function startPowerBiDeviceCode(): Promise<{
  flowId: string;
  userCode: string;
  verificationUri: string;
  expiresIn: number;
  interval: number;
  message: string;
}> {
  return apiFetch('/api/powerbi/service/device-code/start', { method: 'POST' });
}

export async function pollPowerBiDeviceCode(flowId: string): Promise<{
  status: 'pending' | 'connected';
  accountEmail?: string;
  accountName?: string;
}> {
  return apiFetch('/api/powerbi/service/device-code/poll', {
    method: 'POST',
    body: JSON.stringify({ flowId }),
  });
}

export async function connectPowerBiWithToken(token: string): Promise<{
  connected: boolean;
  accountEmail?: string;
  accountName?: string;
}> {
  return apiFetch('/api/powerbi/service/connect-token', {
    method: 'POST',
    body: JSON.stringify({ token }),
  });
}

export async function fetchPowerBiWorkspaces(): Promise<{
  workspaces: Array<{ id: string; name: string; type: string }>;
}> {
  return apiFetch('/api/powerbi/service/workspaces');
}

export async function fetchPowerBiDatasets(workspaceId: string): Promise<{
  datasets: Array<{ id: string; name: string; configuredBy: string }>;
}> {
  return apiFetch(`/api/powerbi/service/workspaces/${encodeURIComponent(workspaceId)}/datasets`);
}

export async function fetchPowerBiDatasetSchema(
  workspaceId: string,
  datasetId: string
): Promise<{
  tables: Array<{ id: string; name: string; isHidden: boolean }>;
  columns: Array<{ tableName: string; name: string; dataType: string }>;
  measures: Array<{ tableName: string; name: string; expression: string }>;
}> {
  return apiFetch(
    `/api/powerbi/service/workspaces/${encodeURIComponent(workspaceId)}/datasets/${encodeURIComponent(datasetId)}/schema`
  );
}

export async function pullPowerBiServiceData(payload: {
  workspaceId: string;
  datasetId: string;
  datasetName: string;
  tableName: string;
  columns: Array<{ tableName: string; name: string }>;
  measures: string[];
  customDax?: string;
  topN?: number;
  mode?: 'replace' | 'append';
}): Promise<{
  modelId: string;
  revision?: number;
  rowCount: number;
  sourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  datasetLabel: string;
  daxQuery: string;
  previewRows: Array<Record<string, unknown>>;
}> {
  const res = await apiFetch<{
    modelId: string;
    revision?: number;
    rowCount: number;
    sourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
    datasetLabel: string;
    daxQuery: string;
    previewRows: Array<Record<string, unknown>>;
  }>('/api/powerbi/service/pull', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
  if (res.rowCount > 0) {
    scheduleWorkspaceBackup(200);
  }
  return res;
}
