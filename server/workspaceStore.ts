import { EventEmitter } from 'node:events';
import fs from 'node:fs/promises';
import path from 'node:path';
import zlib from 'node:zlib';
import type {
  AuditLogEntry,
  AuthUser,
  CalculatedField,
  ConditionalFormatRule,
  DatasetJoinSpec,
  LiveXlsxConnection,
  MailSchedule,
  SavedDatasetView,
  SelectedColumnSpec,
  SemanticModel,
} from '../src/types/analytics.ts';
import type { UnifiedFactRow } from './dataEngine.ts';

export type WorkspaceStorageMode = 'cloud-kv' | 'server-file' | 'memory-only';

export interface WorkspaceConfigPayload {
  selectedModels: string[];
  selectedColumns: SelectedColumnSpec[];
  joins: DatasetJoinSpec[];
  formulas: CalculatedField[];
  formattingRules: ConditionalFormatRule[];
  liveConnections: LiveXlsxConnection[];
}

export interface PersistedWorkspaceMeta {
  revision: number;
  dataRevision?: number;
  updatedAt: string;
  updatedBy: string;
  lastEvent: string;
  isCustomDatasetActive: boolean;
  activeDatasetLabel: string;
  activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  modelSourceColumnsMap?: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
  semanticModels: SemanticModel[];
  savedViews: SavedDatasetView[];
  directoryUsers: AuthUser[];
  mailSchedules: MailSchedule[];
  auditLogs: AuditLogEntry[];
  config: WorkspaceConfigPayload;
}

export interface PersistedWorkspaceSnapshot extends PersistedWorkspaceMeta {
  datasetRows: UnifiedFactRow[];
}

export interface WorkspaceBroadcastEvent {
  revision: number;
  dataRevision: number;
  updatedAt: string;
  updatedBy: string;
  eventType: string;
  storageMode: WorkspaceStorageMode;
  supportsSse: boolean;
}

export interface StateAdapters {
  exportData: () => {
    datasetRows: UnifiedFactRow[];
    isCustomDatasetActive: boolean;
    activeDatasetLabel: string;
    activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
    modelSourceColumnsMap?: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
    savedViews: SavedDatasetView[];
  };
  hydrateData: (state: {
    datasetRows: UnifiedFactRow[];
    isCustomDatasetActive: boolean;
    activeDatasetLabel: string;
    activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
    modelSourceColumnsMap?: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
    savedViews: SavedDatasetView[];
  }) => void;
  exportModels: () => SemanticModel[];
  hydrateModels: (models: SemanticModel[]) => void;
  exportAuth: () => { directoryUsers: AuthUser[]; auditLogs: AuditLogEntry[] };
  hydrateAuth: (state: { directoryUsers?: AuthUser[]; auditLogs?: AuditLogEntry[] }) => void;
  exportMailer: () => MailSchedule[];
  hydrateMailer: (schedules: MailSchedule[]) => void;
}

const DEFAULT_CONFIG: WorkspaceConfigPayload = {
  selectedModels: [],
  selectedColumns: [],
  joins: [],
  formulas: [],
  formattingRules: [],
  liveConnections: [],
};

const WORKSPACE_KEY = process.env.WORKSPACE_STORAGE_KEY || 'enterprise_analytics:workspace:v1';
const WORKSPACE_REV_KEY = `${WORKSPACE_KEY}:rev`;
const WORKSPACE_META_KEY = `${WORKSPACE_KEY}:meta`;
const WORKSPACE_DATA_KEY = `${WORKSPACE_KEY}:data`;
const KV_RECHECK_TTL_MS = 2500;

const emitter = new EventEmitter();
emitter.setMaxListeners(100);

let adapters: StateAdapters | null = null;
let revision = 0;
let dataRevision = 0;
let updatedAt = new Date().toISOString();
let updatedBy = 'system';
let lastEvent = 'WORKSPACE_INIT';
let sharedConfig: WorkspaceConfigPayload = { ...DEFAULT_CONFIG };
let hydratedOnce = false;
let dataHydrated = false;
let lastKvCheckAt = 0;
let hydratePromise: Promise<void> | null = null;
let activeStorageMode: WorkspaceStorageMode = 'memory-only';

function getKvCredentials(): { url: string; token: string } | null {
  const url = process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL;
  const token = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;
  if (url && token) {
    return { url: url.replace(/\/+$/, ''), token };
  }
  return null;
}

function getLocalSnapshotPaths(): string[] {
  const cwdPath = path.join(process.cwd(), '.workspace-data', 'workspace.json');
  const tmpPath = '/tmp/enterprise-analytics-workspace.json';
  return process.env.VERCEL ? [tmpPath] : [cwdPath, tmpPath];
}

function encodeCompressedRows(rows: UnifiedFactRow[]): string {
  const json = JSON.stringify(rows);
  const gz = zlib.gzipSync(json, { level: 6 });
  return `gz:${gz.toString('base64')}`;
}

function decodeCompressedRows(raw: string | null): UnifiedFactRow[] {
  if (!raw) return [];
  if (raw.startsWith('gz:')) {
    const buf = Buffer.from(raw.slice(3), 'base64');
    const json = zlib.gunzipSync(buf).toString('utf8');
    const parsed = JSON.parse(json);
    return Array.isArray(parsed) ? (parsed as UnifiedFactRow[]) : [];
  }
  const parsed = JSON.parse(raw);
  return Array.isArray(parsed) ? (parsed as UnifiedFactRow[]) : [];
}

async function kvCommand<T = unknown>(args: Array<string | number>): Promise<T | null> {
  const kv = getKvCredentials();
  if (!kv) return null;
  try {
    const resp = await fetch(kv.url, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${kv.token}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(args),
      signal: AbortSignal.timeout(3500),
    });
    if (!resp.ok) return null;
    const json = (await resp.json()) as { result?: T };
    return json.result ?? null;
  } catch {
    return null;
  }
}

async function readSnapshotFromDisk(): Promise<PersistedWorkspaceSnapshot | null> {
  for (const filePath of getLocalSnapshotPaths()) {
    try {
      const raw = await fs.readFile(filePath, 'utf8');
      const parsed = JSON.parse(raw) as PersistedWorkspaceSnapshot;
      if (parsed && typeof parsed.revision === 'number') {
        activeStorageMode = 'server-file';
        return parsed;
      }
    } catch {
      // try next path
    }
  }
  return null;
}

async function writeSnapshotToDisk(snapshot: PersistedWorkspaceSnapshot): Promise<boolean> {
  const serialized = JSON.stringify(snapshot);
  for (const filePath of getLocalSnapshotPaths()) {
    try {
      await fs.mkdir(path.dirname(filePath), { recursive: true });
      await fs.writeFile(filePath, serialized, 'utf8');
      if (!getKvCredentials()) {
        activeStorageMode = 'server-file';
      }
      return true;
    } catch {
      // try next path (e.g., /tmp on read-only serverless fs)
    }
  }
  return false;
}

function applyMetaToMemory(meta: PersistedWorkspaceMeta, rowsOverride?: UnifiedFactRow[]): void {
  if (!adapters) return;
  revision = meta.revision || 0;
  if (typeof meta.dataRevision === 'number') {
    dataRevision = meta.dataRevision;
  }
  updatedAt = meta.updatedAt || new Date().toISOString();
  updatedBy = meta.updatedBy || 'system';
  lastEvent = meta.lastEvent || 'HYDRATED';
  sharedConfig = {
    selectedModels: Array.isArray(meta.config?.selectedModels) ? meta.config.selectedModels : [],
    selectedColumns: Array.isArray(meta.config?.selectedColumns) ? meta.config.selectedColumns : [],
    joins: Array.isArray(meta.config?.joins) ? meta.config.joins : [],
    formulas: Array.isArray(meta.config?.formulas) ? meta.config.formulas : [],
    formattingRules: Array.isArray(meta.config?.formattingRules) ? meta.config.formattingRules : [],
    liveConnections: Array.isArray(meta.config?.liveConnections) ? meta.config.liveConnections : [],
  };

  const currentData = adapters.exportData();
  adapters.hydrateData({
    datasetRows: rowsOverride !== undefined ? rowsOverride : currentData.datasetRows,
    isCustomDatasetActive: Boolean(meta.isCustomDatasetActive),
    activeDatasetLabel: meta.activeDatasetLabel || 'No dataset loaded',
    activeSourceColumns: Array.isArray(meta.activeSourceColumns) ? meta.activeSourceColumns : [],
    modelSourceColumnsMap: meta.modelSourceColumnsMap || {},
    savedViews: Array.isArray(meta.savedViews) ? meta.savedViews : [],
  });
  adapters.hydrateModels(Array.isArray(meta.semanticModels) ? meta.semanticModels : []);
  adapters.hydrateAuth({
    directoryUsers: Array.isArray(meta.directoryUsers) ? meta.directoryUsers : undefined,
    auditLogs: Array.isArray(meta.auditLogs) ? meta.auditLogs : undefined,
  });
  adapters.hydrateMailer(Array.isArray(meta.mailSchedules) ? meta.mailSchedules : []);
}

export function registerWorkspaceAdapters(nextAdapters: StateAdapters): void {
  adapters = nextAdapters;
}

export async function ensureWorkspaceHydrated(options?: {
  metaOnly?: boolean;
  forceRevCheck?: boolean;
}): Promise<void> {
  if (!adapters) return;

  const kv = getKvCredentials();
  const now = Date.now();
  const needData = !options?.metaOnly;

  if (kv) {
    activeStorageMode = 'cloud-kv';
    if (
      hydratedOnce &&
      (!needData || dataHydrated) &&
      !options?.forceRevCheck &&
      now - lastKvCheckAt < KV_RECHECK_TTL_MS
    ) {
      return;
    }
  } else if (hydratedOnce) {
    return;
  }

  if (hydratePromise) {
    await hydratePromise;
    if (!kv || !needData || dataHydrated) {
      return;
    }
  }

  hydratePromise = (async () => {
    try {
      if (kv) {
        lastKvCheckAt = Date.now();

        // Cold start: fetch meta and (if needed) compressed data in parallel
        if (!hydratedOnce) {
          const [rawMeta, rawData] = await Promise.all([
            kvCommand<string>(['GET', WORKSPACE_META_KEY]),
            needData ? kvCommand<string>(['GET', WORKSPACE_DATA_KEY]) : Promise.resolve(null),
          ]);

          if (rawMeta) {
            const parsedMeta = JSON.parse(rawMeta) as PersistedWorkspaceMeta;
            const rows = needData ? decodeCompressedRows(rawData) : undefined;
            applyMetaToMemory(parsedMeta, rows);
            hydratedOnce = true;
            if (needData) dataHydrated = true;
            return;
          }

          // Backward-compatible fallback to legacy monolithic snapshot key
          const rawLegacy = await kvCommand<string>(['GET', WORKSPACE_KEY]);
          if (rawLegacy) {
            const parsed = JSON.parse(rawLegacy) as PersistedWorkspaceSnapshot;
            if (parsed) {
              applyMetaToMemory(parsed, Array.isArray(parsed.datasetRows) ? parsed.datasetRows : []);
              dataHydrated = true;
            }
          }
          hydratedOnce = true;
          if (needData) dataHydrated = true;
          return;
        }

        // Warm instance: fast 1-command revision check
        const remoteRevRaw = await kvCommand<string | number>(['GET', WORKSPACE_REV_KEY]);
        const remoteRev = remoteRevRaw !== null ? Number(remoteRevRaw) : 0;

        if (remoteRev <= revision && (!needData || dataHydrated)) {
          return;
        }

        const rawMeta = await kvCommand<string>(['GET', WORKSPACE_META_KEY]);
        if (rawMeta) {
          const parsedMeta = JSON.parse(rawMeta) as PersistedWorkspaceMeta;
          const remoteDataRev = typeof parsedMeta.dataRevision === 'number' ? parsedMeta.dataRevision : parsedMeta.revision;
          const shouldFetchData = needData && (!dataHydrated || remoteDataRev !== dataRevision);

          let rows: UnifiedFactRow[] | undefined;
          if (shouldFetchData) {
            const rawData = await kvCommand<string>(['GET', WORKSPACE_DATA_KEY]);
            rows = decodeCompressedRows(rawData);
            dataHydrated = true;
          }
          if (parsedMeta.revision > revision || shouldFetchData) {
            applyMetaToMemory(parsedMeta, rows);
          }
          return;
        }

        // Legacy fallback if remote only has WORKSPACE_KEY
        const rawLegacy = await kvCommand<string>(['GET', WORKSPACE_KEY]);
        if (rawLegacy) {
          const parsed = JSON.parse(rawLegacy) as PersistedWorkspaceSnapshot;
          if (parsed && (parsed.revision > revision || (needData && !dataHydrated))) {
            applyMetaToMemory(parsed, Array.isArray(parsed.datasetRows) ? parsed.datasetRows : []);
            dataHydrated = true;
          }
        }
        return;
      }

      if (!hydratedOnce) {
        const diskSnapshot = await readSnapshotFromDisk();
        if (diskSnapshot) {
          applyMetaToMemory(diskSnapshot, Array.isArray(diskSnapshot.datasetRows) ? diskSnapshot.datasetRows : []);
        }
        hydratedOnce = true;
        dataHydrated = true;
      }
    } finally {
      hydratePromise = null;
    }
  })();

  await hydratePromise;
}

export async function persistWorkspace(
  actorEmail: string,
  eventType: string,
  options?: { dataChanged?: boolean }
): Promise<WorkspaceBroadcastEvent> {
  if (!adapters) {
    return {
      revision,
      dataRevision,
      updatedAt,
      updatedBy,
      eventType,
      storageMode: activeStorageMode,
      supportsSse: process.env.VERCEL !== '1',
    };
  }

  const dataChanged = Boolean(options?.dataChanged);
  revision += 1;
  if (dataChanged) {
    dataRevision += 1;
  }
  updatedAt = new Date().toISOString();
  updatedBy = actorEmail || 'system';
  lastEvent = eventType;
  hydratedOnce = true;
  if (dataChanged) dataHydrated = true;
  lastKvCheckAt = Date.now();

  const dataState = adapters.exportData();
  const authState = adapters.exportAuth();

  const metaPayload: PersistedWorkspaceMeta = {
    revision,
    dataRevision,
    updatedAt,
    updatedBy,
    lastEvent,
    isCustomDatasetActive: dataState.isCustomDatasetActive,
    activeDatasetLabel: dataState.activeDatasetLabel,
    activeSourceColumns: dataState.activeSourceColumns,
    modelSourceColumnsMap: dataState.modelSourceColumnsMap || {},
    semanticModels: adapters.exportModels(),
    savedViews: dataState.savedViews,
    directoryUsers: authState.directoryUsers,
    auditLogs: authState.auditLogs,
    mailSchedules: adapters.exportMailer(),
    config: sharedConfig,
  };

  const kv = getKvCredentials();
  let wroteToKv = false;
  if (kv) {
    try {
      const serializedMeta = JSON.stringify(metaPayload);
      const kvWrites: Array<Promise<unknown>> = [
        kvCommand(['SET', WORKSPACE_META_KEY, serializedMeta]),
        kvCommand(['SET', WORKSPACE_REV_KEY, String(revision)]),
      ];
      if (dataChanged) {
        kvWrites.push(kvCommand(['SET', WORKSPACE_DATA_KEY, encodeCompressedRows(dataState.datasetRows)]));
      }
      await Promise.all(kvWrites);
      activeStorageMode = 'cloud-kv';
      wroteToKv = true;
    } catch {
      // Fallback safely to disk/memory if cloud KV item size limit is exceeded
    }
  }

  // Skip slow full-dataset /tmp serialization on Vercel when Cloud KV already persisted the state
  if (!(wroteToKv && process.env.VERCEL === '1')) {
    const snapshot: PersistedWorkspaceSnapshot = {
      ...metaPayload,
      datasetRows: dataState.datasetRows,
    };
    await writeSnapshotToDisk(snapshot);
  }

  const eventPayload: WorkspaceBroadcastEvent = {
    revision,
    dataRevision,
    updatedAt,
    updatedBy,
    eventType,
    storageMode: activeStorageMode,
    supportsSse: process.env.VERCEL !== '1',
  };
  emitter.emit('workspace-update', eventPayload);
  return eventPayload;
}

export function getWorkspaceConfig(): WorkspaceConfigPayload {
  return {
    selectedModels: [...sharedConfig.selectedModels],
    selectedColumns: [...sharedConfig.selectedColumns],
    joins: [...sharedConfig.joins],
    formulas: [...sharedConfig.formulas],
    formattingRules: [...sharedConfig.formattingRules],
    liveConnections: [...sharedConfig.liveConnections],
  };
}

export function setWorkspaceConfig(patch: Partial<WorkspaceConfigPayload>): WorkspaceConfigPayload {
  sharedConfig = {
    selectedModels: Array.isArray(patch.selectedModels) ? patch.selectedModels : sharedConfig.selectedModels,
    selectedColumns: Array.isArray(patch.selectedColumns) ? patch.selectedColumns : sharedConfig.selectedColumns,
    joins: Array.isArray(patch.joins) ? patch.joins : sharedConfig.joins,
    formulas: Array.isArray(patch.formulas) ? patch.formulas : sharedConfig.formulas,
    formattingRules: Array.isArray(patch.formattingRules) ? patch.formattingRules : sharedConfig.formattingRules,
    liveConnections: Array.isArray(patch.liveConnections) ? patch.liveConnections : sharedConfig.liveConnections,
  };
  return getWorkspaceConfig();
}

export function clearWorkspaceConfig(): void {
  sharedConfig = {
    selectedModels: [],
    selectedColumns: [],
    joins: [],
    formulas: [],
    formattingRules: [],
    liveConnections: [],
  };
}

export function getWorkspaceMetadata(): WorkspaceBroadcastEvent {
  const kv = getKvCredentials();
  if (kv) activeStorageMode = 'cloud-kv';
  return {
    revision,
    dataRevision,
    updatedAt,
    updatedBy,
    eventType: lastEvent,
    storageMode: activeStorageMode,
    supportsSse: process.env.VERCEL !== '1',
  };
}

export function subscribeWorkspaceEvents(listener: (event: WorkspaceBroadcastEvent) => void): () => void {
  emitter.on('workspace-update', listener);
  return () => {
    emitter.off('workspace-update', listener);
  };
}

