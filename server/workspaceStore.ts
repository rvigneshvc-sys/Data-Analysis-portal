import { EventEmitter } from 'node:events';
import fs from 'node:fs/promises';
import path from 'node:path';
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

export interface PersistedWorkspaceSnapshot {
  revision: number;
  updatedAt: string;
  updatedBy: string;
  lastEvent: string;
  datasetRows: UnifiedFactRow[];
  isCustomDatasetActive: boolean;
  activeDatasetLabel: string;
  activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  semanticModels: SemanticModel[];
  savedViews: SavedDatasetView[];
  directoryUsers: AuthUser[];
  mailSchedules: MailSchedule[];
  auditLogs: AuditLogEntry[];
  config: WorkspaceConfigPayload;
}

export interface WorkspaceBroadcastEvent {
  revision: number;
  updatedAt: string;
  updatedBy: string;
  eventType: string;
  storageMode: WorkspaceStorageMode;
}

export interface StateAdapters {
  exportData: () => {
    datasetRows: UnifiedFactRow[];
    isCustomDatasetActive: boolean;
    activeDatasetLabel: string;
    activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
    savedViews: SavedDatasetView[];
  };
  hydrateData: (state: {
    datasetRows: UnifiedFactRow[];
    isCustomDatasetActive: boolean;
    activeDatasetLabel: string;
    activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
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

const emitter = new EventEmitter();
emitter.setMaxListeners(100);

let adapters: StateAdapters | null = null;
let revision = 0;
let updatedAt = new Date().toISOString();
let updatedBy = 'system';
let lastEvent = 'WORKSPACE_INIT';
let sharedConfig: WorkspaceConfigPayload = { ...DEFAULT_CONFIG };
let hydratedOnce = false;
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

function applySnapshotToMemory(snapshot: PersistedWorkspaceSnapshot): void {
  if (!adapters) return;
  revision = snapshot.revision || 0;
  updatedAt = snapshot.updatedAt || new Date().toISOString();
  updatedBy = snapshot.updatedBy || 'system';
  lastEvent = snapshot.lastEvent || 'HYDRATED';
  sharedConfig = {
    selectedModels: Array.isArray(snapshot.config?.selectedModels) ? snapshot.config.selectedModels : [],
    selectedColumns: Array.isArray(snapshot.config?.selectedColumns) ? snapshot.config.selectedColumns : [],
    joins: Array.isArray(snapshot.config?.joins) ? snapshot.config.joins : [],
    formulas: Array.isArray(snapshot.config?.formulas) ? snapshot.config.formulas : [],
    formattingRules: Array.isArray(snapshot.config?.formattingRules) ? snapshot.config.formattingRules : [],
    liveConnections: Array.isArray(snapshot.config?.liveConnections) ? snapshot.config.liveConnections : [],
  };

  adapters.hydrateData({
    datasetRows: Array.isArray(snapshot.datasetRows) ? snapshot.datasetRows : [],
    isCustomDatasetActive: Boolean(snapshot.isCustomDatasetActive),
    activeDatasetLabel: snapshot.activeDatasetLabel || 'No dataset loaded',
    activeSourceColumns: Array.isArray(snapshot.activeSourceColumns) ? snapshot.activeSourceColumns : [],
    savedViews: Array.isArray(snapshot.savedViews) ? snapshot.savedViews : [],
  });
  adapters.hydrateModels(Array.isArray(snapshot.semanticModels) ? snapshot.semanticModels : []);
  adapters.hydrateAuth({
    directoryUsers: Array.isArray(snapshot.directoryUsers) ? snapshot.directoryUsers : undefined,
    auditLogs: Array.isArray(snapshot.auditLogs) ? snapshot.auditLogs : undefined,
  });
  adapters.hydrateMailer(Array.isArray(snapshot.mailSchedules) ? snapshot.mailSchedules : []);
}

export function registerWorkspaceAdapters(nextAdapters: StateAdapters): void {
  adapters = nextAdapters;
}

export async function ensureWorkspaceHydrated(): Promise<void> {
  if (!adapters) return;

  const kv = getKvCredentials();
  const now = Date.now();

  if (kv) {
    activeStorageMode = 'cloud-kv';
    // Check remote revision at most every 1200ms across serverless instances
    if (hydratedOnce && now - lastKvCheckAt < 1200) {
      return;
    }
  } else if (hydratedOnce) {
    return;
  }

  if (hydratePromise) {
    await hydratePromise;
    return;
  }

  hydratePromise = (async () => {
    try {
      if (kv) {
        lastKvCheckAt = Date.now();
        const remoteRevRaw = await kvCommand<string | number>(['GET', WORKSPACE_REV_KEY]);
        const remoteRev = remoteRevRaw !== null ? Number(remoteRevRaw) : 0;
        if (hydratedOnce && remoteRev <= revision) {
          return;
        }
        const rawSnapshot = await kvCommand<string>(['GET', WORKSPACE_KEY]);
        if (rawSnapshot) {
          const parsed = JSON.parse(rawSnapshot) as PersistedWorkspaceSnapshot;
          if (parsed && (parsed.revision > revision || !hydratedOnce)) {
            applySnapshotToMemory(parsed);
          }
          hydratedOnce = true;
          return;
        }
      }

      if (!hydratedOnce) {
        const diskSnapshot = await readSnapshotFromDisk();
        if (diskSnapshot) {
          applySnapshotToMemory(diskSnapshot);
        }
        hydratedOnce = true;
      }
    } finally {
      hydratePromise = null;
    }
  })();

  await hydratePromise;
}

export async function persistWorkspace(actorEmail: string, eventType: string): Promise<WorkspaceBroadcastEvent> {
  if (!adapters) {
    return {
      revision,
      updatedAt,
      updatedBy,
      eventType,
      storageMode: activeStorageMode,
    };
  }

  revision += 1;
  updatedAt = new Date().toISOString();
  updatedBy = actorEmail || 'system';
  lastEvent = eventType;
  hydratedOnce = true;
  lastKvCheckAt = Date.now();

  const dataState = adapters.exportData();
  const authState = adapters.exportAuth();

  const snapshot: PersistedWorkspaceSnapshot = {
    revision,
    updatedAt,
    updatedBy,
    lastEvent,
    datasetRows: dataState.datasetRows,
    isCustomDatasetActive: dataState.isCustomDatasetActive,
    activeDatasetLabel: dataState.activeDatasetLabel,
    activeSourceColumns: dataState.activeSourceColumns,
    semanticModels: adapters.exportModels(),
    savedViews: dataState.savedViews,
    directoryUsers: authState.directoryUsers,
    auditLogs: authState.auditLogs,
    mailSchedules: adapters.exportMailer(),
    config: sharedConfig,
  };

  const kv = getKvCredentials();
  if (kv) {
    try {
      const serialized = JSON.stringify(snapshot);
      await Promise.all([
        kvCommand(['SET', WORKSPACE_KEY, serialized]),
        kvCommand(['SET', WORKSPACE_REV_KEY, String(revision)]),
      ]);
      activeStorageMode = 'cloud-kv';
    } catch {
      // Fallback safely to disk/memory if cloud KV item size limit is exceeded
    }
  }

  await writeSnapshotToDisk(snapshot);

  const eventPayload: WorkspaceBroadcastEvent = {
    revision,
    updatedAt,
    updatedBy,
    eventType,
    storageMode: activeStorageMode,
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
    updatedAt,
    updatedBy,
    eventType: lastEvent,
    storageMode: activeStorageMode,
  };
}

export function subscribeWorkspaceEvents(listener: (event: WorkspaceBroadcastEvent) => void): () => void {
  emitter.on('workspace-update', listener);
  return () => {
    emitter.off('workspace-update', listener);
  };
}
