import 'dotenv/config';
import express from 'express';
import {
  addDirectoryUser,
  attachAuthUser,
  clearAuditLogs,
  exportAuthState,
  getAuditLogs,
  getDirectoryUsers,
  hydrateAuthState,
  recordAuditLog,
  removeDirectoryUser,
  requireAuth,
  requireRole,
  signSessionToken,
  updateDirectoryUserRole,
  type AuthedRequest,
} from './auth.ts';
import {
  buildArrowIpcBuffer,
  clearAllDatasets,
  computeCharts,
  computeDataProfile,
  computeDeterministicInsights,
  computeKpis,
  computePivot,
  deleteSavedView,
  exportDataEngineState,
  getCascadingOptions,
  getDatasetStatus,
  getSavedViews,
  hydrateDataEngineState,
  ingestUploadedDataset,
  queryGridPage,
  removeDatasetByModel,
  upsertSavedView,
} from './dataEngine.ts';
import { compileFormula } from './formulaEvaluator.ts';
import {
  clearAllSemanticModels,
  executeLivePowerBiDax,
  generateDaxQuery,
  getAllSemanticModels,
  hydrateSemanticModels,
  registerCustomSemanticModel,
  removeSemanticModel,
} from './powerbi.ts';
import {
  buildExcelStyleDax,
  connectWithRawPowerBiToken,
  disconnectDelegatedPowerBi,
  discoverDatasetSchema,
  getDelegatedPowerBiStatus,
  listDatasetsInWorkspace,
  listWorkspaces,
  pollPowerBiDeviceLogin,
  pullRowsFromPowerBiService,
  startPowerBiDeviceLogin,
} from './powerbiDelegated.ts';
import {
  createMailSchedule,
  deleteMailSchedule,
  dispatchScheduleNow,
  getMailSchedules,
  hydrateMailSchedules,
  toggleMailSchedule,
} from './mailer.ts';
import {
  clearWorkspaceConfig,
  ensureWorkspaceHydrated,
  getWorkspaceConfig,
  getWorkspaceMetadata,
  persistWorkspace,
  registerWorkspaceAdapters,
  setWorkspaceConfig,
  subscribeWorkspaceEvents,
} from './workspaceStore.ts';
import { askNaturalLanguageAnalytics, generateAiInsightsWithGemini } from './aiInsights.ts';
import { fetchAndParseRemoteWorkbook } from './liveExcel.ts';
import type {
  AnalyticsFilterState,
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

registerWorkspaceAdapters({
  exportData: exportDataEngineState,
  hydrateData: hydrateDataEngineState,
  exportModels: getAllSemanticModels,
  hydrateModels: hydrateSemanticModels,
  exportAuth: exportAuthState,
  hydrateAuth: hydrateAuthState,
  exportMailer: getMailSchedules,
  hydrateMailer: hydrateMailSchedules,
});

export function createApp() {
  const app = express();

  app.use(express.json({ limit: '50mb' }));
  app.use('/api', (_req, res, next) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    next();
  });
  app.use('/api', async (req, _res, next) => {
    try {
      const p = req.path;
      const metaOnly = p === '/workspace/revision' || p === '/health' || p === '/workspace/events';
      const forceRevCheck =
        p === '/workspace/revision' ||
        p === '/workspace/state' ||
        p === '/workspace/snapshot' ||
        p === '/workspace/restore';
      await ensureWorkspaceHydrated({ metaOnly, forceRevCheck });
      next();
    } catch (err) {
      next(err);
    }
  });
  app.use(attachAuthUser);

  // Healthcheck for Docker, Vercel & Cloud Run
  app.get('/api/health', (_req, res) => {
    const meta = getWorkspaceMetadata();
    res.json({
      status: 'ok',
      timestamp: new Date().toISOString(),
      revision: meta.revision,
      storageMode: meta.storageMode,
      powerBiConfigured: Boolean(process.env.AZURE_CLIENT_ID && process.env.POWERBI_WORKSPACE_ID),
      geminiConfigured: Boolean(process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY !== 'MY_GEMINI_API_KEY'),
    });
  });

  const buildWorkspaceStatePayload = (allowed: string[]) => {
    const meta = getWorkspaceMetadata();
    const hasWildcard = allowed.includes('*');
    const models = getAllSemanticModels().map((m) => ({
      ...m,
      hasAccess: hasWildcard || allowed.includes(m.id),
    }));
    return {
      ...meta,
      datasetStatus: getDatasetStatus(),
      models,
      views: getSavedViews(),
      config: getWorkspaceConfig(),
    };
  };

  // Lightweight revision endpoint for fast serverless polling (~120 bytes)
  app.get('/api/workspace/revision', requireAuth, (_req: AuthedRequest, res) => {
    res.json(getWorkspaceMetadata());
  });

  // Centralized Workspace Sync & Live SSE Broadcast
  app.get('/api/workspace/state', requireAuth, (req: AuthedRequest, res) => {
    res.json(buildWorkspaceStatePayload(req.user!.allowedModels));
  });

  app.put('/api/workspace/config', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    const body = (req.body || {}) as {
      selectedModels?: string[];
      selectedColumns?: SelectedColumnSpec[];
      joins?: DatasetJoinSpec[];
      formulas?: CalculatedField[];
      formattingRules?: ConditionalFormatRule[];
      liveConnections?: LiveXlsxConnection[];
    };
    const nextConfig = setWorkspaceConfig({
      selectedModels: Array.isArray(body.selectedModels) ? body.selectedModels : undefined,
      selectedColumns: Array.isArray(body.selectedColumns) ? body.selectedColumns : undefined,
      joins: Array.isArray(body.joins) ? body.joins : undefined,
      formulas: Array.isArray(body.formulas) ? body.formulas : undefined,
      formattingRules: Array.isArray(body.formattingRules) ? body.formattingRules : undefined,
      liveConnections: Array.isArray(body.liveConnections) ? body.liveConnections : undefined,
    });
    const meta = await persistWorkspace(req.user!.email, 'WORKSPACE_CONFIG_UPDATED');
    res.json({ ...meta, config: nextConfig });
  });

  // Paginated compact columnar snapshot for browser-side resilience on ephemeral serverless runtimes
  app.get('/api/workspace/snapshot', requireAuth, (req: AuthedRequest, res) => {
    const meta = getWorkspaceMetadata();
    const dataState = exportDataEngineState();
    const totalRows = dataState.datasetRows.length;
    const offset = Math.max(0, Number(req.query.offset || 0) || 0);
    const limit = Math.min(5000, Math.max(100, Number(req.query.limit || 4000) || 4000));

    const colSet = new Set<string>();
    for (const row of dataState.datasetRows) {
      for (const k of Object.keys(row)) {
        if (k && k !== '__proto__' && k !== 'constructor' && k !== 'prototype') {
          colSet.add(k);
        }
      }
    }
    const columns = Array.from(colSet);
    const slice = dataState.datasetRows.slice(offset, offset + limit);

    const rowTuples = slice.map((row) => {
      const tuple: unknown[] = new Array(columns.length);
      let lastNonNullIdx = -1;
      for (let i = 0; i < columns.length; i++) {
        const val = (row as Record<string, unknown>)[columns[i]];
        if (val !== undefined && val !== null) {
          tuple[i] = val;
          lastNonNullIdx = i;
        } else {
          tuple[i] = null;
        }
      }
      return lastNonNullIdx >= 0 ? tuple.slice(0, lastNonNullIdx + 1) : [];
    });

    const basePayload = {
      totalRows,
      offset,
      limit,
      hasMore: offset + slice.length < totalRows,
      columns,
      rowTuples,
      revision: meta.revision,
      storageMode: meta.storageMode,
    };

    if (offset === 0) {
      res.json({
        ...basePayload,
        isCustomDatasetActive: dataState.isCustomDatasetActive,
        activeDatasetLabel: dataState.activeDatasetLabel,
        activeSourceColumns: dataState.activeSourceColumns,
        modelSourceColumnsMap: dataState.modelSourceColumnsMap || {},
        savedViews: dataState.savedViews,
        semanticModels: getAllSemanticModels(),
        mailSchedules: getMailSchedules(),
        config: getWorkspaceConfig(),
      });
      return;
    }

    res.json(basePayload);
  });

  // Chunked workspace re-hydration when an ephemeral serverless lambda recycles
  app.post('/api/workspace/restore', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    const body = (req.body || {}) as {
      mode?: 'replace' | 'append-rows';
      columns?: string[];
      rowTuples?: unknown[][];
      isFinalChunk?: boolean;
      isCustomDatasetActive?: boolean;
      activeDatasetLabel?: string;
      activeSourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
      modelSourceColumnsMap?: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
      semanticModels?: SemanticModel[];
      savedViews?: SavedDatasetView[];
      mailSchedules?: MailSchedule[];
      config?: {
        selectedModels?: string[];
        selectedColumns?: SelectedColumnSpec[];
        joins?: DatasetJoinSpec[];
        formulas?: CalculatedField[];
        formattingRules?: ConditionalFormatRule[];
        liveConnections?: LiveXlsxConnection[];
      };
    };

    const mode = body.mode === 'append-rows' ? 'append-rows' : 'replace';
    const currentMeta = getWorkspaceMetadata();
    if (mode === 'replace' && currentMeta.revision > 0 && currentMeta.eventType !== 'WORKSPACE_INIT') {
      res.json({
        restored: false,
        alreadyHydrated: true,
        workspaceState: buildWorkspaceStatePayload(req.user!.allowedModels),
      });
      return;
    }

    const columns = Array.isArray(body.columns)
      ? body.columns.map((c) => String(c || ''))
      : [];
    const rowTuples = Array.isArray(body.rowTuples) ? body.rowTuples : [];

    const decodedRows: UnifiedFactRow[] = [];
    if (columns.length > 0 && rowTuples.length > 0) {
      for (const tuple of rowTuples) {
        if (!Array.isArray(tuple)) continue;
        const obj = Object.create(null) as Record<string, unknown>;
        for (let i = 0; i < columns.length; i++) {
          const colName = columns[i];
          if (!colName || colName === '__proto__' || colName === 'constructor' || colName === 'prototype') {
            continue;
          }
          if (tuple[i] !== undefined && tuple[i] !== null) {
            obj[colName] = tuple[i];
          }
        }
        decodedRows.push(obj as UnifiedFactRow);
      }
    }

    const prevData = exportDataEngineState();
    const nextRows = mode === 'append-rows' ? [...prevData.datasetRows, ...decodedRows] : decodedRows;
    const isFinalChunk = body.isFinalChunk !== false;

    if (!isFinalChunk) {
      hydrateDataEngineState({
        datasetRows: nextRows,
        isCustomDatasetActive: nextRows.length > 0,
        activeDatasetLabel: prevData.activeDatasetLabel,
        activeSourceColumns: prevData.activeSourceColumns,
        modelSourceColumnsMap: prevData.modelSourceColumnsMap,
        savedViews: prevData.savedViews,
      });
      res.json({
        restored: false,
        partial: true,
        rowCount: nextRows.length,
      });
      return;
    }

    hydrateDataEngineState({
      datasetRows: nextRows,
      isCustomDatasetActive:
        typeof body.isCustomDatasetActive === 'boolean' ? body.isCustomDatasetActive : nextRows.length > 0,
      activeDatasetLabel:
        body.activeDatasetLabel ||
        (nextRows.length > 0 ? `Active Workspace (${nextRows.length.toLocaleString()} rows)` : 'No dataset loaded'),
      activeSourceColumns: Array.isArray(body.activeSourceColumns) ? body.activeSourceColumns : [],
      modelSourceColumnsMap:
        body.modelSourceColumnsMap && typeof body.modelSourceColumnsMap === 'object'
          ? body.modelSourceColumnsMap
          : {},
      savedViews: Array.isArray(body.savedViews) ? body.savedViews : [],
    });

    if (Array.isArray(body.semanticModels)) {
      hydrateSemanticModels(body.semanticModels);
    }
    if (Array.isArray(body.mailSchedules)) {
      hydrateMailSchedules(body.mailSchedules);
    }
    if (body.config && typeof body.config === 'object') {
      setWorkspaceConfig({
        selectedModels: Array.isArray(body.config.selectedModels) ? body.config.selectedModels : undefined,
        selectedColumns: Array.isArray(body.config.selectedColumns) ? body.config.selectedColumns : undefined,
        joins: Array.isArray(body.config.joins) ? body.config.joins : undefined,
        formulas: Array.isArray(body.config.formulas) ? body.config.formulas : undefined,
        formattingRules: Array.isArray(body.config.formattingRules) ? body.config.formattingRules : undefined,
        liveConnections: Array.isArray(body.config.liveConnections) ? body.config.liveConnections : undefined,
      });
    }

    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'WORKSPACE_RESTORED',
      resource: 'Serverless Session',
      details: `Re-hydrated ${nextRows.length.toLocaleString()} rows and workspace models after cold container start`,
      status: 'SUCCESS',
    });

    await persistWorkspace(req.user!.email, 'WORKSPACE_RESTORED', { dataChanged: true });

    res.json({
      restored: true,
      workspaceState: buildWorkspaceStatePayload(req.user!.allowedModels),
    });
  });

  app.get('/api/workspace/events', requireAuth, (req: AuthedRequest, res) => {
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders?.();

    const sendEvent = (eventName: string, payload: unknown) => {
      res.write(`event: ${eventName}\ndata: ${JSON.stringify(payload)}\n\n`);
    };

    // Vercel serverless functions cannot hold infinite SSE streams open (causes 504 timeout).
    // Notify the client to rely on centralized revision polling and end the response cleanly.
    if (process.env.VERCEL === '1') {
      sendEvent('serverless', getWorkspaceMetadata());
      res.end();
      return;
    }

    sendEvent('connected', getWorkspaceMetadata());

    const unsubscribe = subscribeWorkspaceEvents((evt) => {
      sendEvent('workspace-updated', evt);
    });

    const heartbeat = setInterval(() => {
      res.write(`: heartbeat ${Date.now()}\n\n`);
    }, 25_000);

    req.on('close', () => {
      clearInterval(heartbeat);
      unsubscribe();
      res.end();
    });
  });

  // Authentication & Enterprise SSO Session Endpoints
  app.get('/api/auth/directory', (_req, res) => {
    res.json({
      entraConfigured: Boolean(process.env.AZURE_TENANT_ID && process.env.AZURE_CLIENT_ID),
      users: getDirectoryUsers(),
    });
  });

  app.post('/api/auth/login', (req, res) => {
    const { userId, email } = (req.body || {}) as { userId?: string; email?: string };
    const users = getDirectoryUsers();
    const user =
      users.find((u) => (userId ? u.id === userId : u.email === email)) || users[0];

    const token = signSessionToken(user);
    recordAuditLog({
      actorEmail: user.email,
      actorRole: user.role,
      action: 'AUTH_LOGIN',
      resource: 'Enterprise SSO Session',
      details: `Issued HMAC-SHA256 Bearer session for role ${user.role}`,
      status: 'SUCCESS',
    });

    res.json({
      token,
      user,
      workspaceState: buildWorkspaceStatePayload(user.allowedModels),
    });
  });

  app.get('/api/auth/me', requireAuth, (req: AuthedRequest, res) => {
    res.json({ user: req.user });
  });

  app.post('/api/auth/users', requireAuth, requireRole(['Admin']), async (req: AuthedRequest, res) => {
    try {
      const { name, email, role } = (req.body || {}) as {
        name?: string;
        email?: string;
        role?: 'Admin' | 'Executive' | 'Analyst' | 'Viewer';
      };
      const created = addDirectoryUser({
        name: String(name || ''),
        email: String(email || ''),
        role: role || 'Admin',
      });
      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'USER_ADDED',
        resource: created.email,
        details: `Added ${created.name} with role ${created.role}`,
        status: 'SUCCESS',
      });
      await persistWorkspace(req.user!.email, 'USER_ADDED');
      res.status(201).json({ user: created });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Unable to add user' });
    }
  });

  app.patch('/api/auth/users/:id/role', requireAuth, requireRole(['Admin']), async (req: AuthedRequest, res) => {
    try {
      const targetId = String(req.params.id);
      const { role } = (req.body || {}) as { role?: 'Admin' | 'Executive' | 'Analyst' | 'Viewer' };
      const updated = updateDirectoryUserRole(targetId, role || 'Viewer');
      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'USER_ROLE_UPDATED',
        resource: updated.email,
        details: `Updated role for ${updated.name} to ${updated.role}`,
        status: 'SUCCESS',
      });
      await persistWorkspace(req.user!.email, 'USER_ROLE_UPDATED');
      res.json({ user: updated });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Unable to update user role' });
    }
  });

  app.delete('/api/auth/users/:id', requireAuth, requireRole(['Admin']), async (req: AuthedRequest, res) => {
    try {
      const targetId = String(req.params.id);
      const target = getDirectoryUsers().find((u) => u.id === targetId);
      const removed = removeDirectoryUser(targetId, req.user!.id);
      if (!removed) {
        res.status(404).json({ error: 'User not found' });
        return;
      }
      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'USER_REMOVED',
        resource: target?.email || targetId,
        details: `Removed user ${target?.name || targetId} from directory`,
        status: 'SUCCESS',
      });
      await persistWorkspace(req.user!.email, 'USER_REMOVED');
      res.json({ deleted: true });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Unable to remove user' });
    }
  });

  // Power BI & Local Semantic Models & DAX Execution
  app.get('/api/powerbi/models', requireAuth, (req: AuthedRequest, res) => {
    const allowed = req.user!.allowedModels;
    const hasWildcard = allowed.includes('*');
    const models = getAllSemanticModels().map((m) => ({
      ...m,
      hasAccess: hasWildcard || allowed.includes(m.id),
    }));
    res.json({ models, datasetStatus: getDatasetStatus() });
  });

  // Zero-Azure Local CSV / Excel / JSON Dataset Ingestion
  app.get('/api/datasets/status', requireAuth, (_req, res) => {
    res.json(getDatasetStatus());
  });

  app.post('/api/datasets/upload', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    const {
      datasetName,
      rows,
      columns,
      rowTuples,
      mode,
      targetModelId,
      sheetName,
      isLiveSync,
      chunkIndex,
      totalChunks,
    } = (req.body || {}) as {
      datasetName?: string;
      rows?: Array<Record<string, unknown>>;
      columns?: string[];
      rowTuples?: unknown[][];
      mode?: 'replace' | 'append' | 'upsert-model' | 'append-model';
      targetModelId?: string;
      sheetName?: string;
      isLiveSync?: boolean;
      chunkIndex?: number;
      totalChunks?: number;
    };

    let decodedRows: Array<Record<string, unknown>> = [];
    if (Array.isArray(columns) && Array.isArray(rowTuples) && columns.length > 0 && rowTuples.length > 0) {
      const safeCols = columns.map((c) => String(c || '')).filter(
        (c) => c && !c.startsWith('_') && c !== '__proto__' && c !== 'constructor' && c !== 'prototype'
      );
      decodedRows = rowTuples.map((tuple) => {
        const obj: Record<string, unknown> = Object.create(null);
        for (let i = 0; i < columns.length; i++) {
          const colName = String(columns[i] || '');
          if (!colName || colName.startsWith('_') || colName === '__proto__' || colName === 'constructor' || colName === 'prototype') {
            continue;
          }
          if (Array.isArray(tuple) && tuple[i] !== undefined && tuple[i] !== null) {
            obj[colName] = tuple[i];
          }
        }
        return obj;
      });
      if (safeCols.length === 0) decodedRows = [];
    } else if (Array.isArray(rows) && rows.length > 0) {
      decodedRows = rows;
    }

    if (!datasetName?.trim() || decodedRows.length === 0) {
      res.status(400).json({ error: 'A dataset name and non-empty rows array are required.' });
      return;
    }

    const cleanName = datasetName.trim().slice(0, 80);
    const modelId = targetModelId?.trim() || `local-upload-${Date.now()}`;
    const isFollowUpChunk = typeof chunkIndex === 'number' && chunkIndex > 0;
    const isFinalChunk =
      typeof totalChunks === 'number' && totalChunks > 1
        ? (chunkIndex ?? 0) >= totalChunks - 1
        : true;

    const effectiveMode: 'replace' | 'append' | 'upsert-model' | 'append-model' = isFollowUpChunk
      ? 'append-model'
      : mode === 'append-model'
        ? 'append-model'
        : targetModelId?.trim()
          ? 'upsert-model'
          : mode === 'append'
            ? 'append'
            : 'replace';

    if (!isFollowUpChunk && effectiveMode === 'replace') {
      clearAllSemanticModels();
    }

    const ingested = ingestUploadedDataset({
      modelId,
      datasetName: cleanName,
      rows: decodedRows,
      mode: effectiveMode,
    });

    if (!isFinalChunk) {
      if (process.env.VERCEL === '1') {
        await persistWorkspace(req.user!.email, 'DATASET_UPLOAD_CHUNK', { dataChanged: true }).catch(() => {});
      }
      res.json({
        modelId,
        chunkIndex: chunkIndex ?? 0,
        partial: true,
        ...ingested,
      });
      return;
    }

    const totalModelRows = ingested.modelRowCount || decodedRows.length;
    const tableName = sheetName?.trim() || cleanName;
    registerCustomSemanticModel({
      id: modelId,
      name: cleanName,
      workspaceId: 'local-duckdb-workspace',
      datasetId: modelId,
      description: `${isLiveSync ? 'Live XLSX watch' : 'Imported file'} (${totalModelRows.toLocaleString()} source rows${sheetName ? ` · Sheet: ${sheetName}` : ''}).`,
      refreshStatus: 'Synced',
      lastRefreshed: new Date().toISOString(),
      estimatedRows: totalModelRows,
      connectionMode: 'parquet-cache',
      tables: [
        {
          id: `tbl-${modelId}`,
          name: tableName,
          rowCount: totalModelRows,
          columns: ingested.sourceColumns.map((c) => ({
            name: c.name,
            dataType: c.dataType,
            isKey: c.name === 'FSN',
            tableName,
            modelId,
          })),
          measures: [],
        },
      ],
      relationships: [],
    });

    const prevCfg = getWorkspaceConfig();
    const newCols: SelectedColumnSpec[] = ingested.sourceColumns.map((c, idx) => ({
      id: `up-${modelId}-${idx}`,
      modelId,
      tableName,
      columnName: c.name,
      alias: c.name,
      dataType: c.dataType,
      format: c.dataType === 'number' ? 'number' : undefined,
    }));

    if (effectiveMode === 'upsert-model' || effectiveMode === 'append-model') {
      const existingModelCols = prevCfg.selectedColumns.filter((c) => c.modelId === modelId);
      const existingColNames = new Set(existingModelCols.map((c) => c.columnName));
      const addedCols = newCols.filter((c) => !existingColNames.has(c.columnName));
      const mergedSelectedCols =
        existingModelCols.length > 0
          ? [
              ...prevCfg.selectedColumns.filter((c) => c.modelId !== modelId || ingested.sourceColumns.some((sc) => sc.name === c.columnName)),
              ...addedCols,
            ]
          : [...prevCfg.selectedColumns, ...newCols];

      setWorkspaceConfig({
        selectedModels: Array.from(new Set([...prevCfg.selectedModels, modelId])),
        selectedColumns: mergedSelectedCols,
      });
    } else {
      setWorkspaceConfig({
        selectedModels: effectiveMode === 'append' ? Array.from(new Set([...prevCfg.selectedModels, modelId])) : [modelId],
        selectedColumns: effectiveMode === 'append' ? [...prevCfg.selectedColumns, ...newCols] : newCols,
        joins: effectiveMode === 'append' ? prevCfg.joins : [],
      });
    }

    const auditAction = isLiveSync ? 'XLSX_LIVE_SYNC' : 'DATASET_UPLOAD';
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: auditAction,
      resource: cleanName,
      details: `${isLiveSync ? 'Live-synced' : 'Ingested'} ${totalModelRows.toLocaleString()} rows (${effectiveMode})`,
      status: 'SUCCESS',
    });

    const meta = await persistWorkspace(req.user!.email, auditAction, { dataChanged: true });

    res.json({
      modelId,
      revision: meta.revision,
      ...ingested,
    });
  });

  // Live Cloud XLSX / Google Sheets / CSV URL Sync (Multi-sheet aware)
  app.post('/api/datasets/live-url/sync', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    try {
      const {
        connectionId,
        name,
        url,
        sheetName,
        sheetNames,
        syncAllSheets,
        sheetModels: reqSheetModels,
        intervalSeconds,
        mode,
        targetModelId,
        previousHash,
        force,
      } = (req.body || {}) as {
        connectionId?: string;
        name?: string;
        url?: string;
        sheetName?: string;
        sheetNames?: string[];
        syncAllSheets?: boolean;
        sheetModels?: Record<string, string>;
        intervalSeconds?: number;
        mode?: 'replace' | 'append';
        targetModelId?: string;
        previousHash?: string;
        force?: boolean;
      };

      if (!url?.trim()) {
        res.status(400).json({ error: 'A valid spreadsheet URL (.xlsx or .csv) is required.' });
        return;
      }

      const prevCfgSnapshot = getWorkspaceConfig();
      const existingConn = connectionId
        ? prevCfgSnapshot.liveConnections.find((c) => c.id === connectionId)
        : undefined;

      const parsedSheetListFromInput = sheetNames && sheetNames.length > 0
        ? sheetNames
        : sheetName && sheetName.includes(',')
          ? sheetName.split(',').map((s) => s.trim()).filter(Boolean)
          : undefined;

      const effectiveSyncAll =
        typeof syncAllSheets === 'boolean'
          ? syncAllSheets
          : parsedSheetListFromInput && parsedSheetListFromInput.length > 0
            ? false
            : sheetName?.trim()
              ? false
              : existingConn?.syncAllSheets ?? true;

      const parsed = await fetchAndParseRemoteWorkbook({
        url,
        sheetName: sheetName?.trim() || undefined,
        sheetNames: parsedSheetListFromInput,
        syncAllSheets: effectiveSyncAll,
      });

      if (!force && previousHash && previousHash === parsed.contentHash) {
        const meta = getWorkspaceMetadata();
        res.json({
          updated: false,
          revision: meta.revision,
          contentHash: parsed.contentHash,
          availableSheets: parsed.availableSheets,
          activeSheet: parsed.activeSheet,
          rowCount: parsed.sheets.reduce((sum, s) => sum + s.rows.length, 0),
        });
        return;
      }

      const baseName = (name?.trim() || existingConn?.name || parsed.activeSheet || 'Live Cloud Workbook').slice(0, 72);
      const isInitialReplace = !existingConn && !targetModelId && mode !== 'append';
      if (isInitialReplace) {
        clearAllSemanticModels();
      }

      const knownSheetModels: Record<string, string> = {
        ...(existingConn?.sheetModels || {}),
        ...(reqSheetModels || {}),
      };

      const nextSheetModels: Record<string, string> = {};
      const nextSheetRowCounts: Record<string, number> = {};
      const activeSheetNames = new Set(parsed.sheets.map((s) => s.name));

      // Remove models for sheets that were previously tracked by this connection but are now excluded/deleted
      const staleModelIds: string[] = [];
      for (const [oldSheet, oldModelId] of Object.entries(knownSheetModels)) {
        if (!activeSheetNames.has(oldSheet)) {
          staleModelIds.push(oldModelId);
          removeSemanticModel(oldModelId);
          removeDatasetByModel(oldModelId);
        }
      }

      const baseTs = Date.now();
      const createdModelIds: string[] = [];
      const createdColumns: SelectedColumnSpec[] = [];
      const multiSheetMode = parsed.sheets.length > 1 || parsed.availableSheets.length > 1;
      let totalSyncedRows = 0;
      let lastIngested: ReturnType<typeof ingestUploadedDataset> | undefined;

      for (let idx = 0; idx < parsed.sheets.length; idx++) {
        const sheet = parsed.sheets[idx];
        const safeSlug = sheet.name.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 20) || `s${idx}`;
        const sheetModelId =
          knownSheetModels[sheet.name] ||
          (parsed.sheets.length === 1 && targetModelId?.trim()
            ? targetModelId.trim()
            : `live-xlsx-${baseTs}-${idx}-${safeSlug}`);

        nextSheetModels[sheet.name] = sheetModelId;
        nextSheetRowCounts[sheet.name] = sheet.rows.length;
        totalSyncedRows += sheet.rows.length;
        createdModelIds.push(sheetModelId);

        const modelDisplayName = multiSheetMode
          ? `${baseName} · ${sheet.name}`.slice(0, 80)
          : baseName.slice(0, 80);

        const sheetMode: 'replace' | 'append' | 'upsert-model' =
          idx === 0 && isInitialReplace ? 'replace' : 'upsert-model';

        const ingested = ingestUploadedDataset({
          modelId: sheetModelId,
          datasetName: modelDisplayName,
          rows: sheet.rows,
          mode: sheetMode,
        });
        lastIngested = ingested;

        registerCustomSemanticModel({
          id: sheetModelId,
          name: modelDisplayName,
          workspaceId: 'cloud-xlsx-live',
          datasetId: sheetModelId,
          description: `Live Cloud XLSX (${sheet.rows.length.toLocaleString()} rows · Sheet: ${sheet.name}).`,
          refreshStatus: 'Synced',
          lastRefreshed: new Date().toISOString(),
          estimatedRows: sheet.rows.length,
          connectionMode: 'parquet-cache',
          tables: [
            {
              id: `tbl-${sheetModelId}`,
              name: sheet.name,
              rowCount: sheet.rows.length,
              columns: ingested.sourceColumns.map((c) => ({
                name: c.name,
                dataType: c.dataType,
                isKey: c.name === 'FSN',
                tableName: sheet.name,
                modelId: sheetModelId,
              })),
              measures: [],
            },
          ],
          relationships: [],
        });

        ingested.sourceColumns.forEach((c, cIdx) => {
          createdColumns.push({
            id: `live-${sheetModelId}-${cIdx}`,
            modelId: sheetModelId,
            tableName: sheet.name,
            columnName: c.name,
            alias: c.name,
            dataType: c.dataType,
            format: c.dataType === 'number' ? 'number' : undefined,
          });
        });
      }

      const prevCfg = getWorkspaceConfig();
      const staleSet = new Set(staleModelIds);
      const createdSet = new Set(createdModelIds);

      const baseModels = isInitialReplace
        ? []
        : prevCfg.selectedModels.filter((m) => !staleSet.has(m));
      const nextSelectedModels = Array.from(new Set([...baseModels, ...createdModelIds]));

      const retainedColumns = isInitialReplace
        ? []
        : prevCfg.selectedColumns.filter((c) => {
            if (staleSet.has(c.modelId)) return false;
            if (!createdSet.has(c.modelId)) return true;
            return createdColumns.some(
              (nc) => nc.modelId === c.modelId && nc.columnName === c.columnName
            );
          });
      const addedColumns = createdColumns.filter(
        (nc) => !retainedColumns.some((ec) => ec.modelId === nc.modelId && ec.columnName === nc.columnName)
      );
      const nextSelectedColumns = [...retainedColumns, ...addedColumns];

      const primaryModelId = createdModelIds[0];
      const connId = connectionId || `conn-url-${baseTs}`;
      const selectedSheetNames = parsed.sheets.map((s) => s.name);

      const updatedConn: LiveXlsxConnection = {
        id: connId,
        name: baseName,
        sourceType: 'cloud-url',
        modelId: primaryModelId,
        sheetName: parsed.activeSheet,
        availableSheets: parsed.availableSheets,
        selectedSheets: selectedSheetNames,
        syncAllSheets: effectiveSyncAll,
        sheetModels: nextSheetModels,
        sheetRowCounts: nextSheetRowCounts,
        url: parsed.normalizedUrl,
        intervalSeconds: Math.max(10, Math.min(3600, Number(intervalSeconds || existingConn?.intervalSeconds || 30))),
        mode: mode === 'append' ? 'append' : 'replace',
        enabled: existingConn ? existingConn.enabled : true,
        status: 'watching',
        lastHash: parsed.contentHash,
        lastSyncedAt: new Date().toISOString(),
        lastRowCount: totalSyncedRows,
        lastError: undefined,
        createdBy: existingConn?.createdBy || req.user!.email,
      };

      const nextConnections = [
        ...prevCfg.liveConnections.filter((c) => c.id !== connId),
        updatedConn,
      ];

      setWorkspaceConfig({
        selectedModels: nextSelectedModels,
        selectedColumns: nextSelectedColumns,
        joins: isInitialReplace ? [] : prevCfg.joins.filter((j) => !staleSet.has(j.leftModelId) && !staleSet.has(j.rightModelId)),
        liveConnections: nextConnections,
      });

      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'XLSX_LIVE_URL_SYNC',
        resource: baseName,
        details: `Synced ${totalSyncedRows.toLocaleString()} rows across ${selectedSheetNames.length} sheet(s): ${selectedSheetNames.join(', ')}`,
        status: 'SUCCESS',
      });

      const meta = await persistWorkspace(req.user!.email, 'XLSX_LIVE_URL_SYNC', { dataChanged: true });

      res.json({
        updated: true,
        connection: updatedConn,
        modelId: primaryModelId,
        modelIds: createdModelIds,
        revision: meta.revision,
        rowCount: lastIngested?.rowCount ?? totalSyncedRows,
        columns: lastIngested?.columns ?? [],
        sourceColumns: lastIngested?.sourceColumns ?? [],
        datasetLabel: lastIngested?.datasetLabel ?? baseName,
        sheetsSummary: parsed.sheets.map((s) => ({
          name: s.name,
          modelId: nextSheetModels[s.name],
          rowCount: s.rows.length,
        })),
      });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Live URL sync failed' });
    }
  });

  const handleClearDatasets = async (req: AuthedRequest, res: express.Response) => {
    const cleared = clearAllDatasets();
    clearAllSemanticModels();
    clearWorkspaceConfig();
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'DATASET_CLEARED',
      resource: 'All Datasets & Models',
      details: 'Cleared all active rows, semantic models, and saved views',
      status: 'SUCCESS',
    });
    const meta = await persistWorkspace(req.user!.email, 'DATASET_CLEARED', { dataChanged: true });
    res.json({ ...cleared, revision: meta.revision });
  };

  app.post('/api/datasets/clear', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), handleClearDatasets);
  app.delete('/api/datasets', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), handleClearDatasets);

  app.delete('/api/datasets/models/:modelId', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    const modelId = String(req.params.modelId);
    const prevRowCount = getDatasetStatus().rowCount;
    const removedModel = removeSemanticModel(modelId);
    const remaining = removeDatasetByModel(modelId);
    if (!removedModel && remaining.rowCount === prevRowCount) {
      res.status(404).json({ error: 'Model not found' });
      return;
    }
    const prevCfg = getWorkspaceConfig();
    const nextLiveConnections: LiveXlsxConnection[] = [];
    for (const conn of prevCfg.liveConnections) {
      const sheetModels = conn.sheetModels ? { ...conn.sheetModels } : {};
      const matchedSheet = Object.entries(sheetModels).find(([, mId]) => mId === modelId)?.[0];
      if (!matchedSheet && conn.modelId !== modelId) {
        nextLiveConnections.push(conn);
        continue;
      }
      if (matchedSheet) {
        delete sheetModels[matchedSheet];
        const remainingSheets = Object.keys(sheetModels);
        if (remainingSheets.length > 0) {
          const nextRowCounts = { ...(conn.sheetRowCounts || {}) };
          delete nextRowCounts[matchedSheet];
          nextLiveConnections.push({
            ...conn,
            modelId: sheetModels[remainingSheets[0]],
            sheetName: remainingSheets[0],
            selectedSheets: remainingSheets,
            syncAllSheets: false,
            sheetModels,
            sheetRowCounts: nextRowCounts,
            lastRowCount: Object.values(nextRowCounts).reduce((sum, n) => sum + n, 0),
          });
        }
      }
    }

    setWorkspaceConfig({
      selectedModels: prevCfg.selectedModels.filter((m) => m !== modelId),
      selectedColumns: prevCfg.selectedColumns.filter((c) => c.modelId !== modelId),
      joins: prevCfg.joins.filter((j) => j.leftModelId !== modelId && j.rightModelId !== modelId),
      liveConnections: nextLiveConnections,
    });
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'MODEL_REMOVED',
      resource: modelId,
      details: `Removed model and purged its rows (${remaining.rowCount.toLocaleString()} rows remaining)`,
      status: 'SUCCESS',
    });
    const meta = await persistWorkspace(req.user!.email, 'MODEL_REMOVED', { dataChanged: true });
    res.json({ removed: true, revision: meta.revision, ...remaining });
  });

  // Excel-style Power BI Service Delegated Connector (No Azure Portal / App Registration required)
  app.get('/api/powerbi/service/status', requireAuth, (req: AuthedRequest, res) => {
    res.json(getDelegatedPowerBiStatus(req.user!.id));
  });

  app.post('/api/powerbi/service/disconnect', requireAuth, (req: AuthedRequest, res) => {
    disconnectDelegatedPowerBi(req.user!.id);
    res.json({ connected: false });
  });

  app.post('/api/powerbi/service/device-code/start', requireAuth, async (req: AuthedRequest, res) => {
    try {
      const flow = await startPowerBiDeviceLogin(req.user!.id);
      res.json(flow);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Device login initiation failed' });
    }
  });

  app.post('/api/powerbi/service/device-code/poll', requireAuth, async (req: AuthedRequest, res) => {
    try {
      const { flowId } = (req.body || {}) as { flowId?: string };
      if (!flowId) {
        res.status(400).json({ error: 'flowId is required' });
        return;
      }
      const result = await pollPowerBiDeviceLogin(flowId, req.user!.id);
      if (result.status === 'connected') {
        recordAuditLog({
          actorEmail: req.user!.email,
          actorRole: req.user!.role,
          action: 'POWERBI_SIGNIN',
          resource: 'Power BI Service',
          details: `Connected Power BI account (${result.accountEmail || 'Microsoft Work Account'})`,
          status: 'SUCCESS',
        });
      }
      res.json(result);
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Device login polling failed' });
    }
  });

  app.post('/api/powerbi/service/connect-token', requireAuth, async (req: AuthedRequest, res) => {
    try {
      const { token } = (req.body || {}) as { token?: string };
      const result = await connectWithRawPowerBiToken(req.user!.id, token || '');
      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'POWERBI_SIGNIN',
        resource: 'Power BI Service',
        details: `Connected Power BI Service via user session token (${result.accountEmail || 'User'})`,
        status: 'SUCCESS',
      });
      res.json(result);
    } catch (err) {
      res.status(401).json({ error: err instanceof Error ? err.message : 'Invalid Power BI token' });
    }
  });

  app.get('/api/powerbi/service/workspaces', requireAuth, async (req: AuthedRequest, res) => {
    try {
      const workspaces = await listWorkspaces(req.user!.id);
      res.json({ workspaces });
    } catch (err) {
      res.status(401).json({ error: err instanceof Error ? err.message : 'Unable to list Power BI workspaces' });
    }
  });

  app.get('/api/powerbi/service/workspaces/:workspaceId/datasets', requireAuth, async (req: AuthedRequest, res) => {
    try {
      const datasets = await listDatasetsInWorkspace(req.user!.id, String(req.params.workspaceId));
      res.json({ datasets });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Unable to list datasets' });
    }
  });

  app.get('/api/powerbi/service/workspaces/:workspaceId/datasets/:datasetId/schema', requireAuth, async (req: AuthedRequest, res) => {
    try {
      const schema = await discoverDatasetSchema(
        req.user!.id,
        String(req.params.workspaceId),
        String(req.params.datasetId)
      );
      res.json(schema);
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Schema discovery failed' });
    }
  });

  app.post('/api/powerbi/service/pull', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    try {
      const { workspaceId, datasetId, datasetName, tableName, columns, measures, customDax, topN, mode } = (req.body || {}) as {
        workspaceId?: string;
        datasetId?: string;
        datasetName?: string;
        tableName?: string;
        columns?: Array<{ tableName: string; name: string }>;
        measures?: string[];
        customDax?: string;
        topN?: number;
        mode?: 'replace' | 'append';
      };

      if (!workspaceId || !datasetId) {
        res.status(400).json({ error: 'workspaceId and datasetId are required.' });
        return;
      }

      const daxQuery =
        customDax?.trim() ||
        buildExcelStyleDax({
          tableName: tableName || 'Table',
          columns: columns || [],
          measures: measures || [],
          topN: topN || 10_000,
        });

      const rows = await pullRowsFromPowerBiService({
        userId: req.user!.id,
        workspaceId,
        datasetId,
        daxQuery,
      });

      if (!rows.length) {
        res.json({
          rowCount: 0,
          sourceColumns: [],
          daxQuery,
          previewRows: [],
          message: 'Query returned 0 rows from Power BI Service.',
        });
        return;
      }

      const cleanName = (datasetName || tableName || 'Power BI Dataset').slice(0, 80);
      const modelId = `pbi-service-${datasetId.slice(0, 12)}`;
      if (mode !== 'append') {
        clearAllSemanticModels();
      }

      const ingested = ingestUploadedDataset({
        modelId,
        datasetName: cleanName,
        rows,
        mode: mode === 'append' ? 'append' : 'replace',
      });

      registerCustomSemanticModel({
        id: modelId,
        name: cleanName,
        workspaceId,
        datasetId,
        description: `Live pull from Power BI Service (${rows.length.toLocaleString()} rows).`,
        refreshStatus: 'Synced',
        lastRefreshed: new Date().toISOString(),
        estimatedRows: rows.length,
        connectionMode: 'powerbi-live',
        tables: [
          {
            id: `tbl-${modelId}`,
            name: tableName || cleanName,
            rowCount: rows.length,
            columns: ingested.sourceColumns.map((c) => ({
              name: c.name,
              dataType: c.dataType,
              tableName: tableName || cleanName,
              modelId,
            })),
            measures: (measures || []).map((m) => ({
              name: m,
              daxExpression: `[${m}]`,
              dataType: 'number',
            })),
          },
        ],
        relationships: [],
      });

      const prevCfg = getWorkspaceConfig();
      const newCols: SelectedColumnSpec[] = ingested.sourceColumns.map((c, idx) => ({
        id: `pbi-col-${modelId}-${idx}`,
        modelId,
        tableName: tableName || cleanName,
        columnName: c.name,
        alias: c.name,
        dataType: c.dataType,
        format: c.dataType === 'number' ? 'number' : undefined,
      }));
      setWorkspaceConfig({
        selectedModels: mode === 'append' ? Array.from(new Set([...prevCfg.selectedModels, modelId])) : [modelId],
        selectedColumns: mode === 'append' ? [...prevCfg.selectedColumns, ...newCols] : newCols,
        joins: mode === 'append' ? prevCfg.joins : [],
      });

      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'POWERBI_PULL',
        resource: cleanName,
        details: `Pulled ${rows.length.toLocaleString()} rows from Power BI Service (${ingested.sourceColumns.length} columns)`,
        status: 'SUCCESS',
      });

      const meta = await persistWorkspace(req.user!.email, 'POWERBI_PULL', { dataChanged: true });

      res.json({
        modelId,
        revision: meta.revision,
        daxQuery,
        previewRows: rows.slice(0, 20),
        ...ingested,
      });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Power BI data pull failed' });
    }
  });

  app.post('/api/powerbi/generate-dax', requireAuth, (req: AuthedRequest, res) => {
    const { columns, filters, joins, topN } = (req.body || {}) as {
      columns?: SelectedColumnSpec[];
      filters?: Partial<AnalyticsFilterState>;
      joins?: DatasetJoinSpec[];
      topN?: number;
    };
    const dax = generateDaxQuery(columns || [], filters, joins, topN || 1000);
    res.json({ dax });
  });

  app.post('/api/powerbi/execute-dax', requireAuth, async (req: AuthedRequest, res) => {
    try {
      const { datasetId, modelId, columns, filters, joins, customDax } = (req.body || {}) as {
        datasetId?: string;
        modelId?: string;
        columns?: SelectedColumnSpec[];
        filters?: Partial<AnalyticsFilterState>;
        joins?: DatasetJoinSpec[];
        customDax?: string;
      };

      const targetModelId = modelId || getAllSemanticModels()[0]?.id || 'workspace-dataset';
      const allowed = req.user!.allowedModels;
      if (!allowed.includes('*') && !allowed.includes(targetModelId)) {
        recordAuditLog({
          actorEmail: req.user!.email,
          actorRole: req.user!.role,
          action: 'DAX_EXECUTE',
          resource: targetModelId,
          details: `Blocked DAX query on restricted model ${targetModelId}`,
          status: 'DENIED',
        });
        res.status(403).json({ error: `Role ${req.user!.role} does not have permission for model ${targetModelId}.` });
        return;
      }

      const dax = customDax?.trim() || generateDaxQuery(columns || [], filters, joins, 500);
      const liveResult = await executeLivePowerBiDax(datasetId || targetModelId, dax);
      const gridFallback = queryGridPage({
        filters: filters || {},
        page: 1,
        pageSize: 100,
        selectedColumns: columns,
        joins,
      });

      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'DAX_EXECUTE',
        resource: targetModelId,
        details: `Executed SELECTCOLUMNS query (${liveResult.mode})`,
        status: 'SUCCESS',
      });

      res.json({
        dax,
        mode: liveResult.mode,
        liveExecuted: liveResult.executed,
        message: liveResult.executed ? 'Executed against live Power BI Execute Queries REST API' : liveResult.message,
        previewRows: gridFallback.rows,
        totalRows: gridFallback.totalRows,
        queryTimeMs: gridFallback.queryTimeMs,
      });
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'DAX execution failed' });
    }
  });

  // Saved Cross-Model Views
  app.get('/api/views', requireAuth, (_req, res) => {
    res.json({ views: getSavedViews() });
  });

  app.post('/api/views', requireAuth, requireRole(['Admin', 'Analyst', 'Executive']), async (req: AuthedRequest, res) => {
    const body = req.body as SavedDatasetView;
    if (!body?.name || !Array.isArray(body.columns)) {
      res.status(400).json({ error: 'View name and columns are required.' });
      return;
    }
    const saved = upsertSavedView({
      ...body,
      id: body.id || `view-${Date.now()}`,
      createdBy: req.user!.email,
      updatedAt: new Date().toISOString(),
    });
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'VIEW_SAVED',
      resource: saved.name,
      details: `Saved cross-model view with ${saved.columns.length} columns and ${saved.joins.length} joins`,
      status: 'SUCCESS',
    });
    await persistWorkspace(req.user!.email, 'VIEW_SAVED');
    res.json({ view: saved });
  });

  app.delete('/api/views/:id', requireAuth, requireRole(['Admin', 'Analyst', 'Executive']), async (req: AuthedRequest, res) => {
    const id = String(req.params.id);
    const removed = deleteSavedView(id);
    if (!removed) {
      res.status(404).json({ error: 'View not found' });
      return;
    }
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'VIEW_DELETED',
      resource: id,
      details: 'Deleted saved dataset view',
      status: 'SUCCESS',
    });
    await persistWorkspace(req.user!.email, 'VIEW_DELETED');
    res.json({ deleted: true });
  });

  // Excel Formula Validation
  app.post('/api/formula/validate', requireAuth, (req, res) => {
    const { expression, availableColumns } = (req.body || {}) as {
      expression?: string;
      availableColumns?: string[];
    };
    const colSet = availableColumns?.length ? new Set(availableColumns) : undefined;
    const compiled = compileFormula(expression || '', colSet);
    res.json({
      valid: compiled.valid,
      dependencies: compiled.dependencies,
      error: compiled.error,
    });
  });

  // High-Performance Analytics Query Endpoints
  app.post('/api/analytics/summary', requireAuth, (req, res) => {
    const filters = (req.body?.filters || {}) as Partial<AnalyticsFilterState>;
    const kpis = computeKpis(filters);
    const charts = computeCharts(filters);
    const cascading = getCascadingOptions(filters);
    const insights = computeDeterministicInsights(filters);
    const { rowCount: datasetRowCount } = getDatasetStatus();
    res.json({ kpis, charts, cascading, insights, datasetRowCount });
  });

  app.post('/api/analytics/pivot', requireAuth, (req, res) => {
    const { filters, rowField, colField, valueField, formulas, joins } = (req.body || {}) as {
      filters?: Partial<AnalyticsFilterState>;
      rowField?: string;
      colField?: string;
      valueField?: string;
      formulas?: CalculatedField[];
      joins?: DatasetJoinSpec[];
    };
    const pivot = computePivot(
      filters || {},
      rowField || 'City',
      colField || 'Month',
      valueField || 'Loss Value',
      formulas,
      joins
    );
    res.json(pivot);
  });

  app.post('/api/analytics/grid', requireAuth, (req, res) => {
    const { filters, page, pageSize, sortBy, sortDir, selectedColumns, formulas, joins, groupBy } = (req.body || {}) as {
      filters?: Partial<AnalyticsFilterState>;
      page?: number;
      pageSize?: number;
      sortBy?: string;
      sortDir?: 'asc' | 'desc';
      selectedColumns?: SelectedColumnSpec[];
      formulas?: CalculatedField[];
      joins?: DatasetJoinSpec[];
      groupBy?: string[];
    };
    const result = queryGridPage({
      filters: filters || {},
      page: page || 1,
      pageSize: pageSize || 100,
      sortBy,
      sortDir,
      selectedColumns,
      formulas,
      joins,
      groupBy,
    });
    res.json(result);
  });

  app.post('/api/analytics/profile', requireAuth, (req, res) => {
    const filters = (req.body?.filters || {}) as Partial<AnalyticsFilterState>;
    const profile = computeDataProfile(filters);
    res.json(profile);
  });

  // Apache Arrow IPC Binary Stream Endpoint for DuckDB-WASM
  app.post('/api/analytics/arrow', requireAuth, (req, res) => {
    const { filters, limit, joins } = (req.body || {}) as {
      filters?: Partial<AnalyticsFilterState>;
      limit?: number;
      joins?: DatasetJoinSpec[];
    };
    const safeLimit = Math.min(40_000, Math.max(1000, Number(limit || 25_000)));
    const ipcBytes = buildArrowIpcBuffer(filters || {}, safeLimit, joins);
    res.setHeader('Content-Type', 'application/vnd.apache.arrow.stream');
    res.setHeader('X-Arrow-Rows', String(safeLimit));
    res.send(Buffer.from(ipcBytes));
  });

  // AI Insight Layer (Gemini 4 Hydrogen + Statistical Fallback)
  app.post('/api/ai/insights', requireAuth, async (req, res) => {
    try {
      const filters = (req.body?.filters || {}) as Partial<AnalyticsFilterState>;
      const result = await generateAiInsightsWithGemini(filters);
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Failed to generate AI insights' });
    }
  });

  app.post('/api/ai/ask', requireAuth, async (req, res) => {
    try {
      const { question, filters } = (req.body || {}) as {
        question?: string;
        filters?: Partial<AnalyticsFilterState>;
      };
      if (!question?.trim()) {
        res.status(400).json({ error: 'Question is required.' });
        return;
      }
      const result = await askNaturalLanguageAnalytics(question.trim(), filters || {});
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'NL query failed' });
    }
  });

  // Auto-Mailer Scheduler Endpoints
  app.get('/api/mailer/schedules', requireAuth, (_req, res) => {
    res.json({ schedules: getMailSchedules() });
  });

  app.post('/api/mailer/schedules', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    const body = req.body as {
      name: string;
      frequency: 'Daily' | 'Weekly' | 'Monthly';
      format: 'HTML' | 'CSV' | 'Excel';
      provider: 'Gmail' | 'SMTP' | 'Outlook';
      recipients: string[];
      viewId: string;
    };
    if (!body?.name || !body.recipients?.length) {
      res.status(400).json({ error: 'Schedule name and at least one recipient are required.' });
      return;
    }
    const created = createMailSchedule({
      name: body.name,
      frequency: body.frequency || 'Daily',
      format: body.format || 'HTML',
      provider: body.provider || 'Outlook',
      recipients: body.recipients,
      viewId: body.viewId || 'view-exec-loss-recovery',
      enabled: true,
    });
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'MAILER_CREATED',
      resource: created.name,
      details: `${created.frequency} ${created.format} via ${created.provider}`,
      status: 'SUCCESS',
    });
    await persistWorkspace(req.user!.email, 'MAILER_CREATED');
    res.json({ schedule: created });
  });

  app.post('/api/mailer/schedules/:id/toggle', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    const updated = toggleMailSchedule(String(req.params.id));
    if (!updated) {
      res.status(404).json({ error: 'Schedule not found' });
      return;
    }
    await persistWorkspace(req.user!.email, 'MAILER_TOGGLED');
    res.json({ schedule: updated });
  });

  app.delete('/api/mailer/schedules/:id', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    const id = String(req.params.id);
    const deleted = deleteMailSchedule(id);
    if (!deleted) {
      res.status(404).json({ error: 'Schedule not found' });
      return;
    }
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'MAILER_DELETED',
      resource: id,
      details: 'Deleted report schedule',
      status: 'SUCCESS',
    });
    await persistWorkspace(req.user!.email, 'MAILER_DELETED');
    res.json({ deleted: true });
  });

  app.post('/api/mailer/schedules/:id/run', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    try {
      const result = await dispatchScheduleNow(String(req.params.id));
      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'MAILER_DISPATCH',
        resource: String(req.params.id),
        details: result.message,
        status: 'SUCCESS',
      });
      await persistWorkspace(req.user!.email, 'MAILER_DISPATCH');
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Mail dispatch failed' });
    }
  });

  // Governance & Audit Logs
  app.get('/api/audit/logs', requireAuth, (req: AuthedRequest, res) => {
    if (req.user!.role === 'Viewer') {
      res.status(403).json({ error: 'Audit logs require Analyst, Executive, or Admin role.' });
      return;
    }
    res.json({ logs: getAuditLogs() });
  });

  app.delete('/api/audit/logs', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), async (req: AuthedRequest, res) => {
    clearAuditLogs();
    await persistWorkspace(req.user!.email, 'AUDIT_CLEARED');
    res.json({ cleared: true });
  });

  // Never allow unmatched /api/* requests to fall through to SPA index.html
  app.use('/api', (req, res) => {
    res.status(404).json({ error: `API endpoint not found: ${req.method} ${req.originalUrl}` });
  });

  // Global JSON error handler so server errors (including 413 payload limits) never return HTML
  app.use((err: unknown, _req: express.Request, res: express.Response, _next: express.NextFunction) => {
    const errObj = err as { status?: number; statusCode?: number; message?: string };
    const status = typeof errObj?.status === 'number'
      ? errObj.status
      : typeof errObj?.statusCode === 'number'
        ? errObj.statusCode
        : 500;
    const message = err instanceof Error ? err.message : 'Internal server error';
    if (!res.headersSent) {
      res.status(status).json({ error: message });
    }
  });

  return app;
}
