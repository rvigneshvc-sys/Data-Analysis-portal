import 'dotenv/config';
import express from 'express';
import {
  addDirectoryUser,
  attachAuthUser,
  clearAuditLogs,
  getAuditLogs,
  getDirectoryUsers,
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
  computeDeterministicInsights,
  computeKpis,
  computePivot,
  deleteSavedView,
  getCascadingOptions,
  getDatasetStatus,
  getSavedViews,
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
  toggleMailSchedule,
} from './mailer.ts';
import { askNaturalLanguageAnalytics, generateAiInsightsWithGemini } from './aiInsights.ts';
import type {
  AnalyticsFilterState,
  CalculatedField,
  DatasetJoinSpec,
  SavedDatasetView,
  SelectedColumnSpec,
} from '../src/types/analytics.ts';

export function createApp() {
  const app = express();

  app.use(express.json({ limit: '15mb' }));
  app.use('/api', (_req, res, next) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    next();
  });
  app.use(attachAuthUser);

  // Healthcheck for Docker, Vercel & Cloud Run
  app.get('/api/health', (_req, res) => {
    res.json({
      status: 'ok',
      timestamp: new Date().toISOString(),
      powerBiConfigured: Boolean(process.env.AZURE_CLIENT_ID && process.env.POWERBI_WORKSPACE_ID),
      geminiConfigured: Boolean(process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY !== 'MY_GEMINI_API_KEY'),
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

    res.json({ token, user });
  });

  app.get('/api/auth/me', requireAuth, (req: AuthedRequest, res) => {
    res.json({ user: req.user });
  });

  app.post('/api/auth/users', requireAuth, requireRole(['Admin']), (req: AuthedRequest, res) => {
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
      res.status(201).json({ user: created });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Unable to add user' });
    }
  });

  app.patch('/api/auth/users/:id/role', requireAuth, requireRole(['Admin']), (req: AuthedRequest, res) => {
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
      res.json({ user: updated });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Unable to update user role' });
    }
  });

  app.delete('/api/auth/users/:id', requireAuth, requireRole(['Admin']), (req: AuthedRequest, res) => {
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

  app.post('/api/datasets/upload', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), (req: AuthedRequest, res) => {
    const { datasetName, rows, mode } = (req.body || {}) as {
      datasetName?: string;
      rows?: Array<Record<string, unknown>>;
      mode?: 'replace' | 'append';
    };

    if (!datasetName?.trim() || !Array.isArray(rows) || rows.length === 0) {
      res.status(400).json({ error: 'A dataset name and non-empty rows array are required.' });
      return;
    }

    const cleanName = datasetName.trim().slice(0, 80);
    const modelId = `local-upload-${Date.now()}`;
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
      workspaceId: 'local-duckdb-workspace',
      datasetId: modelId,
      description: `Imported file (${rows.length.toLocaleString()} source rows).`,
      refreshStatus: 'Cached',
      lastRefreshed: new Date().toISOString(),
      estimatedRows: rows.length,
      connectionMode: 'parquet-cache',
      tables: [
        {
          id: `tbl-${modelId}`,
          name: cleanName,
          rowCount: rows.length,
          columns: ingested.sourceColumns.map((c) => ({
            name: c.name,
            dataType: c.dataType,
            isKey: c.name === 'FSN',
            tableName: cleanName,
            modelId,
          })),
          measures: [],
        },
      ],
      relationships: [],
    });

    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'DATASET_UPLOAD',
      resource: cleanName,
      details: `Ingested ${rows.length.toLocaleString()} rows (${mode || 'replace'})`,
      status: 'SUCCESS',
    });

    res.json({
      modelId,
      ...ingested,
    });
  });

  const handleClearDatasets = (req: AuthedRequest, res: express.Response) => {
    const cleared = clearAllDatasets();
    clearAllSemanticModels();
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'DATASET_CLEARED',
      resource: 'All Datasets & Models',
      details: 'Cleared all active rows, semantic models, and saved views',
      status: 'SUCCESS',
    });
    res.json(cleared);
  };

  app.post('/api/datasets/clear', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), handleClearDatasets);
  app.delete('/api/datasets', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), handleClearDatasets);

  app.delete('/api/datasets/models/:modelId', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), (req: AuthedRequest, res) => {
    const modelId = String(req.params.modelId);
    const prevRowCount = getDatasetStatus().rowCount;
    const removedModel = removeSemanticModel(modelId);
    const remaining = removeDatasetByModel(modelId);
    if (!removedModel && remaining.rowCount === prevRowCount) {
      res.status(404).json({ error: 'Model not found' });
      return;
    }
    recordAuditLog({
      actorEmail: req.user!.email,
      actorRole: req.user!.role,
      action: 'MODEL_REMOVED',
      resource: modelId,
      details: `Removed model and purged its rows (${remaining.rowCount.toLocaleString()} rows remaining)`,
      status: 'SUCCESS',
    });
    res.json({ removed: true, ...remaining });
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

      recordAuditLog({
        actorEmail: req.user!.email,
        actorRole: req.user!.role,
        action: 'POWERBI_PULL',
        resource: cleanName,
        details: `Pulled ${rows.length.toLocaleString()} rows from Power BI Service (${ingested.sourceColumns.length} columns)`,
        status: 'SUCCESS',
      });

      res.json({
        modelId,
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

  app.post('/api/views', requireAuth, requireRole(['Admin', 'Analyst', 'Executive']), (req: AuthedRequest, res) => {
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
    res.json({ view: saved });
  });

  app.delete('/api/views/:id', requireAuth, requireRole(['Admin', 'Analyst', 'Executive']), (req: AuthedRequest, res) => {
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
    res.json({ kpis, charts, cascading, insights });
  });

  app.post('/api/analytics/pivot', requireAuth, (req, res) => {
    const { filters, rowField, colField, valueField } = (req.body || {}) as {
      filters?: Partial<AnalyticsFilterState>;
      rowField?: string;
      colField?: string;
      valueField?: string;
    };
    const pivot = computePivot(filters || {}, rowField || 'City', colField || 'Month', valueField || 'Loss Value');
    res.json(pivot);
  });

  app.post('/api/analytics/grid', requireAuth, (req, res) => {
    const { filters, page, pageSize, sortBy, sortDir, selectedColumns, formulas, joins } = (req.body || {}) as {
      filters?: Partial<AnalyticsFilterState>;
      page?: number;
      pageSize?: number;
      sortBy?: string;
      sortDir?: 'asc' | 'desc';
      selectedColumns?: SelectedColumnSpec[];
      formulas?: CalculatedField[];
      joins?: DatasetJoinSpec[];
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
    });
    res.json(result);
  });

  // Apache Arrow IPC Binary Stream Endpoint for DuckDB-WASM
  app.post('/api/analytics/arrow', requireAuth, (req, res) => {
    const { filters, limit } = (req.body || {}) as {
      filters?: Partial<AnalyticsFilterState>;
      limit?: number;
    };
    const safeLimit = Math.min(40_000, Math.max(1000, Number(limit || 25_000)));
    const ipcBytes = buildArrowIpcBuffer(filters || {}, safeLimit);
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

  app.post('/api/mailer/schedules', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), (req: AuthedRequest, res) => {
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
    res.json({ schedule: created });
  });

  app.post('/api/mailer/schedules/:id/toggle', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), (req, res) => {
    const updated = toggleMailSchedule(String(req.params.id));
    if (!updated) {
      res.status(404).json({ error: 'Schedule not found' });
      return;
    }
    res.json({ schedule: updated });
  });

  app.delete('/api/mailer/schedules/:id', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), (req: AuthedRequest, res) => {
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

  app.delete('/api/audit/logs', requireAuth, requireRole(['Admin', 'Executive', 'Analyst']), (_req, res) => {
    clearAuditLogs();
    res.json({ cleared: true });
  });

  // Never allow unmatched /api/* requests to fall through to SPA index.html
  app.use('/api', (req, res) => {
    res.status(404).json({ error: `API endpoint not found: ${req.method} ${req.originalUrl}` });
  });

  // Global JSON error handler so server errors never return HTML
  app.use((err: unknown, _req: express.Request, res: express.Response, _next: express.NextFunction) => {
    const message = err instanceof Error ? err.message : 'Internal server error';
    if (!res.headersSent) {
      res.status(500).json({ error: message });
    }
  });

  return app;
}
