import type {
  AiInsightCard,
  AnalyticsFilterState,
  AuditLogEntry,
  AuthUser,
  CalculatedField,
  CascadingOptions,
  ChartPayloads,
  DatasetJoinSpec,
  GridPageResponse,
  KpiSummary,
  MailSchedule,
  PivotResponse,
  SavedDatasetView,
  SelectedColumnSpec,
  SemanticModel,
  UserRole,
} from '../types/analytics';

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
    let message = `Request failed (${resp.status})`;
    if (!looksLikeHtml && rawText) {
      try {
        const errJson = JSON.parse(rawText) as { error?: string };
        if (errJson.error) message = errJson.error;
      } catch {
        // ignore non-json error body
      }
    } else if (looksLikeHtml) {
      message = `API route (${url}) returned HTML (${resp.status}) instead of JSON. Check backend server or deployment routing.`;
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

export async function loginSession(userId?: string): Promise<{ token: string; user: AuthUser }> {
  if (userId) currentUserId = userId;
  const res = await apiFetch<{ token: string; user: AuthUser }>('/api/auth/login', {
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

export async function uploadDatasetFile(payload: {
  datasetName: string;
  rows: Array<Record<string, unknown>>;
  mode: 'replace' | 'append';
}): Promise<{
  modelId: string;
  rowCount: number;
  datasetLabel: string;
  sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
}> {
  return apiFetch('/api/datasets/upload', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function clearAllDatasets(): Promise<{
  rowCount: number;
  datasetLabel: string;
}> {
  return apiFetch('/api/datasets/clear', {
    method: 'POST',
  });
}

export async function deleteSemanticModel(modelId: string): Promise<{
  removed: boolean;
  rowCount: number;
  datasetLabel: string;
  sourceColumns?: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
}> {
  return apiFetch(`/api/datasets/models/${encodeURIComponent(modelId)}`, {
    method: 'DELETE',
  });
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
}): Promise<GridPageResponse> {
  return apiFetch('/api/analytics/grid', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function fetchArrowStreamBuffer(
  filters: AnalyticsFilterState,
  limit = 25_000,
  allowRetry = true
): Promise<Uint8Array> {
  const headers = new Headers({ 'Content-Type': 'application/json' });
  if (memorySessionToken) {
    headers.set('Authorization', `Bearer ${memorySessionToken}`);
  }
  const resp = await fetch('/api/analytics/arrow', {
    method: 'POST',
    headers,
    body: JSON.stringify({ filters, limit }),
  });
  if (resp.status === 401 && allowRetry) {
    await loginSession(currentUserId);
    return fetchArrowStreamBuffer(filters, limit, false);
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
  return apiFetch('/api/views', {
    method: 'POST',
    body: JSON.stringify(view),
  });
}

export async function deleteSavedViewApi(id: string): Promise<{ deleted: boolean }> {
  return apiFetch(`/api/views/${encodeURIComponent(id)}`, {
    method: 'DELETE',
  });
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
}): Promise<{ schedule: MailSchedule }> {
  return apiFetch('/api/mailer/schedules', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function toggleMailScheduleApi(id: string): Promise<{ schedule: MailSchedule }> {
  return apiFetch(`/api/mailer/schedules/${encodeURIComponent(id)}/toggle`, {
    method: 'POST',
  });
}

export async function deleteMailScheduleApi(id: string): Promise<{ deleted: boolean }> {
  return apiFetch(`/api/mailer/schedules/${encodeURIComponent(id)}`, {
    method: 'DELETE',
  });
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
  rowCount: number;
  sourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  datasetLabel: string;
  daxQuery: string;
  previewRows: Array<Record<string, unknown>>;
}> {
  return apiFetch('/api/powerbi/service/pull', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}
