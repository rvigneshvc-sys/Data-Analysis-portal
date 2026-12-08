import crypto from 'node:crypto';

// Microsoft's first-party Power BI Desktop public client ID (supports Device Code Flow without Azure App Registration)
const POWERBI_PUBLIC_CLIENT_ID = 'ea0616ba-638b-4df5-95b9-636659ae5121';
const POWERBI_SCOPE = 'https://analysis.windows.net/powerbi/api/.default offline_access';

interface PendingDeviceFlow {
  deviceCode: string;
  userCode: string;
  verificationUri: string;
  expiresAt: number;
  interval: number;
  userId: string;
}

export interface DelegatedPowerBiSession {
  accessToken: string;
  refreshToken?: string;
  expiresAt: number;
  accountEmail?: string;
  accountName?: string;
  authSource: 'device-login' | 'bearer-token';
}

const pendingFlows = new Map<string, PendingDeviceFlow>();
const userPowerBiSessions = new Map<string, DelegatedPowerBiSession>();

function decodeJwtProfile(token: string): { email?: string; name?: string } {
  try {
    const parts = token.split('.');
    if (parts.length < 2) return {};
    const payload = JSON.parse(Buffer.from(parts[1], 'base64url').toString('utf8')) as {
      upn?: string;
      unique_name?: string;
      preferred_username?: string;
      name?: string;
    };
    return {
      email: payload.upn || payload.preferred_username || payload.unique_name,
      name: payload.name,
    };
  } catch {
    return {};
  }
}

export function getDelegatedPowerBiStatus(userId: string) {
  const session = userPowerBiSessions.get(userId);
  if (!session || Date.now() > session.expiresAt) {
    return { connected: false };
  }
  return {
    connected: true,
    accountEmail: session.accountEmail,
    accountName: session.accountName,
    authSource: session.authSource,
    expiresAt: new Date(session.expiresAt).toISOString(),
  };
}

export function disconnectDelegatedPowerBi(userId: string): void {
  userPowerBiSessions.delete(userId);
}

export async function startPowerBiDeviceLogin(userId: string) {
  const resp = await fetch('https://login.microsoftonline.com/organizations/oauth2/v2.0/devicecode', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: POWERBI_PUBLIC_CLIENT_ID,
      scope: POWERBI_SCOPE,
    }).toString(),
  });

  const data = (await resp.json()) as {
    device_code?: string;
    user_code?: string;
    verification_uri?: string;
    expires_in?: number;
    interval?: number;
    message?: string;
    error_description?: string;
  };

  if (!resp.ok || !data.device_code || !data.user_code) {
    throw new Error(data.error_description || 'Failed to initiate Microsoft device sign-in.');
  }

  const flowId = crypto.randomBytes(16).toString('hex');
  pendingFlows.set(flowId, {
    deviceCode: data.device_code,
    userCode: data.user_code,
    verificationUri: data.verification_uri || 'https://microsoft.com/devicelogin',
    expiresAt: Date.now() + (data.expires_in || 900) * 1000,
    interval: data.interval || 5,
    userId,
  });

  return {
    flowId,
    userCode: data.user_code,
    verificationUri: data.verification_uri || 'https://microsoft.com/devicelogin',
    expiresIn: data.expires_in || 900,
    interval: data.interval || 5,
    message: data.message || `Open https://microsoft.com/devicelogin and enter code ${data.user_code}`,
  };
}

export async function pollPowerBiDeviceLogin(flowId: string, userId: string) {
  const flow = pendingFlows.get(flowId);
  if (!flow || flow.userId !== userId) {
    throw new Error('Sign-in session expired or invalid.');
  }
  if (Date.now() > flow.expiresAt) {
    pendingFlows.delete(flowId);
    throw new Error('Device code expired. Please generate a new code.');
  }

  const resp = await fetch('https://login.microsoftonline.com/organizations/oauth2/v2.0/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
      client_id: POWERBI_PUBLIC_CLIENT_ID,
      device_code: flow.deviceCode,
    }).toString(),
  });

  const data = (await resp.json()) as {
    access_token?: string;
    refresh_token?: string;
    expires_in?: number;
    error?: string;
    error_description?: string;
  };

  if (!resp.ok) {
    if (data.error === 'authorization_pending' || data.error === 'slow_down') {
      return { status: 'pending' as const };
    }
    pendingFlows.delete(flowId);
    throw new Error(data.error_description || data.error || 'Microsoft sign-in failed.');
  }

  if (!data.access_token) {
    return { status: 'pending' as const };
  }

  pendingFlows.delete(flowId);
  const profile = decodeJwtProfile(data.access_token);
  const session: DelegatedPowerBiSession = {
    accessToken: data.access_token,
    refreshToken: data.refresh_token,
    expiresAt: Date.now() + (data.expires_in || 3600) * 1000,
    accountEmail: profile.email,
    accountName: profile.name,
    authSource: 'device-login',
  };
  userPowerBiSessions.set(userId, session);

  return {
    status: 'connected' as const,
    accountEmail: session.accountEmail,
    accountName: session.accountName,
  };
}

export async function connectWithRawPowerBiToken(userId: string, rawTokenInput: string) {
  const token = rawTokenInput.replace(/^Bearer\s+/i, '').trim();
  if (!token || token.length < 32) {
    throw new Error('Please paste a valid Power BI Bearer access token.');
  }

  // Validate against official Power BI REST API
  const resp = await fetch('https://api.powerbi.com/v1.0/myorg/groups?$top=5', {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (!resp.ok) {
    if (resp.status === 401 || resp.status === 403) {
      throw new Error('Power BI rejected this token (expired or missing Power BI Service scope).');
    }
    throw new Error(`Power BI API returned ${resp.status}.`);
  }

  const profile = decodeJwtProfile(token);
  const session: DelegatedPowerBiSession = {
    accessToken: token,
    expiresAt: Date.now() + 55 * 60 * 1000,
    accountEmail: profile.email || 'Power BI User',
    accountName: profile.name || 'Power BI Session',
    authSource: 'bearer-token',
  };
  userPowerBiSessions.set(userId, session);

  return {
    connected: true,
    accountEmail: session.accountEmail,
    accountName: session.accountName,
  };
}

async function getValidToken(userId: string): Promise<string> {
  const session = userPowerBiSessions.get(userId);
  if (!session) {
    throw new Error('Not signed in to Power BI Service.');
  }
  if (Date.now() < session.expiresAt - 60_000) {
    return session.accessToken;
  }
  if (session.refreshToken) {
    const resp = await fetch('https://login.microsoftonline.com/organizations/oauth2/v2.0/token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        grant_type: 'refresh_token',
        client_id: POWERBI_PUBLIC_CLIENT_ID,
        refresh_token: session.refreshToken,
        scope: POWERBI_SCOPE,
      }).toString(),
    });
    if (resp.ok) {
      const json = (await resp.json()) as { access_token?: string; refresh_token?: string; expires_in?: number };
      if (json.access_token) {
        session.accessToken = json.access_token;
        session.refreshToken = json.refresh_token || session.refreshToken;
        session.expiresAt = Date.now() + (json.expires_in || 3600) * 1000;
        return session.accessToken;
      }
    }
  }
  userPowerBiSessions.delete(userId);
  throw new Error('Power BI session expired. Please sign in again.');
}

export async function listWorkspaces(userId: string) {
  const token = await getValidToken(userId);
  const resp = await fetch('https://api.powerbi.com/v1.0/myorg/groups', {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!resp.ok) {
    const text = await resp.text();
    throw new Error(`Unable to load workspaces (${resp.status}): ${text}`);
  }
  const data = (await resp.json()) as { value?: Array<{ id: string; name: string; type?: string }> };
  return [
    { id: 'myorg', name: 'My Workspace', type: 'Personal' },
    ...(data.value || []).map((g) => ({ id: g.id, name: g.name, type: g.type || 'Workspace' })),
  ];
}

export async function listDatasetsInWorkspace(userId: string, workspaceId: string) {
  const token = await getValidToken(userId);
  const url =
    workspaceId === 'myorg'
      ? 'https://api.powerbi.com/v1.0/myorg/datasets'
      : `https://api.powerbi.com/v1.0/myorg/groups/${encodeURIComponent(workspaceId)}/datasets`;
  const resp = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!resp.ok) {
    const text = await resp.text();
    throw new Error(`Unable to load datasets (${resp.status}): ${text}`);
  }
  const data = (await resp.json()) as {
    value?: Array<{ id: string; name: string; configuredBy?: string; isRefreshable?: boolean }>;
  };
  return (data.value || []).map((d) => ({
    id: d.id,
    name: d.name,
    configuredBy: d.configuredBy || '',
  }));
}

async function runExecuteQueries(token: string, workspaceId: string, datasetId: string, daxQuery: string) {
  const url =
    workspaceId === 'myorg'
      ? `https://api.powerbi.com/v1.0/myorg/datasets/${encodeURIComponent(datasetId)}/executeQueries`
      : `https://api.powerbi.com/v1.0/myorg/groups/${encodeURIComponent(workspaceId)}/datasets/${encodeURIComponent(datasetId)}/executeQueries`;

  const resp = await fetch(url, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      queries: [{ query: daxQuery }],
      serializerSettings: { includeNulls: true },
    }),
  });

  const json = (await resp.json()) as {
    results?: Array<{ tables?: Array<{ rows?: Array<Record<string, unknown>> }> }>;
    error?: { message?: string; 'pbi.error'?: { details?: Array<{ detail?: { value?: string } }> } };
  };

  if (!resp.ok) {
    const detail = json.error?.['pbi.error']?.details?.[0]?.detail?.value || json.error?.message || `HTTP ${resp.status}`;
    throw new Error(`Power BI Execute Queries failed: ${detail}`);
  }

  return json.results?.[0]?.tables?.[0]?.rows || [];
}

function cleanPowerBiKey(key: string): string {
  // Power BI returns keys like "Table[Column]" or "[MeasureName]"
  const bracketMatch = key.match(/^[^[]*\[([^\]]+)\]$/);
  return bracketMatch ? bracketMatch[1] : key;
}

export async function discoverDatasetSchema(userId: string, workspaceId: string, datasetId: string) {
  const token = await getValidToken(userId);

  const [tablesRaw, colsRaw, measuresRaw] = await Promise.all([
    runExecuteQueries(token, workspaceId, datasetId, 'EVALUATE INFO.TABLES()').catch(() => []),
    runExecuteQueries(token, workspaceId, datasetId, 'EVALUATE INFO.COLUMNS()').catch(() => []),
    runExecuteQueries(token, workspaceId, datasetId, 'EVALUATE INFO.MEASURES()').catch(() => []),
  ]);

  const tableIdToName = new Map<string, string>();
  const tables: Array<{ id: string; name: string; isHidden: boolean }> = [];

  for (const row of tablesRaw) {
    const clean: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(row)) clean[cleanPowerBiKey(k)] = v;
    const id = String(clean.ID ?? clean.Name ?? '');
    const name = String(clean.Name ?? '');
    const isHidden = Boolean(clean.IsHidden) || name.startsWith('DateTableTemplate') || name.startsWith('LocalDateTable');
    if (name && !isHidden) {
      tableIdToName.set(id, name);
      tables.push({ id, name, isHidden });
    }
  }

  const columns: Array<{ tableName: string; name: string; dataType: string }> = [];
  for (const row of colsRaw) {
    const clean: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(row)) clean[cleanPowerBiKey(k)] = v;
    const tableName = tableIdToName.get(String(clean.TableID ?? '')) || String(clean.TableName ?? '');
    const colName = String(clean.ExplicitName ?? clean.InferredName ?? clean.Name ?? '');
    const isHidden = Boolean(clean.IsHidden);
    if (tableName && colName && !isHidden && !colName.startsWith('RowNumber')) {
      columns.push({
        tableName,
        name: colName,
        dataType: String(clean.ExplicitDataType ?? clean.DataType ?? 'String'),
      });
    }
  }

  const measures: Array<{ tableName: string; name: string; expression: string }> = [];
  for (const row of measuresRaw) {
    const clean: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(row)) clean[cleanPowerBiKey(k)] = v;
    const tableName = tableIdToName.get(String(clean.TableID ?? '')) || 'Measures';
    const name = String(clean.Name ?? '');
    const isHidden = Boolean(clean.IsHidden);
    if (name && !isHidden) {
      measures.push({
        tableName,
        name,
        expression: String(clean.Expression ?? ''),
      });
    }
  }

  return { tables, columns, measures };
}

function escapeDaxName(name: string): string {
  return name.replace(/'/g, "''");
}

function escapeDaxBracket(name: string): string {
  return name.replace(/\]/g, ']]');
}

export function buildExcelStyleDax(params: {
  tableName: string;
  columns: Array<{ tableName: string; name: string }>;
  measures: string[];
  topN?: number;
}): string {
  const limit = Math.min(50_000, Math.max(10, params.topN || 10_000));
  const safeTable = escapeDaxName(params.tableName || 'Table');

  if (params.measures.length > 0) {
    const groupCols = params.columns.map((c) => `    '${escapeDaxName(c.tableName)}'[${escapeDaxBracket(c.name)}]`);
    const measurePairs = params.measures.map((m) => `    "${m.replace(/"/g, '""')}", [${escapeDaxBracket(m)}]`);
    const args = [...groupCols, ...measurePairs].join(',\n');
    return `EVALUATE\nTOPN(\n    ${limit},\n    SUMMARIZECOLUMNS(\n${args}\n    )\n)`;
  }

  if (params.columns.length > 0) {
    const proj = params.columns
      .map((c) => `    "${c.name.replace(/"/g, '""')}", '${escapeDaxName(c.tableName)}'[${escapeDaxBracket(c.name)}]`)
      .join(',\n');
    return `EVALUATE\nTOPN(\n    ${limit},\n    SELECTCOLUMNS(\n        '${safeTable}',\n${proj}\n    )\n)`;
  }

  return `EVALUATE\nTOPN(${limit}, '${safeTable}')`;
}

export async function pullRowsFromPowerBiService(params: {
  userId: string;
  workspaceId: string;
  datasetId: string;
  daxQuery: string;
}) {
  const token = await getValidToken(params.userId);
  const rawRows = await runExecuteQueries(token, params.workspaceId, params.datasetId, params.daxQuery);

  const normalizedRows = rawRows.map((r) => {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(r)) {
      out[cleanPowerBiKey(k)] = v;
    }
    return out;
  });

  return normalizedRows;
}
