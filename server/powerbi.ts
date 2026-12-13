import type {
  AnalyticsFilterState,
  DatasetJoinSpec,
  SelectedColumnSpec,
  SemanticModel,
} from '../src/types/analytics.ts';

export const CONNECTED_SEMANTIC_MODELS: SemanticModel[] = [];

export function getAllSemanticModels(): SemanticModel[] {
  return [...CONNECTED_SEMANTIC_MODELS];
}

export function registerCustomSemanticModel(model: SemanticModel): void {
  const idx = CONNECTED_SEMANTIC_MODELS.findIndex(
    (m) => m.id === model.id || m.name.toLowerCase() === model.name.toLowerCase()
  );
  if (idx >= 0) {
    CONNECTED_SEMANTIC_MODELS[idx] = model;
  } else {
    CONNECTED_SEMANTIC_MODELS.unshift(model);
  }
}

export function removeSemanticModel(modelId: string): boolean {
  const idx = CONNECTED_SEMANTIC_MODELS.findIndex((m) => m.id === modelId);
  if (idx < 0) return false;
  CONNECTED_SEMANTIC_MODELS.splice(idx, 1);
  return true;
}

export function clearAllSemanticModels(): void {
  CONNECTED_SEMANTIC_MODELS.length = 0;
}

export function hydrateSemanticModels(models: SemanticModel[]): void {
  CONNECTED_SEMANTIC_MODELS.length = 0;
  for (const m of models) {
    CONNECTED_SEMANTIC_MODELS.push(m);
  }
}

function escapeDaxLiteral(val: string): string {
  return val.replace(/"/g, '""');
}

export function generateDaxQuery(
  selectedColumns: SelectedColumnSpec[],
  filters?: Partial<AnalyticsFilterState>,
  joins?: DatasetJoinSpec[],
  topN = 1000
): string {
  if (!selectedColumns.length) {
    return '// Select columns from a connected Power BI Semantic Model or uploaded dataset to generate DAX.';
  }

  const primaryTable = selectedColumns[0]?.tableName || 'Table';
  const filterClauses: string[] = [];

  if (filters?.cities && filters.cities.length > 0) {
    const list = filters.cities.map((c) => `"${escapeDaxLiteral(c)}"`).join(', ');
    filterClauses.push(`'${primaryTable}'[City] IN {${list}}`);
  }
  if (filters?.verticals && filters.verticals.length > 0) {
    const list = filters.verticals.map((v) => `"${escapeDaxLiteral(v)}"`).join(', ');
    filterClauses.push(`'${primaryTable}'[Vertical] IN {${list}}`);
  }
  if (filters?.minLoss !== undefined && filters?.minLoss !== null && filters.minLoss > 0) {
    filterClauses.push(`'${primaryTable}'[Loss Value] > ${Number(filters.minLoss)}`);
  }
  if (filters?.dateFrom && filters?.dateTo && filters.dateFrom !== '2026-01-01' && filters.dateTo !== '2026-12-31') {
    filterClauses.push(
      `'${primaryTable}'[Date] >= DATE(${filters.dateFrom.replace(/-/g, ', ')}) && '${primaryTable}'[Date] <= DATE(${filters.dateTo.replace(/-/g, ', ')})`
    );
  }

  const baseExpr =
    filterClauses.length > 0
      ? `FILTER(\n        '${primaryTable}',\n        ${filterClauses.join(' &&\n        ')}\n    )`
      : `'${primaryTable}'`;

  const joinComment =
    joins && joins.length > 0
      ? `// Cross-Model Joins (${joins
          .map((j) => {
            const lk = j.leftKeys?.length ? j.leftKeys : [j.leftKey];
            const rk = j.rightKeys?.length ? j.rightKeys : [j.rightKey];
            const pairs = lk.map((k, idx) => `${k}=${rk[idx] ?? rk[0] ?? k}`).join(' AND ');
            const modeTag = j.combineMode === 'aggregate' ? ' [AGGREGATE]' : '';
            return `${j.leftTable} ${j.joinType} JOIN ${j.rightTable} ON (${pairs})${modeTag}`;
          })
          .join(' ; ')})\n`
      : '';

  const projections = selectedColumns
    .map((c) => `    "${escapeDaxLiteral(c.alias)}", '${c.tableName}'[${c.columnName}]`)
    .join(',\n');

  return `${joinComment}EVALUATE\nTOPN(\n    ${topN},\n    SELECTCOLUMNS(\n        ${baseExpr},\n${projections}\n    )\n)`;
}

export async function acquireEntraAccessToken(): Promise<string | null> {
  const tenantId = process.env.AZURE_TENANT_ID;
  const clientId = process.env.AZURE_CLIENT_ID;
  const clientSecret = process.env.AZURE_CLIENT_SECRET;

  if (!tenantId || !clientId || !clientSecret) {
    return null;
  }

  const body = new URLSearchParams({
    grant_type: 'client_credentials',
    client_id: clientId,
    client_secret: clientSecret,
    scope: 'https://analysis.windows.net/powerbi/api/.default',
  });

  const resp = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: body.toString(),
  });

  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`Entra ID token acquisition failed (${resp.status}): ${errText}`);
  }

  const json = (await resp.json()) as { access_token?: string };
  return json.access_token ?? null;
}

export async function executeLivePowerBiDax(datasetId: string, daxQuery: string) {
  const token = await acquireEntraAccessToken();
  const workspaceId = process.env.POWERBI_WORKSPACE_ID;

  if (!token || !workspaceId) {
    return {
      mode: 'local-cache' as const,
      executed: false,
      message: 'Executing against your active workspace dataset.',
    };
  }

  const url = `https://api.powerbi.com/v1.0/myorg/groups/${encodeURIComponent(workspaceId)}/datasets/${encodeURIComponent(datasetId)}/executeQueries`;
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

  if (!resp.ok) {
    const text = await resp.text();
    throw new Error(`Power BI Execute Queries API error (${resp.status}): ${text}`);
  }

  const payload = await resp.json();
  return {
    mode: 'powerbi-live' as const,
    executed: true,
    payload,
  };
}
