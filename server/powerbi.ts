import type {
  AnalyticsFilterState,
  DatasetJoinSpec,
  SelectedColumnSpec,
  SemanticModel,
} from '../src/types/analytics.ts';

export const ENTERPRISE_SEMANTIC_MODELS: SemanticModel[] = [
  {
    id: 'loss-summary-model',
    name: 'Loss Summary Model',
    workspaceId: process.env.POWERBI_WORKSPACE_ID || 'ws-fabric-supplychain-prod',
    datasetId: 'ds-loss-summary-v4',
    description: 'Core supply-chain & shrinkage loss ledger across FSN, City, Vertical, and NLC valuation.',
    refreshStatus: 'Synced',
    lastRefreshed: '2026-12-07T11:45:00Z',
    estimatedRows: 18_400_000,
    connectionMode: process.env.AZURE_CLIENT_ID ? 'powerbi-live' : 'parquet-cache',
    tables: [
      {
        id: 'tbl-loss-summary',
        name: 'Loss Summary',
        rowCount: 18_400_000,
        columns: [
          { name: 'FSN', dataType: 'string', isKey: true, tableName: 'Loss Summary', modelId: 'loss-summary-model' },
          { name: 'City', dataType: 'string', tableName: 'Loss Summary', modelId: 'loss-summary-model' },
          { name: 'Vertical', dataType: 'string', tableName: 'Loss Summary', modelId: 'loss-summary-model' },
          { name: 'Brand', dataType: 'string', tableName: 'Loss Summary', modelId: 'loss-summary-model' },
          { name: 'Month', dataType: 'string', tableName: 'Loss Summary', modelId: 'loss-summary-model' },
          { name: 'Date', dataType: 'date', tableName: 'Loss Summary', modelId: 'loss-summary-model' },
          { name: 'Loss Value', dataType: 'number', tableName: 'Loss Summary', modelId: 'loss-summary-model', format: 'currency' },
          { name: 'Sales Value', dataType: 'number', tableName: 'Loss Summary', modelId: 'loss-summary-model', format: 'currency' },
          { name: 'NLC', dataType: 'number', tableName: 'Loss Summary', modelId: 'loss-summary-model', format: 'currency' },
          { name: 'Units', dataType: 'number', tableName: 'Loss Summary', modelId: 'loss-summary-model', format: 'number' },
        ],
        measures: [
          { name: 'Total Loss', daxExpression: "SUM('Loss Summary'[Loss Value])", dataType: 'number', format: 'currency' },
          { name: 'Loss %', daxExpression: "DIVIDE(SUM('Loss Summary'[Loss Value]), SUM('Loss Summary'[Sales Value]), 0)", dataType: 'number', format: 'percent' },
        ],
      },
    ],
    relationships: [
      {
        fromTable: 'Loss Summary',
        fromColumn: 'FSN',
        toTable: 'Inventory',
        toColumn: 'FSN',
        cardinality: 'ManyToOne',
        crossFilterDirection: 'Both',
      },
    ],
  },
  {
    id: 'inventory-model',
    name: 'Inventory Model',
    workspaceId: process.env.POWERBI_WORKSPACE_ID || 'ws-fabric-supplychain-prod',
    datasetId: 'ds-inventory-hub-v3',
    description: 'Fulfillment center stock aging, warehouse zone allocation, and unit holding cost.',
    refreshStatus: 'Synced',
    lastRefreshed: '2026-12-07T11:30:00Z',
    estimatedRows: 12_100_000,
    connectionMode: process.env.AZURE_CLIENT_ID ? 'powerbi-live' : 'parquet-cache',
    tables: [
      {
        id: 'tbl-inventory',
        name: 'Inventory',
        rowCount: 12_100_000,
        columns: [
          { name: 'FSN', dataType: 'string', isKey: true, tableName: 'Inventory', modelId: 'inventory-model' },
          { name: 'Warehouse', dataType: 'string', tableName: 'Inventory', modelId: 'inventory-model' },
          { name: 'Stock On Hand', dataType: 'number', tableName: 'Inventory', modelId: 'inventory-model', format: 'number' },
          { name: 'Aging Days', dataType: 'number', tableName: 'Inventory', modelId: 'inventory-model', format: 'number' },
          { name: 'Inventory Value', dataType: 'number', tableName: 'Inventory', modelId: 'inventory-model', format: 'currency' },
        ],
        measures: [
          { name: 'Avg Aging Days', daxExpression: "AVERAGE('Inventory'[Aging Days])", dataType: 'number', format: 'number' },
        ],
      },
    ],
    relationships: [],
  },
  {
    id: 'disposal-model',
    name: 'Disposal Model',
    workspaceId: process.env.POWERBI_WORKSPACE_ID || 'ws-fabric-supplychain-prod',
    datasetId: 'ds-disposal-writeoff-v2',
    description: 'Damaged, expired, and liquidator write-off ledger with salvage realization.',
    refreshStatus: 'Synced',
    lastRefreshed: '2026-12-07T11:15:00Z',
    estimatedRows: 6_800_000,
    connectionMode: process.env.AZURE_CLIENT_ID ? 'powerbi-live' : 'parquet-cache',
    tables: [
      {
        id: 'tbl-disposal',
        name: 'Disposal',
        rowCount: 6_800_000,
        columns: [
          { name: 'FSN', dataType: 'string', isKey: true, tableName: 'Disposal', modelId: 'disposal-model' },
          { name: 'Disposal Reason', dataType: 'string', tableName: 'Disposal', modelId: 'disposal-model' },
          { name: 'Disposal Cost', dataType: 'number', tableName: 'Disposal', modelId: 'disposal-model', format: 'currency' },
          { name: 'Salvage', dataType: 'number', tableName: 'Disposal', modelId: 'disposal-model', format: 'currency' },
        ],
        measures: [
          { name: 'Total Salvage', daxExpression: "SUM('Disposal'[Salvage])", dataType: 'number', format: 'currency' },
        ],
      },
    ],
    relationships: [],
  },
  {
    id: 'recovery-model',
    name: 'Recovery Model',
    workspaceId: process.env.POWERBI_WORKSPACE_ID || 'ws-fabric-supplychain-prod',
    datasetId: 'ds-recovery-claims-v3',
    description: 'Vendor debit notes, insurance claims, and refurbishment recovery collections.',
    refreshStatus: 'Synced',
    lastRefreshed: '2026-12-07T11:40:00Z',
    estimatedRows: 7_200_000,
    connectionMode: process.env.AZURE_CLIENT_ID ? 'powerbi-live' : 'parquet-cache',
    tables: [
      {
        id: 'tbl-recovery',
        name: 'Recovery',
        rowCount: 7_200_000,
        columns: [
          { name: 'FSN', dataType: 'string', isKey: true, tableName: 'Recovery', modelId: 'recovery-model' },
          { name: 'Recovery Channel', dataType: 'string', tableName: 'Recovery', modelId: 'recovery-model' },
          { name: 'Recovery Value', dataType: 'number', tableName: 'Recovery', modelId: 'recovery-model', format: 'currency' },
          { name: 'Claim Status', dataType: 'string', tableName: 'Recovery', modelId: 'recovery-model' },
        ],
        measures: [
          { name: 'Total Recovery', daxExpression: "SUM('Recovery'[Recovery Value])", dataType: 'number', format: 'currency' },
        ],
      },
    ],
    relationships: [],
  },
  {
    id: 'sr-model',
    name: 'SR Model',
    workspaceId: process.env.POWERBI_WORKSPACE_ID || 'ws-fabric-supplychain-prod',
    datasetId: 'ds-seller-recovery-v2',
    description: 'Seller reimbursement (SR) recoveries, reverse-logistics chargebacks, and SLA penalties.',
    refreshStatus: 'Cached',
    lastRefreshed: '2026-12-07T11:20:00Z',
    estimatedRows: 5_900_000,
    connectionMode: process.env.AZURE_CLIENT_ID ? 'powerbi-live' : 'parquet-cache',
    tables: [
      {
        id: 'tbl-sr',
        name: 'SR',
        rowCount: 5_900_000,
        columns: [
          { name: 'FSN', dataType: 'string', isKey: true, tableName: 'SR', modelId: 'sr-model' },
          { name: 'SR Category', dataType: 'string', tableName: 'SR', modelId: 'sr-model' },
          { name: 'SR Value', dataType: 'number', tableName: 'SR', modelId: 'sr-model', format: 'currency' },
          { name: 'SLA Compliance %', dataType: 'number', tableName: 'SR', modelId: 'sr-model', format: 'percent' },
        ],
        measures: [
          { name: 'Total SR Value', daxExpression: "SUM('SR'[SR Value])", dataType: 'number', format: 'currency' },
        ],
      },
    ],
    relationships: [],
  },
];

export const CUSTOM_UPLOADED_MODELS: SemanticModel[] = [];

export function getAllSemanticModels(): SemanticModel[] {
  return [...ENTERPRISE_SEMANTIC_MODELS, ...CUSTOM_UPLOADED_MODELS];
}

export function registerCustomSemanticModel(model: SemanticModel): void {
  const idx = CUSTOM_UPLOADED_MODELS.findIndex((m) => m.id === model.id || m.name.toLowerCase() === model.name.toLowerCase());
  if (idx >= 0) {
    CUSTOM_UPLOADED_MODELS[idx] = model;
  } else {
    CUSTOM_UPLOADED_MODELS.unshift(model);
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
  const cols = selectedColumns.length
    ? selectedColumns
    : [
        { id: 'c1', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'FSN', alias: 'FSN', dataType: 'string' as const },
        { id: 'c2', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'City', alias: 'City', dataType: 'string' as const },
        { id: 'c3', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'Loss Value', alias: 'Loss Value', dataType: 'number' as const },
      ];

  const primaryTable = cols[0]?.tableName || 'Loss Summary';
  const filterClauses: string[] = [];

  if (filters?.cities && filters.cities.length > 0) {
    const list = filters.cities.map((c) => `"${escapeDaxLiteral(c)}"`).join(', ');
    filterClauses.push(`'Loss Summary'[City] IN {${list}}`);
  }
  if (filters?.verticals && filters.verticals.length > 0) {
    const list = filters.verticals.map((v) => `"${escapeDaxLiteral(v)}"`).join(', ');
    filterClauses.push(`'Loss Summary'[Vertical] IN {${list}}`);
  }
  if (filters?.minLoss !== undefined && filters.minLoss !== null && filters.minLoss > 0) {
    filterClauses.push(`'Loss Summary'[Loss Value] > ${Number(filters.minLoss)}`);
  }
  if (filters?.dateFrom && filters?.dateTo) {
    filterClauses.push(
      `'Loss Summary'[Date] >= DATE(${filters.dateFrom.replace(/-/g, ', ')}) && 'Loss Summary'[Date] <= DATE(${filters.dateTo.replace(/-/g, ', ')})`
    );
  }

  const baseExpr =
    filterClauses.length > 0
      ? `FILTER(\n        '${primaryTable}',\n        ${filterClauses.join(' &&\n        ')}\n    )`
      : `'${primaryTable}'`;

  const joinComment =
    joins && joins.length > 0
      ? `// Cross-Model Federated Joins (${joins.map((j) => `${j.leftTable} ${j.joinType} JOIN ${j.rightTable} ON ${j.leftKey}=${j.rightKey}`).join(' ; ')})\n`
      : '';

  const projections = cols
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
      mode: 'parquet-cache' as const,
      executed: false,
      message: 'Power BI Service Principal credentials not configured; executing against high-speed local columnar Parquet/Arrow cache.',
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
