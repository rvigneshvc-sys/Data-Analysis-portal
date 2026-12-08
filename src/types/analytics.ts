export type DataType = 'string' | 'number' | 'date' | 'boolean';

export interface SemanticColumn {
  name: string;
  dataType: DataType;
  isKey?: boolean;
  tableName: string;
  modelId: string;
  format?: string;
}

export interface SemanticMeasure {
  name: string;
  daxExpression: string;
  dataType: 'number';
  format?: string;
}

export interface SemanticTable {
  id: string;
  name: string;
  rowCount: number;
  columns: SemanticColumn[];
  measures: SemanticMeasure[];
}

export interface SemanticRelationship {
  fromTable: string;
  fromColumn: string;
  toTable: string;
  toColumn: string;
  cardinality: 'ManyToOne' | 'OneToMany' | 'OneToOne';
  crossFilterDirection: 'Single' | 'Both';
}

export interface SemanticModel {
  id: string;
  name: string;
  workspaceId: string;
  datasetId: string;
  description: string;
  refreshStatus: 'Synced' | 'Refreshing' | 'Cached';
  lastRefreshed: string;
  estimatedRows: number;
  connectionMode: 'powerbi-live' | 'parquet-cache';
  tables: SemanticTable[];
  relationships: SemanticRelationship[];
}

export interface SelectedColumnSpec {
  id: string;
  modelId: string;
  tableName: string;
  columnName: string;
  alias: string;
  dataType: DataType;
  format?: string;
}

export type JoinType = 'INNER' | 'LEFT' | 'RIGHT' | 'FULL';

export interface DatasetJoinSpec {
  id: string;
  leftModelId: string;
  leftTable: string;
  leftKey: string;
  rightModelId: string;
  rightTable: string;
  rightKey: string;
  joinType: JoinType;
}

export interface CalculatedField {
  id: string;
  name: string;
  expression: string;
  format: 'currency' | 'percent' | 'number';
  dependencies: string[];
  valid: boolean;
  error?: string;
}

export interface SavedDatasetView {
  id: string;
  name: string;
  description: string;
  selectedModels: string[];
  columns: SelectedColumnSpec[];
  joins: DatasetJoinSpec[];
  formulas: CalculatedField[];
  createdBy: string;
  updatedAt: string;
}

export type FilterOperator = 'eq' | 'neq' | 'gt' | 'gte' | 'lt' | 'lte' | 'in' | 'between' | 'contains';

export interface FilterCondition {
  id: string;
  field: string;
  operator: FilterOperator;
  value: string;
  valueTo?: string;
}

export interface AnalyticsFilterState {
  cities: string[];
  verticals: string[];
  months: string[];
  dateFrom: string;
  dateTo: string;
  minLoss: number | null;
  searchFsn: string;
  scaleMultiplier: number; // 1 = 5M virtual partition scale, 10 = 50M partition scale
  customRules: FilterCondition[];
}

export interface KpiSummary {
  totalLoss: number;
  totalRecovery: number;
  netImpact: number;
  lossPct: number;
  recoveryPct: number;
  totalRecords: number;
  virtualScaleRecords: number;
  salesValue: number;
  units: number;
  queryTimeMs: number;
  engineMode: string;
}

export interface ChartPayloads {
  byCity: Array<{
    city: string;
    lossValue: number;
    recoveryValue: number;
    netImpact: number;
    salesValue: number;
    units: number;
  }>;
  byMonth: Array<{
    month: string;
    lossValue: number;
    recoveryValue: number;
    netImpact: number;
    lossPct: number;
  }>;
  byVertical: Array<{
    vertical: string;
    lossValue: number;
    recoveryValue: number;
    sharePct: number;
  }>;
  heatmap: Array<{
    city: string;
    vertical: string;
    lossValue: number;
  }>;
  waterfall: Array<{
    step: string;
    value: number;
    type: 'total' | 'increase' | 'decrease';
  }>;
  treemap: Array<{
    name: string;
    value: number;
    children: Array<{ name: string; value: number }>;
  }>;
  sankey: {
    nodes: Array<{ name: string }>;
    links: Array<{ source: string; target: string; value: number }>;
  };
}

export interface PivotCell {
  value: number;
  count: number;
}

export interface PivotDrillItem {
  fsn: string;
  vertical: string;
  brand: string;
  lossValue: number;
  recoveryValue: number;
  netImpact: number;
  units: number;
}

export interface PivotRow {
  rowKey: string;
  cells: Record<string, PivotCell>;
  total: number;
  drillItems: PivotDrillItem[];
}

export interface PivotResponse {
  rowField: string;
  colField: string;
  valueField: string;
  columns: string[];
  rows: PivotRow[];
  columnTotals: Record<string, number>;
  grandTotal: number;
  queryTimeMs: number;
}

export interface GridPageResponse {
  rows: Array<Record<string, string | number>>;
  totalRows: number;
  virtualScaleRows: number;
  page: number;
  pageSize: number;
  queryTimeMs: number;
  daxQuery: string;
}

export type UserRole = 'Admin' | 'Executive' | 'Analyst' | 'Viewer';

export interface AuthUser {
  id: string;
  name: string;
  email: string;
  role: UserRole;
  tenantId: string;
  allowedModels: string[];
  authMethod: 'entra-id' | 'enterprise-sso';
  isPrimary?: boolean;
}

export interface AuditLogEntry {
  id: string;
  timestamp: string;
  actorEmail: string;
  actorRole: UserRole;
  action: string;
  resource: string;
  details: string;
  status: 'SUCCESS' | 'DENIED';
}

export interface MailSchedule {
  id: string;
  name: string;
  frequency: 'Daily' | 'Weekly' | 'Monthly';
  format: 'HTML' | 'CSV' | 'Excel';
  provider: 'Gmail' | 'SMTP' | 'Outlook';
  recipients: string[];
  viewId: string;
  enabled: boolean;
  nextRunAt: string;
  lastRunAt?: string;
  lastStatus?: string;
}

export interface AiInsightCard {
  id: string;
  title: string;
  summary: string;
  metricValue: string;
  deltaText: string;
  severity: 'high' | 'medium' | 'positive';
  category: string;
  recommendedAction: string;
}

export interface CascadingOptions {
  cities: string[];
  verticals: string[];
  months: string[];
  brands: string[];
}
