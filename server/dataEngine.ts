import { tableFromArrays, tableToIPC } from 'apache-arrow';
import { compileFormula } from './formulaEvaluator.ts';
import { generateDaxQuery } from './powerbi.ts';
import type {
  AiInsightCard,
  AnalyticsFilterState,
  CalculatedField,
  CascadingOptions,
  ChartPayloads,
  ColumnProfile,
  DataQualityProfileResponse,
  DatasetJoinSpec,
  FilterCondition,
  GridPageResponse,
  KpiSummary,
  PivotDrillItem,
  PivotResponse,
  PivotRow,
  SavedDatasetView,
  SelectedColumnSpec,
} from '../src/types/analytics.ts';

export interface UnifiedFactRow {
  FSN: string;
  City: string;
  Vertical: string;
  Brand: string;
  Month: string;
  Date: string;
  Warehouse: string;
  'Disposal Reason': string;
  'Recovery Channel': string;
  'Claim Status': string;
  'SR Category': string;
  'Loss Value': number;
  'Sales Value': number;
  NLC: number;
  Units: number;
  'Stock On Hand': number;
  'Aging Days': number;
  'Inventory Value': number;
  'Disposal Cost': number;
  Salvage: number;
  'Recovery Value': number;
  'SR Value': number;
  'SLA Compliance %': number;
  _modelId?: string;
  [key: string]: string | number | undefined;
}

const MONTHS = [
  'Jan 2026', 'Feb 2026', 'Mar 2026', 'Apr 2026', 'May 2026', 'Jun 2026',
  'Jul 2026', 'Aug 2026', 'Sep 2026', 'Oct 2026', 'Nov 2026', 'Dec 2026',
];

let DATASET: UnifiedFactRow[] = [];
let isCustomDatasetActive = false;
let activeDatasetLabel = 'No dataset loaded';
let activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }> = [];
let modelSourceColumnsMap: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>> = {};

function mapFieldAlias(row: Record<string, unknown>, candidates: string[]): unknown {
  const keys = Object.keys(row);
  for (const c of candidates) {
    const exact = row[c];
    if (exact !== undefined && exact !== null && exact !== '') return exact;
    const match = keys.find((k) => k.trim().toLowerCase() === c.toLowerCase());
    if (match && row[match] !== undefined && row[match] !== null && row[match] !== '') {
      return row[match];
    }
  }
  return undefined;
}

function toNumber(val: unknown, fallback = 0): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : fallback;
  if (typeof val === 'string') {
    const cleaned = val.replace(/[₹$,%\s]/g, '');
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : fallback;
  }
  return fallback;
}

function inferSourceColumns(rows: UnifiedFactRow[], rawKeys: string[]): Array<{ name: string; dataType: 'string' | 'number' | 'date' }> {
  const sampleRows = rows.slice(0, 50);
  const sample = (sampleRows[0] || {}) as Record<string, unknown>;
  const keys = rawKeys.length > 0 ? rawKeys : Object.keys(sample).filter((k) => !k.startsWith('_'));
  return keys
    .filter((k) => !k.startsWith('_'))
    .map((name) => {
      const hasNumber = sampleRows.some((r) => typeof (r as Record<string, unknown>)[name] === 'number');
      const dataType: 'string' | 'number' | 'date' = hasNumber
        ? 'number'
        : /date/i.test(name)
          ? 'date'
          : 'string';
      return { name, dataType };
    });
}

export function ingestUploadedDataset(params: {
  modelId: string;
  datasetName: string;
  rows: Array<Record<string, unknown>>;
  mode: 'replace' | 'append' | 'upsert-model' | 'append-model';
}): {
  rowCount: number;
  modelRowCount: number;
  columns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  sourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  datasetLabel: string;
} {
  const incoming = params.rows.slice(0, 50_000);
  const rawKeySet = new Set<string>();
  for (let i = 0; i < Math.min(incoming.length, 100); i++) {
    for (const k of Object.keys(incoming[i] || {})) {
      if (!k.startsWith('_') && k !== '__proto__' && k !== 'constructor' && k !== 'prototype') {
        rawKeySet.add(k);
      }
    }
  }
  const rawKeys = Array.from(rawKeySet);

  const fallbackLossKey =
    rawKeys.find((k) => /total.*loss/i.test(k)) ||
    rawKeys.find((k) => /^loss(_|$|\s)/i.test(k) || /loss/i.test(k));
  const fallbackSalesKey =
    rawKeys.find((k) => /total.*sales/i.test(k)) ||
    rawKeys.find((k) => /^sales(_|$|\s)/i.test(k) || /\b(sales|revenue|gmv)\b/i.test(k));

  const mapped: UnifiedFactRow[] = incoming.map((raw, idx) => {
    const sanitizedExtras: Record<string, string | number> = {};
    for (const [k, v] of Object.entries(raw)) {
      if (k.startsWith('_') || k === '__proto__' || k === 'constructor' || k === 'prototype') continue;
      if (typeof v === 'number') {
        sanitizedExtras[k] = Number.isFinite(v) ? v : 0;
      } else if (typeof v === 'string') {
        const trimmed = v.trim();
        const maybeNum = Number(trimmed.replace(/[₹$,\s]/g, ''));
        sanitizedExtras[k] = trimmed !== '' && !Number.isNaN(maybeNum) && /^-?[\d,.\s]+$/.test(trimmed) ? maybeNum : trimmed;
      } else if (v !== null && v !== undefined) {
        sanitizedExtras[k] = String(v);
      }
    }

    const dateRaw = String(mapFieldAlias(raw, ['Date', 'Order Date', 'Created Date']) ?? '2026-12-01').slice(0, 10);
    const parsedMonthIdx = Number(dateRaw.split('-')[1]) - 1;
    const inferredMonth = MONTHS[parsedMonthIdx] || 'Dec 2026';

    const explicitLoss = mapFieldAlias(raw, [
      'Loss Value', 'Loss', 'total_loss', 'Total Loss', 'loss_value', 'loss_amount', 'Loss Amount',
      'net_loss', 'Amount', 'Damage Value', 'Shrinkage', 'SumCurrent_Month_Total_Loss_Adj',
    ]);
    const lossVal = toNumber(explicitLoss ?? (fallbackLossKey ? raw[fallbackLossKey] : 0), 0);
    const explicitSales = mapFieldAlias(raw, [
      'Sales Value', 'Sales', 'sales_value', 'total_sales', 'Total Sales', 'sales_amount',
      'Sales Amount', 'net_sales', 'Gross Sales', 'Revenue', 'GMV', 'Turnover',
    ]);
    const salesVal = toNumber(explicitSales ?? (fallbackSalesKey ? raw[fallbackSalesKey] : 0), 0);
    const nlc = toNumber(mapFieldAlias(raw, ['NLC', 'Cost', 'Unit Cost', 'Price']), 0);
    const units = Math.max(0, Math.round(toNumber(mapFieldAlias(raw, ['Units', 'Qty', 'Quantity']), 0)));
    const srVal = toNumber(mapFieldAlias(raw, ['SR Value', 'SR', 'Seller Recovery', 'SumNet_RI_Loss']), 0);
    const salvage = toNumber(mapFieldAlias(raw, ['Salvage', 'Salvage Value']), 0);
    const recVal = toNumber(mapFieldAlias(raw, ['Recovery Value', 'Recovery', 'Recovered']), srVal + salvage);
    const dispCost = toNumber(mapFieldAlias(raw, ['Disposal Cost', 'Disposal']), 0);

    return {
      FSN: String(mapFieldAlias(raw, ['FSN', 'SKU', 'Product ID', 'Item ID', 'ID']) ?? `ROW-${1 + idx}`),
      City: String(mapFieldAlias(raw, ['City', 'Region', 'Hub', 'Location', 'Zone']) ?? 'All Regions'),
      Vertical: String(
        mapFieldAlias(raw, [
          'Vertical', 'analytic_vertical', 'Analytic Vertical', 'Analytic_Vertical',
          'Category', 'Department', 'Segment',
        ]) ?? 'All Verticals'
      ),
      Brand: String(mapFieldAlias(raw, ['Brand', 'Manufacturer', 'Vendor']) ?? 'Unspecified'),
      Month: String(mapFieldAlias(raw, ['Month', 'Period']) ?? inferredMonth),
      Date: /^\d{4}-\d{2}-\d{2}$/.test(dateRaw) ? dateRaw : '2026-12-01',
      Warehouse: String(mapFieldAlias(raw, ['Warehouse', 'FC', 'Facility']) ?? 'Primary'),
      'Disposal Reason': String(mapFieldAlias(raw, ['Disposal Reason', 'Reason', 'Root Cause']) ?? 'Unspecified'),
      'Recovery Channel': String(mapFieldAlias(raw, ['Recovery Channel', 'Channel']) ?? 'Direct'),
      'Claim Status': String(mapFieldAlias(raw, ['Claim Status', 'Status']) ?? 'Open'),
      'SR Category': String(mapFieldAlias(raw, ['SR Category', 'SR Type']) ?? 'General'),
      'Loss Value': lossVal,
      'Sales Value': salesVal,
      NLC: nlc,
      Units: units,
      'Stock On Hand': Math.round(toNumber(mapFieldAlias(raw, ['Stock On Hand', 'Stock', 'Inventory']), 0)),
      'Aging Days': Math.round(toNumber(mapFieldAlias(raw, ['Aging Days', 'Aging']), 0)),
      'Inventory Value': Math.round(toNumber(mapFieldAlias(raw, ['Inventory Value']), 0)),
      'Disposal Cost': dispCost,
      Salvage: salvage,
      'Recovery Value': recVal,
      'SR Value': srVal,
      'SLA Compliance %': toNumber(mapFieldAlias(raw, ['SLA Compliance %', 'SLA']), 0),
      ...sanitizedExtras,
      _modelId: params.modelId,
    };
  });

  if (params.mode === 'append-model') {
    DATASET = [...DATASET, ...mapped];
    const modelCount = new Set(DATASET.map((r) => r._modelId).filter(Boolean)).size;
    activeDatasetLabel =
      modelCount > 1
        ? `Combined Datasets (${DATASET.length.toLocaleString()} rows)`
        : `${params.datasetName} (${DATASET.length.toLocaleString()} rows)`;
  } else if (params.mode === 'upsert-model') {
    const otherRows = DATASET.filter((r) => r._modelId !== params.modelId);
    DATASET = [...mapped, ...otherRows];
    activeDatasetLabel =
      otherRows.length > 0
        ? `Combined Datasets (${DATASET.length.toLocaleString()} rows)`
        : `${params.datasetName} (${DATASET.length.toLocaleString()} rows)`;
  } else if (params.mode === 'append' && DATASET.length > 0) {
    DATASET = [...mapped, ...DATASET];
    activeDatasetLabel = `Combined Datasets (${DATASET.length.toLocaleString()} rows)`;
  } else {
    DATASET = mapped;
    modelSourceColumnsMap = {};
    activeDatasetLabel = `${params.datasetName} (${DATASET.length.toLocaleString()} rows)`;
  }
  isCustomDatasetActive = DATASET.length > 0;

  const modelRowsForSchema =
    params.mode === 'append-model'
      ? DATASET.filter((r) => r._modelId === params.modelId).slice(0, 50)
      : mapped;
  const sourceColumns = inferSourceColumns(modelRowsForSchema, rawKeys);
  const existingModelCols = modelSourceColumnsMap[params.modelId] || [];
  if (params.mode === 'append-model' && existingModelCols.length > 0) {
    const mergedModelCols = new Map(existingModelCols.map((c) => [c.name, c]));
    for (const sc of sourceColumns) mergedModelCols.set(sc.name, sc);
    modelSourceColumnsMap[params.modelId] = Array.from(mergedModelCols.values());
  } else {
    modelSourceColumnsMap[params.modelId] = sourceColumns;
  }

  if ((params.mode === 'append' || params.mode === 'upsert-model' || params.mode === 'append-model') && activeSourceColumns.length > 0) {
    if (params.mode === 'upsert-model' && DATASET.length === mapped.length) {
      activeSourceColumns = sourceColumns;
    } else {
      const merged = new Map(activeSourceColumns.map((c) => [c.name, c]));
      for (const sc of sourceColumns) merged.set(sc.name, sc);
      activeSourceColumns = Array.from(merged.values());
    }
  } else {
    activeSourceColumns = sourceColumns;
  }

  const sample = (mapped[0] || {}) as Record<string, unknown>;
  const columns = Object.keys(sample)
    .filter((k) => !k.startsWith('_'))
    .map((name) => ({
      name,
      dataType:
        name === 'Date'
          ? ('date' as const)
          : typeof sample[name] === 'number'
            ? ('number' as const)
            : ('string' as const),
    }));

  const modelRowCount = DATASET.reduce((acc, r) => (r._modelId === params.modelId ? acc + 1 : acc), 0);

  return {
    rowCount: DATASET.length,
    modelRowCount,
    columns,
    sourceColumns,
    datasetLabel: activeDatasetLabel,
  };
}

export function removeDatasetByModel(modelId: string): { rowCount: number; datasetLabel: string; sourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }> } {
  DATASET = DATASET.filter((r) => r._modelId !== modelId);
  delete modelSourceColumnsMap[modelId];
  if (DATASET.length === 0) {
    isCustomDatasetActive = false;
    activeDatasetLabel = 'No dataset loaded';
    activeSourceColumns = [];
    modelSourceColumnsMap = {};
  } else {
    isCustomDatasetActive = true;
    activeDatasetLabel = `Active Workspace (${DATASET.length.toLocaleString()} rows)`;
    const combinedCols = new Map<string, { name: string; dataType: 'string' | 'number' | 'date' }>();
    for (const cols of Object.values(modelSourceColumnsMap)) {
      for (const c of cols) combinedCols.set(c.name, c);
    }
    activeSourceColumns = combinedCols.size > 0 ? Array.from(combinedCols.values()) : inferSourceColumns(DATASET, []);
  }
  return {
    rowCount: DATASET.length,
    datasetLabel: activeDatasetLabel,
    sourceColumns: activeSourceColumns,
  };
}

export function clearAllDatasets(): { rowCount: number; datasetLabel: string } {
  DATASET = [];
  savedViews.length = 0;
  isCustomDatasetActive = false;
  activeDatasetLabel = 'No dataset loaded';
  activeSourceColumns = [];
  modelSourceColumnsMap = {};
  return { rowCount: 0, datasetLabel: activeDatasetLabel };
}

export function getDatasetStatus() {
  return {
    isCustomDatasetActive,
    activeDatasetLabel,
    rowCount: DATASET.length,
    sourceColumns: activeSourceColumns,
  };
}

export function exportDataEngineState() {
  return {
    datasetRows: DATASET,
    isCustomDatasetActive,
    activeDatasetLabel,
    activeSourceColumns,
    modelSourceColumnsMap,
    savedViews,
  };
}

export function hydrateDataEngineState(state: {
  datasetRows: UnifiedFactRow[];
  isCustomDatasetActive: boolean;
  activeDatasetLabel: string;
  activeSourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  modelSourceColumnsMap?: Record<string, Array<{ name: string; dataType: 'string' | 'number' | 'date' }>>;
  savedViews: SavedDatasetView[];
}): void {
  DATASET = state.datasetRows || [];
  isCustomDatasetActive = Boolean(state.isCustomDatasetActive && DATASET.length > 0);
  activeDatasetLabel = state.activeDatasetLabel || (DATASET.length > 0 ? `Active Workspace (${DATASET.length.toLocaleString()} rows)` : 'No dataset loaded');
  activeSourceColumns = state.activeSourceColumns || [];
  modelSourceColumnsMap = state.modelSourceColumnsMap || {};
  savedViews.length = 0;
  for (const v of state.savedViews || []) {
    savedViews.push(v);
  }
}

const savedViews: SavedDatasetView[] = [];

export function getSavedViews(): SavedDatasetView[] {
  return savedViews;
}

export function upsertSavedView(view: SavedDatasetView): SavedDatasetView {
  const idx = savedViews.findIndex((v) => v.id === view.id);
  const updated = { ...view, updatedAt: new Date().toISOString() };
  if (idx >= 0) {
    savedViews[idx] = updated;
  } else {
    savedViews.unshift(updated);
  }
  return updated;
}

export function deleteSavedView(id: string): boolean {
  const idx = savedViews.findIndex((v) => v.id === id);
  if (idx < 0) return false;
  savedViews.splice(idx, 1);
  return true;
}

function matchesCustomRule(row: UnifiedFactRow, rule: FilterCondition): boolean {
  const rawVal = (row as unknown as Record<string, string | number | undefined>)[rule.field];
  if (rawVal === undefined) return true;
  const numVal = typeof rawVal === 'number' ? rawVal : Number(rawVal);
  const targetNum = Number(rule.value);

  switch (rule.operator) {
    case 'eq':
      return String(rawVal).toLowerCase() === rule.value.toLowerCase();
    case 'neq':
      return String(rawVal).toLowerCase() !== rule.value.toLowerCase();
    case 'contains':
      return String(rawVal).toLowerCase().includes(rule.value.toLowerCase());
    case 'gt':
      return !Number.isNaN(numVal) && !Number.isNaN(targetNum) && numVal > targetNum;
    case 'gte':
      return !Number.isNaN(numVal) && !Number.isNaN(targetNum) && numVal >= targetNum;
    case 'lt':
      return !Number.isNaN(numVal) && !Number.isNaN(targetNum) && numVal < targetNum;
    case 'lte':
      return !Number.isNaN(numVal) && !Number.isNaN(targetNum) && numVal <= targetNum;
    case 'between': {
      const hi = Number(rule.valueTo ?? rule.value);
      return !Number.isNaN(numVal) && numVal >= targetNum && numVal <= hi;
    }
    case 'in': {
      const set = rule.value
        .split(',')
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean);
      return set.includes(String(rawVal).toLowerCase());
    }
    default:
      return true;
  }
}

export function filterRows(filters: Partial<AnalyticsFilterState>): UnifiedFactRow[] {
  if (DATASET.length === 0) return [];

  const citySet = filters.cities?.length ? new Set(filters.cities) : null;
  const vertSet = filters.verticals?.length ? new Set(filters.verticals) : null;
  const monthSet = filters.months?.length ? new Set(filters.months) : null;
  const modelIdSet = filters.modelIds?.length ? new Set(filters.modelIds) : null;
  const minLoss = filters.minLoss ?? null;
  const searchFsn = filters.searchFsn?.trim().toLowerCase() || '';
  const dateFrom = filters.dateFrom && filters.dateFrom !== '2026-01-01' ? filters.dateFrom : '';
  const dateTo = filters.dateTo && filters.dateTo !== '2026-12-31' ? filters.dateTo : '';
  const customRules = filters.customRules || [];

  const result: UnifiedFactRow[] = [];
  for (let i = 0; i < DATASET.length; i++) {
    const r = DATASET[i];
    if (modelIdSet && !modelIdSet.has(r._modelId || '')) continue;
    if (citySet && !citySet.has(r.City)) continue;
    if (vertSet && !vertSet.has(r.Vertical)) continue;
    if (monthSet && !monthSet.has(r.Month)) continue;
    if (minLoss !== null && r['Loss Value'] <= minLoss) continue;
    if (dateFrom && r.Date < dateFrom) continue;
    if (dateTo && r.Date > dateTo) continue;
    if (searchFsn) {
      const matchAny = Object.entries(r).some(
        ([k, v]) => !k.startsWith('_') && String(v ?? '').toLowerCase().includes(searchFsn)
      );
      if (!matchAny) continue;
    }
    let ok = true;
    for (let j = 0; j < customRules.length; j++) {
      if (!matchesCustomRule(r, customRules[j])) {
        ok = false;
        break;
      }
    }
    if (ok) result.push(r);
  }
  return result;
}

export function getCascadingOptions(filters: Partial<AnalyticsFilterState>): CascadingOptions {
  if (DATASET.length === 0) {
    return { cities: [], verticals: [], months: [], brands: [] };
  }
  const cityRows = filterRows({ ...filters, cities: [] });
  const vertRows = filterRows({ ...filters, verticals: [] });
  const monthRows = filterRows({ ...filters, months: [] });

  const cities = Array.from(new Set(cityRows.map((r) => r.City))).sort();
  const verticals = Array.from(new Set(vertRows.map((r) => r.Vertical))).sort();
  const monthPresent = new Set(monthRows.map((r) => r.Month));
  const months = MONTHS.filter((m) => monthPresent.has(m));
  const brands = Array.from(new Set(vertRows.map((r) => r.Brand))).sort();

  return { cities, verticals, months, brands };
}

export function computeKpis(filters: Partial<AnalyticsFilterState>): KpiSummary {
  const t0 = performance.now();
  const rows = filterRows(filters);

  if (rows.length === 0) {
    return {
      totalLoss: 0,
      totalRecovery: 0,
      netImpact: 0,
      lossPct: 0,
      recoveryPct: 0,
      totalRecords: 0,
      virtualScaleRecords: 0,
      salesValue: 0,
      units: 0,
      queryTimeMs: Number((performance.now() - t0).toFixed(2)),
      engineMode: 'Columnar Arrow + DuckDB-WASM',
    };
  }

  let totalLoss = 0;
  let totalRecovery = 0;
  let salesValue = 0;
  let units = 0;

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    totalLoss += r['Loss Value'];
    totalRecovery += r['Recovery Value'];
    salesValue += r['Sales Value'];
    units += r.Units;
  }

  const netImpact = totalRecovery - totalLoss;
  const lossPct = salesValue > 0 ? (totalLoss / salesValue) * 100 : 0;
  const recoveryPct = totalLoss > 0 ? (totalRecovery / totalLoss) * 100 : 0;

  return {
    totalLoss,
    totalRecovery,
    netImpact,
    lossPct: Number(lossPct.toFixed(2)),
    recoveryPct: Number(recoveryPct.toFixed(2)),
    totalRecords: rows.length,
    virtualScaleRecords: rows.length,
    salesValue,
    units,
    queryTimeMs: Number((performance.now() - t0).toFixed(2)),
    engineMode: 'Columnar Arrow + DuckDB-WASM',
  };
}

export function computeCharts(filters: Partial<AnalyticsFilterState>): ChartPayloads {
  const rows = filterRows(filters);

  if (rows.length === 0) {
    return {
      byCity: [],
      byMonth: [],
      byVertical: [],
      heatmap: [],
      waterfall: [],
      treemap: [],
      sankey: { nodes: [], links: [] },
    };
  }

  const cityMap = new Map<string, { lossValue: number; recoveryValue: number; salesValue: number; units: number }>();
  const monthMap = new Map<string, { lossValue: number; recoveryValue: number; salesValue: number }>();
  const vertMap = new Map<string, { lossValue: number; recoveryValue: number }>();
  const heatMap = new Map<string, number>();
  const treeMap = new Map<string, Map<string, number>>();
  const sankeyLinks = new Map<string, number>();

  let totalLossAll = 0;
  let totalSr = 0;
  let totalSalvage = 0;
  let totalDisposal = 0;

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const loss = r['Loss Value'];
    const rec = r['Recovery Value'];
    totalLossAll += loss;
    totalSr += r['SR Value'];
    totalSalvage += r.Salvage;
    totalDisposal += r['Disposal Cost'];

    const c = cityMap.get(r.City) || { lossValue: 0, recoveryValue: 0, salesValue: 0, units: 0 };
    c.lossValue += loss;
    c.recoveryValue += rec;
    c.salesValue += r['Sales Value'];
    c.units += r.Units;
    cityMap.set(r.City, c);

    const m = monthMap.get(r.Month) || { lossValue: 0, recoveryValue: 0, salesValue: 0 };
    m.lossValue += loss;
    m.recoveryValue += rec;
    m.salesValue += r['Sales Value'];
    monthMap.set(r.Month, m);

    const v = vertMap.get(r.Vertical) || { lossValue: 0, recoveryValue: 0 };
    v.lossValue += loss;
    v.recoveryValue += rec;
    vertMap.set(r.Vertical, v);

    const hk = `${r.City}__${r.Vertical}`;
    heatMap.set(hk, (heatMap.get(hk) || 0) + loss);

    let bMap = treeMap.get(r.Vertical);
    if (!bMap) {
      bMap = new Map();
      treeMap.set(r.Vertical, bMap);
    }
    bMap.set(r.Brand, (bMap.get(r.Brand) || 0) + loss);

    const sk1 = `${r.Vertical}->${r['Disposal Reason']}`;
    sankeyLinks.set(sk1, (sankeyLinks.get(sk1) || 0) + loss);
    const sk2 = `${r['Disposal Reason']}->${r['Recovery Channel']}`;
    sankeyLinks.set(sk2, (sankeyLinks.get(sk2) || 0) + rec);
  }

  const byCity = Array.from(cityMap.entries())
    .map(([city, d]) => ({
      city,
      lossValue: d.lossValue,
      recoveryValue: d.recoveryValue,
      netImpact: d.recoveryValue - d.lossValue,
      salesValue: d.salesValue,
      units: d.units,
    }))
    .sort((a, b) => b.lossValue - a.lossValue);

  const byMonth = Array.from(monthMap.entries()).map(([month, d]) => ({
    month,
    lossValue: d.lossValue,
    recoveryValue: d.recoveryValue,
    netImpact: d.recoveryValue - d.lossValue,
    lossPct: d.salesValue > 0 ? Number(((d.lossValue / d.salesValue) * 100).toFixed(2)) : 0,
  }));

  const byVertical = Array.from(vertMap.entries())
    .map(([vertical, d]) => ({
      vertical,
      lossValue: d.lossValue,
      recoveryValue: d.recoveryValue,
      sharePct: totalLossAll > 0 ? Number(((d.lossValue / totalLossAll) * 100).toFixed(1)) : 0,
    }))
    .sort((a, b) => b.lossValue - a.lossValue);

  const heatmap: ChartPayloads['heatmap'] = [];
  for (const [k, lossValue] of heatMap.entries()) {
    const [city, vertical] = k.split('__');
    heatmap.push({ city, vertical, lossValue });
  }

  const netResidual = totalLossAll - totalSr - totalSalvage + totalDisposal;
  const waterfall: ChartPayloads['waterfall'] = [
    { step: 'Gross Loss', value: totalLossAll, type: 'total' },
    { step: 'Disposal Cost', value: totalDisposal, type: 'increase' },
    { step: 'SR Claims', value: -totalSr, type: 'decrease' },
    { step: 'Salvage', value: -totalSalvage, type: 'decrease' },
    { step: 'Net Exposure', value: Math.max(0, netResidual), type: 'total' },
  ];

  const treemap: ChartPayloads['treemap'] = Array.from(treeMap.entries()).map(([name, brands]) => {
    const children = Array.from(brands.entries())
      .map(([bName, val]) => ({ name: bName, value: val }))
      .sort((a, b) => b.value - a.value);
    return {
      name,
      value: children.reduce((sum, c) => sum + c.value, 0),
      children,
    };
  });

  const nodeNames = new Set<string>();
  const links: Array<{ source: string; target: string; value: number }> = [];
  for (const [k, value] of sankeyLinks.entries()) {
    const [source, target] = k.split('->');
    if (value > 0 && source !== target) {
      nodeNames.add(source);
      nodeNames.add(target);
      links.push({ source, target, value });
    }
  }

  return {
    byCity,
    byMonth,
    byVertical,
    heatmap,
    waterfall,
    treemap,
    sankey: {
      nodes: Array.from(nodeNames).map((name) => ({ name })),
      links,
    },
  };
}

export function computePivot(
  filters: Partial<AnalyticsFilterState>,
  rowField = 'City',
  colField = 'Month',
  valueField = 'Loss Value',
  formulas?: CalculatedField[],
  joins?: DatasetJoinSpec[]
): PivotResponse {
  const t0 = performance.now();
  const filtered = applyDatasetJoins(filterRows(filters), joins);

  const compiledFormulas = (formulas || [])
    .filter((f) => f.expression.trim().length > 0)
    .map((f) => ({
      spec: f,
      compiled: compileFormula(f.expression),
    }))
    .filter((f) => f.compiled.valid);

  const rows = filtered.map((r) => {
    const rec = { ...(r as unknown as Record<string, string | number>) };
    for (const cf of compiledFormulas) {
      const val = cf.compiled.evaluate(rec);
      rec[cf.spec.name] = cf.spec.format === 'percent' ? Number((val * 100).toFixed(2)) : Number(val.toFixed(2));
    }
    return rec as unknown as UnifiedFactRow;
  });

  if (rows.length === 0) {
    return {
      rowField,
      colField,
      valueField,
      columns: [],
      rows: [],
      columnTotals: {},
      grandTotal: 0,
      queryTimeMs: Number((performance.now() - t0).toFixed(2)),
    };
  }

  const colSet = new Set<string>();
  const rowMap = new Map<
    string,
    {
      cells: Map<string, { value: number; count: number }>;
      total: number;
      fsnMap: Map<string, PivotDrillItem>;
    }
  >();

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const rec = r as unknown as Record<string, string | number | undefined>;
    const rKey = String(rec[rowField] ?? 'Other');
    const cKey = String(rec[colField] ?? 'Other');
    const val = Number(rec[valueField] ?? 0);

    colSet.add(cKey);
    let entry = rowMap.get(rKey);
    if (!entry) {
      entry = { cells: new Map(), total: 0, fsnMap: new Map() };
      rowMap.set(rKey, entry);
    }

    const cell = entry.cells.get(cKey) || { value: 0, count: 0 };
    cell.value += val;
    cell.count += 1;
    entry.cells.set(cKey, cell);
    entry.total += val;

    const existingDrill = entry.fsnMap.get(r.FSN);
    if (existingDrill) {
      existingDrill.lossValue += r['Loss Value'];
      existingDrill.recoveryValue += r['Recovery Value'];
      existingDrill.netImpact += r['Recovery Value'] - r['Loss Value'];
      existingDrill.units += r.Units;
    } else {
      entry.fsnMap.set(r.FSN, {
        fsn: r.FSN,
        vertical: r.Vertical,
        brand: r.Brand,
        lossValue: r['Loss Value'],
        recoveryValue: r['Recovery Value'],
        netImpact: r['Recovery Value'] - r['Loss Value'],
        units: r.Units,
      });
    }
  }

  const columns =
    colField === 'Month'
      ? MONTHS.filter((m) => colSet.has(m))
      : Array.from(colSet).sort();

  const columnTotals: Record<string, number> = {};
  for (const c of columns) columnTotals[c] = 0;

  let grandTotal = 0;
  const pivotRows: PivotRow[] = Array.from(rowMap.entries())
    .map(([rowKey, entry]) => {
      const cellsObj: Record<string, { value: number; count: number }> = {};
      for (const c of columns) {
        const cell = entry.cells.get(c) || { value: 0, count: 0 };
        cellsObj[c] = cell;
        columnTotals[c] += cell.value;
      }
      grandTotal += entry.total;
      const drillItems = Array.from(entry.fsnMap.values())
        .sort((a, b) => b.lossValue - a.lossValue)
        .slice(0, 12);

      return {
        rowKey,
        cells: cellsObj,
        total: entry.total,
        drillItems,
      };
    })
    .sort((a, b) => b.total - a.total);

  return {
    rowField,
    colField,
    valueField,
    columns,
    rows: pivotRows,
    columnTotals,
    grandTotal,
    queryTimeMs: Number((performance.now() - t0).toFixed(2)),
  };
}

const GENERIC_DEFAULTS = new Set(['Unspecified', 'All Regions', 'All Verticals', 'Primary', 'Open', 'Direct', 'General']);

function readFieldInsensitive(row: Record<string, unknown>, fieldName: string): unknown {
  if (fieldName in row && row[fieldName] !== undefined) return row[fieldName];
  const lower = fieldName.trim().toLowerCase();
  for (const k of Object.keys(row)) {
    if (!k.startsWith('_') && k.trim().toLowerCase() === lower) {
      return row[k];
    }
  }
  return undefined;
}

function buildCompositeKey(row: UnifiedFactRow, keys: string[]): string | null {
  if (keys.length === 0) return null;
  const parts: string[] = [];
  let hasAnyNonEmpty = false;
  for (const k of keys) {
    const raw = readFieldInsensitive(row as Record<string, unknown>, k);
    const norm = String(raw ?? '').trim().replace(/\s+/g, ' ').toLowerCase();
    if (norm.length > 0) hasAnyNonEmpty = true;
    parts.push(norm);
  }
  return hasAnyNonEmpty ? parts.join('\u0001') : null;
}

function getModelSourceColMeta(modelId: string | undefined, rows: UnifiedFactRow[]): Array<{ name: string; dataType: 'string' | 'number' | 'date' }> {
  if (modelId && modelSourceColumnsMap[modelId]?.length) {
    return modelSourceColumnsMap[modelId];
  }
  const activeLower = new Set(activeSourceColumns.map((c) => c.name.toLowerCase()));
  if (activeLower.size > 0) return activeSourceColumns;
  return inferSourceColumns(rows, []);
}

const CANONICAL_NUMERIC_FIELDS = [
  'Loss Value',
  'Sales Value',
  'NLC',
  'Units',
  'Stock On Hand',
  'Aging Days',
  'Inventory Value',
  'Disposal Cost',
  'Salvage',
  'Recovery Value',
  'SR Value',
  'SLA Compliance %',
];

function ownsCanonicalMetric(colSet: Set<string>, kind: 'loss' | 'sales' | 'nlc' | 'units' | 'recovery'): boolean {
  for (const name of colSet) {
    const low = name.trim().toLowerCase();
    if (kind === 'loss' && (low.includes('loss') || low === 'amount' || low === 'damage value' || low === 'shrinkage')) return true;
    if (kind === 'sales' && (low.includes('sales') || low === 'revenue' || low === 'gmv' || low === 'turnover')) return true;
    if (kind === 'nlc' && (low === 'nlc' || low === 'cost' || low === 'unit cost' || low === 'price')) return true;
    if (kind === 'units' && (low === 'units' || low === 'qty' || low === 'quantity')) return true;
    if (kind === 'recovery' && (low.includes('recovery') || low === 'salvage' || low.startsWith('sr'))) return true;
  }
  return false;
}

function aggregatePartitionByKeys(
  partition: UnifiedFactRow[],
  keys: string[],
  modelCols: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>
): UnifiedFactRow[] {
  if (partition.length === 0) return [];
  const keyLowerSet = new Set(keys.map((k) => k.trim().toLowerCase()));
  const numCols = new Set<string>(CANONICAL_NUMERIC_FIELDS);
  for (const col of modelCols) {
    if (col.dataType === 'number' && !keyLowerSet.has(col.name.trim().toLowerCase())) {
      numCols.add(col.name);
    }
  }
  for (let i = 0; i < Math.min(partition.length, 50); i++) {
    for (const [k, v] of Object.entries(partition[i])) {
      if (!k.startsWith('_') && typeof v === 'number' && !keyLowerSet.has(k.trim().toLowerCase())) {
        numCols.add(k);
      }
    }
  }

  const groups = new Map<string, UnifiedFactRow>();
  const unkeyed: UnifiedFactRow[] = [];

  for (const row of partition) {
    const ck = buildCompositeKey(row, keys);
    if (!ck) {
      unkeyed.push(row);
      continue;
    }
    const existing = groups.get(ck);
    if (!existing) {
      const clone = { ...row } as Record<string, string | number | undefined>;
      for (const nc of numCols) {
        clone[nc] = toNumber(clone[nc], 0);
      }
      groups.set(ck, clone as UnifiedFactRow);
    } else {
      const target = existing as Record<string, string | number | undefined>;
      const src = row as Record<string, string | number | undefined>;
      for (const nc of numCols) {
        if (nc === 'SLA Compliance %') continue;
        target[nc] = Number((toNumber(target[nc], 0) + toNumber(src[nc], 0)).toFixed(4));
      }
      // Keep non-generic / non-empty key or dimension labels
      for (const k of keys) {
        const curVal = String(target[k] ?? '').trim();
        const nextVal = String(src[k] ?? '').trim();
        if (!curVal && nextVal) target[k] = src[k];
      }
      for (const col of modelCols) {
        if (col.dataType !== 'number' && !keyLowerSet.has(col.name.trim().toLowerCase())) {
          const curVal = String(target[col.name] ?? '').trim();
          const nextVal = String(src[col.name] ?? '').trim();
          if ((!curVal || GENERIC_DEFAULTS.has(curVal)) && nextVal && !GENERIC_DEFAULTS.has(nextVal)) {
            target[col.name] = src[col.name];
          }
        }
      }
    }
  }

  return [...groups.values(), ...unkeyed];
}

function mergeJoinedRows(
  left: UnifiedFactRow | null,
  right: UnifiedFactRow | null,
  leftTablePrefix: string,
  rightTablePrefix: string,
  leftCols: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>,
  rightCols: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>,
  leftKeys: string[],
  rightKeys: string[]
): UnifiedFactRow {
  const leftColSet = new Set(leftCols.map((c) => c.name));
  const rightColSet = new Set(rightCols.map((c) => c.name));
  const base = { ...(left || right || {}) } as Record<string, string | number | undefined>;

  if (left && !right) {
    // Left-only row: attach left scoped keys & zero out numeric columns exclusive to right
    for (const c of leftCols) {
      base[`${leftTablePrefix}.${c.name}`] = (left as Record<string, string | number | undefined>)[c.name];
    }
    for (let i = 0; i < rightKeys.length; i++) {
      const rk = rightKeys[i];
      const lk = leftKeys[i] ?? leftKeys[0] ?? rk;
      if (rk && lk && (base[rk] === undefined || base[rk] === '')) {
        base[rk] = readFieldInsensitive(left as Record<string, unknown>, lk) as string | number | undefined;
      }
    }
    for (const c of rightCols) {
      if (c.dataType === 'number' && !leftColSet.has(c.name)) {
        base[c.name] = 0;
        base[`${rightTablePrefix}.${c.name}`] = 0;
      }
    }
    return base as UnifiedFactRow;
  }

  if (!left && right) {
    // Right-only row: attach right scoped keys, map rightKeys -> leftKeys if names differ, zero out left-only metrics
    for (const c of rightCols) {
      base[`${rightTablePrefix}.${c.name}`] = (right as Record<string, string | number | undefined>)[c.name];
    }
    for (let i = 0; i < leftKeys.length; i++) {
      const lk = leftKeys[i];
      const rk = rightKeys[i] ?? rightKeys[0] ?? lk;
      if (lk && rk && (base[lk] === undefined || base[lk] === '')) {
        base[lk] = readFieldInsensitive(right as Record<string, unknown>, rk) as string | number | undefined;
      }
    }
    for (const c of leftCols) {
      if (c.dataType === 'number' && !rightColSet.has(c.name)) {
        base[c.name] = 0;
        base[`${leftTablePrefix}.${c.name}`] = 0;
      }
    }
    return base as UnifiedFactRow;
  }

  if (left && right) {
    const leftRec = left as Record<string, string | number | undefined>;
    const rightRec = right as Record<string, string | number | undefined>;

    for (const c of leftCols) {
      if (leftRec[c.name] !== undefined) {
        base[`${leftTablePrefix}.${c.name}`] = leftRec[c.name];
      }
    }

    const leftOwnsLoss = ownsCanonicalMetric(leftColSet, 'loss');
    const rightOwnsLoss = ownsCanonicalMetric(rightColSet, 'loss');
    const leftOwnsSales = ownsCanonicalMetric(leftColSet, 'sales');
    const rightOwnsSales = ownsCanonicalMetric(rightColSet, 'sales');
    const leftOwnsNlc = ownsCanonicalMetric(leftColSet, 'nlc');
    const rightOwnsNlc = ownsCanonicalMetric(rightColSet, 'nlc');
    const leftOwnsUnits = ownsCanonicalMetric(leftColSet, 'units');
    const rightOwnsUnits = ownsCanonicalMetric(rightColSet, 'units');
    const leftOwnsRec = ownsCanonicalMetric(leftColSet, 'recovery');
    const rightOwnsRec = ownsCanonicalMetric(rightColSet, 'recovery');

    for (const [k, v] of Object.entries(rightRec)) {
      if (k.startsWith('_')) continue;
      base[`${rightTablePrefix}.${k}`] = v;

      const cur = base[k];
      const curIsEmpty =
        cur === undefined ||
        cur === '' ||
        (typeof cur === 'string' && GENERIC_DEFAULTS.has(cur));

      // Ownership-aware merge for canonical metrics so Left's zero default never hides Right's real metric
      if (k === 'Sales Value' && !leftOwnsSales && rightOwnsSales) {
        base[k] = v;
        continue;
      }
      if (k === 'Loss Value' && !leftOwnsLoss && rightOwnsLoss) {
        base[k] = v;
        continue;
      }
      if (k === 'NLC' && !leftOwnsNlc && rightOwnsNlc) {
        base[k] = v;
        continue;
      }
      if (k === 'Units' && !leftOwnsUnits && rightOwnsUnits) {
        base[k] = v;
        continue;
      }
      if ((k === 'Recovery Value' || k === 'SR Value' || k === 'Salvage') && !leftOwnsRec && rightOwnsRec) {
        base[k] = v;
        continue;
      }

      if (curIsEmpty || (rightColSet.has(k) && !leftColSet.has(k))) {
        base[k] = v;
      }
    }

    // Ensure key alignment when leftKeys and rightKeys differ in casing/naming
    for (let i = 0; i < leftKeys.length; i++) {
      const lk = leftKeys[i];
      const rk = rightKeys[i] ?? rightKeys[0] ?? lk;
      if ((base[lk] === undefined || base[lk] === '') && rk) {
        base[lk] = readFieldInsensitive(rightRec, rk) as string | number | undefined;
      }
    }
  }

  return base as UnifiedFactRow;
}

export function applyDatasetJoins(rows: UnifiedFactRow[], joins?: DatasetJoinSpec[]): UnifiedFactRow[] {
  if (!joins || joins.length === 0 || rows.length === 0) return rows;

  const MAX_JOINED_ROWS = 50_000;
  let currentRows = rows;

  for (const j of joins) {
    const leftKeys = (j.leftKeys && j.leftKeys.length > 0 ? j.leftKeys : [j.leftKey]).filter(Boolean);
    const rightKeys = (j.rightKeys && j.rightKeys.length > 0 ? j.rightKeys : [j.rightKey]).filter(Boolean);
    if (leftKeys.length === 0 || rightKeys.length === 0) continue;

    const hasDistinctModels =
      j.leftModelId &&
      j.rightModelId &&
      j.leftModelId !== j.rightModelId &&
      currentRows.some((r) => r._modelId === j.leftModelId || r._modelId === '__joined__') &&
      rows.some((r) => r._modelId === j.rightModelId);

    const rawLeftPartition = hasDistinctModels
      ? currentRows.filter((r) => r._modelId === j.leftModelId || r._modelId === '__joined__' || !r._modelId)
      : currentRows;
    const rawRightPartition = hasDistinctModels
      ? rows.filter((r) => r._modelId === j.rightModelId)
      : rows;

    if (rawLeftPartition.length === 0 && rawRightPartition.length === 0) continue;

    const leftCols = getModelSourceColMeta(j.leftModelId, rawLeftPartition);
    const rightCols = getModelSourceColMeta(j.rightModelId, rawRightPartition);

    const useAggregate = j.combineMode === 'aggregate';
    const leftPartition = useAggregate
      ? aggregatePartitionByKeys(rawLeftPartition, leftKeys, leftCols)
      : rawLeftPartition;
    const rightPartition = useAggregate
      ? aggregatePartitionByKeys(rawRightPartition, rightKeys, rightCols)
      : rawRightPartition;

    if (leftPartition.length === 0 && rightPartition.length === 0) continue;

    const rightIndex = new Map<string, UnifiedFactRow[]>();
    for (const r of rightPartition) {
      const keyVal = buildCompositeKey(r, rightKeys);
      if (!keyVal) continue;
      const bucket = rightIndex.get(keyVal);
      if (bucket) bucket.push(r);
      else rightIndex.set(keyVal, [r]);
    }

    const joined: UnifiedFactRow[] = [];
    const matchedRightRows = new Set<UnifiedFactRow>();

    for (const l of leftPartition) {
      const keyVal = buildCompositeKey(l, leftKeys);
      const matches = keyVal ? rightIndex.get(keyVal) : undefined;
      if (matches && matches.length > 0) {
        for (const r of matches) {
          matchedRightRows.add(r);
          const merged = mergeJoinedRows(l, r, j.leftTable, j.rightTable, leftCols, rightCols, leftKeys, rightKeys);
          merged._modelId = '__joined__';
          joined.push(merged);
          if (joined.length >= MAX_JOINED_ROWS) break;
        }
      } else if (j.joinType === 'LEFT' || j.joinType === 'FULL') {
        const mergedLeft = mergeJoinedRows(l, null, j.leftTable, j.rightTable, leftCols, rightCols, leftKeys, rightKeys);
        mergedLeft._modelId = '__joined__';
        joined.push(mergedLeft);
      }
      if (joined.length >= MAX_JOINED_ROWS) break;
    }

    if ((j.joinType === 'RIGHT' || j.joinType === 'FULL') && joined.length < MAX_JOINED_ROWS) {
      for (const r of rightPartition) {
        if (!matchedRightRows.has(r)) {
          const mergedRight = mergeJoinedRows(null, r, j.leftTable, j.rightTable, leftCols, rightCols, leftKeys, rightKeys);
          mergedRight._modelId = '__joined__';
          joined.push(mergedRight);
          if (joined.length >= MAX_JOINED_ROWS) break;
        }
      }
    }

    currentRows = joined;
  }

  return currentRows;
}

function groupRowsMultiColumn(rows: UnifiedFactRow[], groupByFields: string[]): UnifiedFactRow[] {
  if (!groupByFields.length || rows.length === 0) return rows;

  const groupKeyLowerSet = new Set(groupByFields.map((f) => f.trim().toLowerCase()));
  const numericFields = new Set<string>();
  for (const col of activeSourceColumns) {
    if (col.dataType === 'number' && !groupKeyLowerSet.has(col.name.trim().toLowerCase())) {
      numericFields.add(col.name);
    }
  }
  if (numericFields.size === 0) {
    for (const nf of CANONICAL_NUMERIC_FIELDS) {
      if (!groupKeyLowerSet.has(nf.toLowerCase())) numericFields.add(nf);
    }
  } else {
    for (let i = 0; i < Math.min(rows.length, 50); i++) {
      for (const [k, v] of Object.entries(rows[i])) {
        if (
          !k.startsWith('_') &&
          !k.includes('.') &&
          typeof v === 'number' &&
          !groupKeyLowerSet.has(k.trim().toLowerCase()) &&
          (activeSourceColumns.some((sc) => sc.name === k) || v !== 0)
        ) {
          numericFields.add(k);
        }
      }
    }
  }

  const buckets = new Map<string, UnifiedFactRow & { Records: number }>();
  for (const row of rows) {
    const rawRec = row as Record<string, unknown>;
    const keyParts = groupByFields.map((f) =>
      String(readFieldInsensitive(rawRec, f) ?? '').trim().replace(/\s+/g, ' ').toLowerCase()
    );
    const ck = keyParts.join('\u0001');
    const existing = buckets.get(ck);
    if (!existing) {
      const init: Record<string, string | number | undefined> = { Records: 1 };
      for (const f of groupByFields) {
        const val = readFieldInsensitive(rawRec, f);
        init[f] = val !== undefined && val !== null && String(val).trim() !== '' ? String(val).trim() : 'Unspecified';
      }
      for (const nf of numericFields) {
        if (nf in rawRec || activeSourceColumns.some((c) => c.name === nf && c.dataType === 'number')) {
          init[nf] = toNumber(rawRec[nf], 0);
        }
      }
      buckets.set(ck, init as UnifiedFactRow & { Records: number });
    } else {
      existing.Records += 1;
      const target = existing as Record<string, string | number | undefined>;
      for (const nf of numericFields) {
        if (nf === 'SLA Compliance %') continue;
        if (nf in rawRec || nf in target) {
          target[nf] = Number((toNumber(target[nf], 0) + toNumber(rawRec[nf], 0)).toFixed(4));
        }
      }
    }
  }

  return Array.from(buckets.values());
}

export function queryGridPage(params: {
  filters: Partial<AnalyticsFilterState>;
  page: number;
  pageSize: number;
  sortBy?: string;
  sortDir?: 'asc' | 'desc';
  selectedColumns?: SelectedColumnSpec[];
  formulas?: CalculatedField[];
  joins?: DatasetJoinSpec[];
  groupBy?: string[];
}): GridPageResponse {
  const t0 = performance.now();
  const joined = applyDatasetJoins(filterRows(params.filters), params.joins);
  const groupFields = (params.groupBy || []).map((g) => g.trim()).filter(Boolean);
  const workingRows = groupFields.length > 0 ? groupRowsMultiColumn(joined, groupFields) : joined;
  const daxQuery = generateDaxQuery(params.selectedColumns || [], params.filters, params.joins, params.pageSize || 100);

  if (workingRows.length === 0) {
    return {
      rows: [],
      totalRows: 0,
      virtualScaleRows: 0,
      page: 1,
      pageSize: params.pageSize || 100,
      queryTimeMs: Number((performance.now() - t0).toFixed(2)),
      daxQuery,
    };
  }

  const compiledFormulas = (params.formulas || [])
    .filter((f) => f.expression.trim().length > 0)
    .map((f) => ({
      spec: f,
      compiled: compileFormula(f.expression),
    }))
    .filter((f) => f.compiled.valid);

  const nonPercentFormulas = compiledFormulas.filter((cf) => cf.spec.format !== 'percent' && !cf.spec.name.includes('%'));
  const percentFormulas = compiledFormulas.filter((cf) => cf.spec.format === 'percent' || cf.spec.name.includes('%'));

  const page = Math.max(1, params.page || 1);
  const pageSize = Math.min(500, Math.max(20, params.pageSize || 100));

  const sortBy = params.sortBy || groupFields[0] || activeSourceColumns[0]?.name || 'Loss Value';
  const sortDir = params.sortDir === 'asc' ? 1 : -1;

  const calcSorter = compiledFormulas.find((f) => f.spec.name === sortBy);
  const sorted = [...workingRows].sort((a, b) => {
    const va = calcSorter
      ? calcSorter.compiled.evaluate(a as unknown as Record<string, string | number>)
      : (a as unknown as Record<string, string | number | undefined>)[sortBy];
    const vb = calcSorter
      ? calcSorter.compiled.evaluate(b as unknown as Record<string, string | number>)
      : (b as unknown as Record<string, string | number | undefined>)[sortBy];

    if (typeof va === 'number' && typeof vb === 'number') {
      return (va - vb) * sortDir;
    }
    return String(va ?? '').localeCompare(String(vb ?? '')) * sortDir;
  });

  const start = (page - 1) * pageSize;
  const slice = sorted.slice(start, start + pageSize);

  // Deduplicate selectedColumns by alias while keeping all candidate table lookups per alias
  const aliasGroups = new Map<string, SelectedColumnSpec[]>();
  for (const c of params.selectedColumns || []) {
    const list = aliasGroups.get(c.alias) || [];
    list.push(c);
    aliasGroups.set(c.alias, list);
  }

  const projectedRows = slice.map((r) => {
    const raw = r as unknown as Record<string, string | number>;
    const out: Record<string, string | number> = {};

    if (groupFields.length > 0) {
      for (const gf of groupFields) {
        out[gf] = raw[gf] ?? '';
      }
      out.Records = Number(raw.Records ?? 1);
      const seenNum = new Set<string>([...groupFields, 'Records']);
      if (aliasGroups.size > 0) {
        for (const [alias, specs] of aliasGroups.entries()) {
          if (specs[0]?.dataType !== 'number' || seenNum.has(alias)) continue;
          const colVal = specs.map((c) => raw[c.columnName]).find((v) => v !== undefined);
          if (colVal !== undefined) {
            seenNum.add(alias);
            out[alias] = Number(colVal);
          }
        }
      }
      for (const sc of activeSourceColumns) {
        if (sc.dataType === 'number' && !seenNum.has(sc.name) && raw[sc.name] !== undefined) {
          seenNum.add(sc.name);
          out[sc.name] = Number(raw[sc.name]);
        }
      }
      if (seenNum.size === groupFields.length + 1) {
        for (const k of Object.keys(raw)) {
          if (!k.startsWith('_') && !k.includes('.') && !seenNum.has(k) && typeof raw[k] === 'number') {
            seenNum.add(k);
            out[k] = Number(raw[k]);
          }
        }
      }
    } else if (aliasGroups.size > 0) {
      for (const [alias, specs] of aliasGroups.entries()) {
        let resolved: string | number | undefined;
        for (const c of specs) {
          const scopedKey = `${c.tableName}.${c.columnName}`;
          const candidate = raw[scopedKey] !== undefined && raw[scopedKey] !== '' ? raw[scopedKey] : raw[c.columnName];
          if (candidate !== undefined && candidate !== '') {
            resolved = candidate;
            break;
          }
        }
        if (resolved === undefined) {
          resolved = specs[0]?.dataType === 'number' ? 0 : '';
        }
        out[alias] = resolved;
      }
    } else if (activeSourceColumns.length > 0) {
      for (const sc of activeSourceColumns) {
        out[sc.name] = raw[sc.name] ?? (sc.dataType === 'number' ? 0 : '');
      }
    } else {
      for (const [k, v] of Object.entries(raw)) {
        if (!k.startsWith('_')) out[k] = v;
      }
    }

    for (const cf of compiledFormulas) {
      const val = cf.compiled.evaluate({ ...raw, ...out });
      out[cf.spec.name] = cf.spec.format === 'percent' ? Number((val * 100).toFixed(2)) : Number(val.toFixed(2));
    }
    return out;
  });

  const columnTotals: Record<string, number> = {};
  for (const r of workingRows) {
    const raw = r as unknown as Record<string, string | number>;
    const out: Record<string, string | number> = {};

    if (groupFields.length > 0) {
      for (const gf of groupFields) {
        out[gf] = raw[gf] ?? '';
      }
      out.Records = Number(raw.Records ?? 1);
      const seenNum = new Set<string>([...groupFields, 'Records']);
      if (aliasGroups.size > 0) {
        for (const [alias, specs] of aliasGroups.entries()) {
          if (specs[0]?.dataType !== 'number' || seenNum.has(alias)) continue;
          const colVal = specs.map((c) => raw[c.columnName]).find((v) => v !== undefined);
          if (colVal !== undefined) {
            seenNum.add(alias);
            out[alias] = Number(colVal);
          }
        }
      }
      for (const sc of activeSourceColumns) {
        if (sc.dataType === 'number' && !seenNum.has(sc.name) && raw[sc.name] !== undefined) {
          seenNum.add(sc.name);
          out[sc.name] = Number(raw[sc.name]);
        }
      }
      if (seenNum.size === groupFields.length + 1) {
        for (const k of Object.keys(raw)) {
          if (!k.startsWith('_') && !k.includes('.') && !seenNum.has(k) && typeof raw[k] === 'number') {
            seenNum.add(k);
            out[k] = Number(raw[k]);
          }
        }
      }
    } else if (aliasGroups.size > 0) {
      for (const [alias, specs] of aliasGroups.entries()) {
        let resolved: string | number | undefined;
        for (const c of specs) {
          const scopedKey = `${c.tableName}.${c.columnName}`;
          const candidate = raw[scopedKey] !== undefined && raw[scopedKey] !== '' ? raw[scopedKey] : raw[c.columnName];
          if (candidate !== undefined && candidate !== '') {
            resolved = candidate;
            break;
          }
        }
        if (resolved === undefined) {
          resolved = specs[0]?.dataType === 'number' ? 0 : '';
        }
        out[alias] = resolved;
      }
    } else if (activeSourceColumns.length > 0) {
      for (const sc of activeSourceColumns) {
        out[sc.name] = raw[sc.name] ?? (sc.dataType === 'number' ? 0 : '');
      }
    } else {
      for (const [k, v] of Object.entries(raw)) {
        if (!k.startsWith('_')) out[k] = v;
      }
    }

    for (const cf of nonPercentFormulas) {
      const val = cf.compiled.evaluate({ ...raw, ...out });
      out[cf.spec.name] = Number(val.toFixed(2));
    }

    for (const [k, v] of Object.entries(out)) {
      if (typeof v === 'number' && !Number.isNaN(v)) {
        columnTotals[k] = (columnTotals[k] || 0) + v;
      }
    }
  }

  for (const cf of percentFormulas) {
    try {
      const val = cf.compiled.evaluate(columnTotals);
      columnTotals[cf.spec.name] = Number((val * 100).toFixed(2));
    } catch {
      columnTotals[cf.spec.name] = 0;
    }
  }

  return {
    rows: projectedRows,
    totalRows: workingRows.length,
    virtualScaleRows: workingRows.length,
    page,
    pageSize,
    queryTimeMs: Number((performance.now() - t0).toFixed(2)),
    daxQuery,
    columnTotals,
  };
}

export function computeDataProfile(filters: Partial<AnalyticsFilterState>): DataQualityProfileResponse {
  const t0 = performance.now();
  const rows = filterRows(filters);
  const cols =
    activeSourceColumns.length > 0
      ? activeSourceColumns
      : Object.keys(rows[0] || {})
          .filter((k) => !k.startsWith('_'))
          .map((name) => ({
            name,
            dataType:
              typeof (rows[0] as Record<string, unknown>)?.[name] === 'number'
                ? ('number' as const)
                : ('string' as const),
          }));

  if (rows.length === 0 || cols.length === 0) {
    return {
      totalRows: 0,
      totalColumns: cols.length,
      overallCompletenessPct: 100,
      duplicateRowKeys: 0,
      queryTimeMs: Number((performance.now() - t0).toFixed(2)),
      columns: [],
    };
  }

  let totalCells = 0;
  let totalFilled = 0;

  const profiles: ColumnProfile[] = cols.map((col) => {
    let nonNullCount = 0;
    const freq = new Map<string, number>();
    let min = Infinity;
    let max = -Infinity;
    let sum = 0;
    let numericCount = 0;

    for (let i = 0; i < rows.length; i++) {
      const rawVal = (rows[i] as Record<string, unknown>)[col.name];
      const isPresent = rawVal !== undefined && rawVal !== null && String(rawVal).trim() !== '';
      if (!isPresent) continue;

      nonNullCount += 1;
      const key = String(rawVal);
      freq.set(key, (freq.get(key) || 0) + 1);

      if (col.dataType === 'number') {
        const n = typeof rawVal === 'number' ? rawVal : Number(rawVal);
        if (Number.isFinite(n)) {
          if (n < min) min = n;
          if (n > max) max = n;
          sum += n;
          numericCount += 1;
        }
      }
    }

    const nullCount = rows.length - nonNullCount;
    const distinctCount = freq.size;
    const duplicateCount = Math.max(0, nonNullCount - distinctCount);
    totalCells += rows.length;
    totalFilled += nonNullCount;

    const topValues = Array.from(freq.entries())
      .sort((a, b) => b[1] - a[1])
      .slice(0, 4)
      .map(([value, count]) => ({ value, count }));

    return {
      name: col.name,
      dataType: col.dataType,
      nonNullCount,
      nullCount,
      completenessPct: Number(((nonNullCount / rows.length) * 100).toFixed(1)),
      distinctCount,
      duplicateCount,
      ...(col.dataType === 'number' && numericCount > 0
        ? {
            min: Number(min.toFixed(2)),
            max: Number(max.toFixed(2)),
            avg: Number((sum / numericCount).toFixed(2)),
            sum: Number(sum.toFixed(2)),
          }
        : {}),
      topValues,
    };
  });

  const keyCol = profiles.find((p) => /fsn|sku|id/i.test(p.name)) || profiles[0];
  return {
    totalRows: rows.length,
    totalColumns: profiles.length,
    overallCompletenessPct: totalCells > 0 ? Number(((totalFilled / totalCells) * 100).toFixed(1)) : 100,
    duplicateRowKeys: keyCol?.duplicateCount ?? 0,
    queryTimeMs: Number((performance.now() - t0).toFixed(2)),
    columns: profiles,
  };
}

export function buildArrowIpcBuffer(
  filters: Partial<AnalyticsFilterState>,
  limit = 25_000,
  joins?: DatasetJoinSpec[]
): Uint8Array {
  const rows = applyDatasetJoins(filterRows(filters), joins).slice(0, limit);
  const len = rows.length;

  const FSN = new Array<string>(len);
  const City = new Array<string>(len);
  const Vertical = new Array<string>(len);
  const Brand = new Array<string>(len);
  const Month = new Array<string>(len);
  const DateCol = new Array<string>(len);
  const LossValue = new Float64Array(len);
  const SalesValue = new Float64Array(len);
  const NLC = new Float64Array(len);
  const Units = new Int32Array(len);
  const SRValue = new Float64Array(len);
  const Salvage = new Float64Array(len);
  const RecoveryValue = new Float64Array(len);
  const DisposalCost = new Float64Array(len);

  const coreNames = new Set([
    'FSN',
    'City',
    'Vertical',
    'Brand',
    'Month',
    'Date',
    'Loss Value',
    'Sales Value',
    'NLC',
    'Units',
    'SR Value',
    'Salvage',
    'Recovery Value',
    'Disposal Cost',
  ]);
  const seenArrowNames = new Set(Array.from(coreNames, (n) => n.toLowerCase()));
  const extraCols: Array<{ name: string; dataType: 'string' | 'number' | 'date' }> = [];
  for (const col of activeSourceColumns) {
    const key = col.name.trim().toLowerCase();
    if (!key || seenArrowNames.has(key)) continue;
    seenArrowNames.add(key);
    extraCols.push(col);
    if (extraCols.length >= 30) break;
  }

  const extraArrays: Record<string, string[] | Float64Array> = {};
  for (const col of extraCols) {
    extraArrays[col.name] = col.dataType === 'number' ? new Float64Array(len) : new Array<string>(len);
  }

  for (let i = 0; i < len; i++) {
    const r = rows[i];
    FSN[i] = r.FSN;
    City[i] = r.City;
    Vertical[i] = r.Vertical;
    Brand[i] = r.Brand;
    Month[i] = r.Month;
    DateCol[i] = r.Date;
    LossValue[i] = r['Loss Value'];
    SalesValue[i] = r['Sales Value'];
    NLC[i] = r.NLC;
    Units[i] = r.Units;
    SRValue[i] = r['SR Value'];
    Salvage[i] = r.Salvage;
    RecoveryValue[i] = r['Recovery Value'];
    DisposalCost[i] = r['Disposal Cost'];

    const rec = r as Record<string, unknown>;
    for (const col of extraCols) {
      const target = extraArrays[col.name];
      if (target instanceof Float64Array) {
        const n = Number(rec[col.name] ?? 0);
        target[i] = Number.isFinite(n) ? n : 0;
      } else {
        target[i] = String(rec[col.name] ?? '');
      }
    }
  }

  const arrowTable = tableFromArrays({
    FSN,
    City,
    Vertical,
    Brand,
    Month,
    Date: DateCol,
    'Loss Value': LossValue,
    'Sales Value': SalesValue,
    NLC,
    Units,
    'SR Value': SRValue,
    Salvage,
    'Recovery Value': RecoveryValue,
    'Disposal Cost': DisposalCost,
    ...extraArrays,
  });

  return tableToIPC(arrowTable, 'stream');
}

export function computeDeterministicInsights(filters: Partial<AnalyticsFilterState>): AiInsightCard[] {
  const rows = filterRows(filters);
  if (rows.length === 0) {
    return [];
  }

  const charts = computeCharts(filters);
  const kpis = computeKpis(filters);
  const topVert = charts.byVertical[0];
  const topCity = charts.byCity[0];
  const months = charts.byMonth;
  const lastMonth = months[months.length - 1];
  const prevMonth = months[months.length - 2];

  const momDelta =
    lastMonth && prevMonth && prevMonth.lossValue > 0
      ? Number((((lastMonth.lossValue - prevMonth.lossValue) / prevMonth.lossValue) * 100).toFixed(1))
      : 0;

  const fsnAgg = new Map<string, number>();
  for (const r of rows) {
    fsnAgg.set(r.FSN, (fsnAgg.get(r.FSN) || 0) + r['Loss Value']);
  }
  const topFsns = Array.from(fsnAgg.entries())
    .sort((a, b) => b[1] - a[1])
    .slice(0, 10);
  const top10Sum = topFsns.reduce((s, [, v]) => s + v, 0);
  const top10Pct = kpis.totalLoss > 0 ? ((top10Sum / kpis.totalLoss) * 100).toFixed(1) : '0.0';

  const cards: AiInsightCard[] = [];
  if (topVert) {
    cards.push({
      id: 'ins-vertical-share',
      title: `${topVert.vertical} dominates total loss exposure`,
      summary: `${topVert.vertical} contributes ${topVert.sharePct}% of total gross loss across ${rows.length.toLocaleString()} active rows.`,
      metricValue: `${topVert.sharePct}% share`,
      deltaText: `₹${(topVert.lossValue / 1e7).toFixed(2)} Cr exposure`,
      severity: 'high',
      category: 'Vertical Concentration',
      recommendedAction: `Audit top ${topVert.vertical} records in Grid view`,
    });
  }

  if (lastMonth && prevMonth) {
    cards.push({
      id: 'ins-mom-velocity',
      title: `Period-over-period loss velocity ${momDelta >= 0 ? 'increased' : 'decreased'} ${Math.abs(momDelta)}%`,
      summary: `${lastMonth.month} recorded ₹${(lastMonth.lossValue / 1e7).toFixed(2)} Cr vs ₹${(prevMonth.lossValue / 1e7).toFixed(2)} Cr in ${prevMonth.month}.`,
      metricValue: `${momDelta >= 0 ? '+' : ''}${momDelta}%`,
      deltaText: `${lastMonth.month} latest`,
      severity: momDelta > 5 ? 'high' : 'positive',
      category: 'Temporal Velocity',
      recommendedAction: 'Compare period trends in Pivot Matrix',
    });
  }

  if (topCity) {
    cards.push({
      id: 'ins-top10-fsn',
      title: `Top 10 items & ${topCity.city} concentration`,
      summary: `Top 10 items account for ${top10Pct}% of filtered loss, led by ${topFsns[0]?.[0] ?? 'top SKU'}. ${topCity.city} leads regional volume.`,
      metricValue: `${top10Pct}% in Top 10`,
      deltaText: `${topCity.city} · ₹${(topCity.lossValue / 1e7).toFixed(2)} Cr`,
      severity: 'medium',
      category: 'Item Pareto',
      recommendedAction: 'Review top contributors in AG Grid',
    });
  }

  cards.push({
    id: 'ins-recovery-efficiency',
    title: `Combined recovery offsets ${kpis.recoveryPct}% of gross loss`,
    summary: `Total recovery reached ₹${(kpis.totalRecovery / 1e7).toFixed(2)} Cr against ₹${(kpis.totalLoss / 1e7).toFixed(2)} Cr gross loss.`,
    metricValue: `${kpis.recoveryPct}% recovered`,
    deltaText: `Loss rate ${kpis.lossPct}% of sales`,
    severity: kpis.recoveryPct >= 35 ? 'positive' : 'medium',
    category: 'Recovery Yield',
    recommendedAction: 'Track net impact in Waterfall analysis',
  });

  return cards;
}
