import { tableFromArrays, tableToIPC } from 'apache-arrow';
import { compileFormula } from './formulaEvaluator.ts';
import { generateDaxQuery } from './powerbi.ts';
import type {
  AiInsightCard,
  AnalyticsFilterState,
  CalculatedField,
  CascadingOptions,
  ChartPayloads,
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
  const sample = (rows[0] || {}) as Record<string, unknown>;
  const keys = rawKeys.length > 0 ? rawKeys : Object.keys(sample).filter((k) => !k.startsWith('_'));
  return keys
    .filter((k) => !k.startsWith('_'))
    .map((name) => ({
      name,
      dataType:
        typeof sample[name] === 'number'
          ? ('number' as const)
          : /date/i.test(name)
            ? ('date' as const)
            : ('string' as const),
    }));
}

export function ingestUploadedDataset(params: {
  modelId: string;
  datasetName: string;
  rows: Array<Record<string, unknown>>;
  mode: 'replace' | 'append';
}): {
  rowCount: number;
  columns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  sourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }>;
  datasetLabel: string;
} {
  const incoming = params.rows.slice(0, 50_000);
  const firstRaw = incoming[0] || {};
  const rawKeys = Object.keys(firstRaw).filter((k) => !k.startsWith('_'));

  const fallbackLossKey =
    rawKeys.find((k) => /total.*loss/i.test(k)) ||
    rawKeys.find((k) => /loss/i.test(k));

  const mapped: UnifiedFactRow[] = incoming.map((raw, idx) => {
    const sanitizedExtras: Record<string, string | number> = {};
    for (const [k, v] of Object.entries(raw)) {
      if (k.startsWith('_')) continue;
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

    const explicitLoss = mapFieldAlias(raw, ['Loss Value', 'Loss', 'Amount', 'Damage Value', 'Shrinkage', 'SumCurrent_Month_Total_Loss_Adj']);
    const lossVal = toNumber(explicitLoss ?? (fallbackLossKey ? raw[fallbackLossKey] : 0), 0);
    const salesVal = toNumber(mapFieldAlias(raw, ['Sales Value', 'Sales', 'Revenue', 'GMV']), Math.max(lossVal * 4, 0));
    const nlc = toNumber(mapFieldAlias(raw, ['NLC', 'Cost', 'Unit Cost', 'Price']), Math.round(lossVal * 0.4));
    const units = Math.max(1, Math.round(toNumber(mapFieldAlias(raw, ['Units', 'Qty', 'Quantity']), 1)));
    const srVal = toNumber(mapFieldAlias(raw, ['SR Value', 'SR', 'Seller Recovery', 'SumNet_RI_Loss']), 0);
    const salvage = toNumber(mapFieldAlias(raw, ['Salvage', 'Salvage Value']), 0);
    const recVal = toNumber(mapFieldAlias(raw, ['Recovery Value', 'Recovery', 'Recovered']), srVal + salvage);
    const dispCost = toNumber(mapFieldAlias(raw, ['Disposal Cost', 'Disposal']), 0);

    return {
      FSN: String(mapFieldAlias(raw, ['FSN', 'SKU', 'Product ID', 'Item ID', 'ID']) ?? `ROW-${1 + idx}`),
      City: String(mapFieldAlias(raw, ['City', 'Region', 'Hub', 'Location', 'Zone']) ?? 'All Regions'),
      Vertical: String(mapFieldAlias(raw, ['Vertical', 'Category', 'Department', 'Segment']) ?? 'All Verticals'),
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

  if (params.mode === 'append' && DATASET.length > 0) {
    DATASET = [...mapped, ...DATASET];
    activeDatasetLabel = `Combined Datasets (${DATASET.length.toLocaleString()} rows)`;
  } else {
    DATASET = mapped;
    activeDatasetLabel = `${params.datasetName} (${DATASET.length.toLocaleString()} rows)`;
  }
  isCustomDatasetActive = DATASET.length > 0;

  const sourceColumns = inferSourceColumns(mapped, rawKeys);
  if (params.mode === 'append' && activeSourceColumns.length > 0) {
    const merged = new Map(activeSourceColumns.map((c) => [c.name, c]));
    for (const sc of sourceColumns) merged.set(sc.name, sc);
    activeSourceColumns = Array.from(merged.values());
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

  return {
    rowCount: DATASET.length,
    columns,
    sourceColumns,
    datasetLabel: activeDatasetLabel,
  };
}

export function removeDatasetByModel(modelId: string): { rowCount: number; datasetLabel: string; sourceColumns: Array<{ name: string; dataType: 'string' | 'number' | 'date' }> } {
  DATASET = DATASET.filter((r) => r._modelId !== modelId);
  if (DATASET.length === 0) {
    isCustomDatasetActive = false;
    activeDatasetLabel = 'No dataset loaded';
    activeSourceColumns = [];
  } else {
    isCustomDatasetActive = true;
    activeDatasetLabel = `Active Workspace (${DATASET.length.toLocaleString()} rows)`;
    activeSourceColumns = inferSourceColumns(DATASET, []);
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
  const minLoss = filters.minLoss ?? null;
  const searchFsn = filters.searchFsn?.trim().toLowerCase() || '';
  const dateFrom = filters.dateFrom && filters.dateFrom !== '2026-01-01' ? filters.dateFrom : '';
  const dateTo = filters.dateTo && filters.dateTo !== '2026-12-31' ? filters.dateTo : '';
  const customRules = filters.customRules || [];

  const result: UnifiedFactRow[] = [];
  for (let i = 0; i < DATASET.length; i++) {
    const r = DATASET[i];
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
  valueField = 'Loss Value'
): PivotResponse {
  const t0 = performance.now();
  const rows = filterRows(filters);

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

export function queryGridPage(params: {
  filters: Partial<AnalyticsFilterState>;
  page: number;
  pageSize: number;
  sortBy?: string;
  sortDir?: 'asc' | 'desc';
  selectedColumns?: SelectedColumnSpec[];
  formulas?: CalculatedField[];
  joins?: DatasetJoinSpec[];
}): GridPageResponse {
  const t0 = performance.now();
  const filtered = filterRows(params.filters);
  const daxQuery = generateDaxQuery(params.selectedColumns || [], params.filters, params.joins, params.pageSize || 100);

  if (filtered.length === 0) {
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

  const page = Math.max(1, params.page || 1);
  const pageSize = Math.min(500, Math.max(20, params.pageSize || 100));

  const sortBy = params.sortBy || activeSourceColumns[0]?.name || 'Loss Value';
  const sortDir = params.sortDir === 'asc' ? 1 : -1;

  const calcSorter = compiledFormulas.find((f) => f.spec.name === sortBy);
  const sorted = [...filtered].sort((a, b) => {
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

  const cols = params.selectedColumns?.length ? params.selectedColumns : null;

  const projectedRows = slice.map((r) => {
    const raw = r as unknown as Record<string, string | number>;
    const out: Record<string, string | number> = {};

    if (cols) {
      for (const c of cols) {
        out[c.alias] = raw[c.columnName] ?? '';
      }
    } else if (activeSourceColumns.length > 0) {
      for (const sc of activeSourceColumns) {
        out[sc.name] = raw[sc.name] ?? '';
      }
    } else {
      for (const [k, v] of Object.entries(raw)) {
        if (!k.startsWith('_')) out[k] = v;
      }
    }

    for (const cf of compiledFormulas) {
      const val = cf.compiled.evaluate(raw);
      out[cf.spec.name] = cf.spec.format === 'percent' ? Number((val * 100).toFixed(2)) : Number(val.toFixed(2));
    }
    return out;
  });

  return {
    rows: projectedRows,
    totalRows: filtered.length,
    virtualScaleRows: filtered.length,
    page,
    pageSize,
    queryTimeMs: Number((performance.now() - t0).toFixed(2)),
    daxQuery,
  };
}

export function buildArrowIpcBuffer(filters: Partial<AnalyticsFilterState>, limit = 25_000): Uint8Array {
  const rows = filterRows(filters).slice(0, limit);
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
