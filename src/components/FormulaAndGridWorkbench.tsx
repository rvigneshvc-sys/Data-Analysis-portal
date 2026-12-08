import { useEffect, useMemo, useRef, useState } from 'react';
import { useQuery } from '@tanstack/react-query';
import {
  AllCommunityModule,
  ModuleRegistry,
  colorSchemeDarkBlue,
  colorSchemeLight,
  themeQuartz,
  type ColDef,
  type SortChangedEvent,
} from 'ag-grid-community';
import { AgGridReact } from 'ag-grid-react';
import {
  ChevronLeft,
  ChevronRight,
  Cpu,
  Download,
  FileSpreadsheet,
  FunctionSquare,
  Pin,
  Play,
  Plus,
  Trash2,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { fetchArrowStreamBuffer, fetchGridPage } from '../lib/apiClient';
import { duckDbEngine, type DuckDbQueryResult } from '../lib/duckdbEngine';
import { FORMULA_FUNCTIONS, validateAndCompileFormula } from '../lib/formulaEngine';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import { FilterBar } from './FilterBar';
import type { CalculatedField } from '../types/analytics';

ModuleRegistry.registerModules([AllCommunityModule]);

const DEFAULT_DUCKDB_SQL = `SELECT
  City,
  COUNT(*) AS Row_Count,
  ROUND(SUM("Loss Value") / 10000000.0, 2) AS Loss_Cr,
  ROUND(SUM("Recovery Value") / 10000000.0, 2) AS Recovery_Cr,
  ROUND(AVG("Loss Value"), 0) AS Avg_Loss
FROM fact_analytics
GROUP BY City
ORDER BY Loss_Cr DESC`;

export function FormulaAndGridWorkbench() {
  const theme = useAnalyticsStore((s) => s.theme);
  const filters = useAnalyticsStore((s) => s.filters);
  const selectedColumns = useAnalyticsStore((s) => s.selectedColumns);
  const joins = useAnalyticsStore((s) => s.joins);
  const formulas = useAnalyticsStore((s) => s.formulas);
  const setFormulas = useAnalyticsStore((s) => s.setFormulas);
  const duckdbStatus = useAnalyticsStore((s) => s.duckdbStatus);
  const setDuckdbStatus = useAnalyticsStore((s) => s.setDuckdbStatus);

  const gridRef = useRef<AgGridReact>(null);
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(100);
  const [sortBy, setSortBy] = useState('Loss Value');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [pinnedCols, setPinnedCols] = useState<string[]>(['FSN', 'City']);
  const [groupByField, setGroupByField] = useState<'none' | 'City' | 'Vertical' | 'Brand'>('none');

  // Formula Editor State
  const [formulaName, setFormulaName] = useState('Net Margin Risk');
  const [formulaExpr, setFormulaExpr] = useState('([Loss Value] - [Recovery Value]) / [Sales Value]');
  const [formulaFormat, setFormulaFormat] = useState<'currency' | 'percent' | 'number'>('percent');
  const [showAutocomplete, setShowAutocomplete] = useState(false);

  // DuckDB SQL Console State
  const [sqlText, setSqlText] = useState(DEFAULT_DUCKDB_SQL);
  const [sqlResult, setSqlResult] = useState<DuckDbQueryResult | null>(null);
  const [sqlError, setSqlError] = useState<string | null>(null);
  const [sqlRunning, setSqlRunning] = useState(false);

  useEffect(() => {
    setPage(1);
  }, [filters]);

  const availableColNames = useMemo(() => {
    const names = new Set(selectedColumns.map((c) => c.alias));
    ['Loss Value', 'Sales Value', 'NLC', 'Units', 'SR Value', 'Salvage', 'Recovery Value', 'Disposal Cost'].forEach((n) =>
      names.add(n)
    );
    return Array.from(names);
  }, [selectedColumns]);

  const liveValidation = useMemo(
    () => validateAndCompileFormula(formulaExpr, availableColNames),
    [formulaExpr, availableColNames]
  );

  const { data: gridData, isFetching } = useQuery({
    queryKey: ['grid-page', filters, page, pageSize, sortBy, sortDir, selectedColumns, formulas, joins],
    queryFn: () =>
      fetchGridPage({
        filters,
        page,
        pageSize,
        sortBy,
        sortDir,
        selectedColumns,
        formulas,
        joins,
      }),
    placeholderData: (prev) => prev,
  });

  // Stream Apache Arrow IPC into DuckDB-WASM Web Worker whenever filters change
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const ipcBytes = await fetchArrowStreamBuffer(filters, 20_000);
        const loaded = await duckDbEngine.loadArrowIpcStream(ipcBytes);
        if (!cancelled) {
          setDuckdbStatus({
            ready: true,
            mode: loaded.mode,
            rowsLoaded: loaded.rowsLoaded,
            loadTimeMs: loaded.elapsedMs,
          });
          const res = await duckDbEngine.runSql(sqlText);
          if (!cancelled) setSqlResult(res);
        }
      } catch (err) {
        if (!cancelled) {
          setSqlError(err instanceof Error ? err.message : 'Arrow stream load error');
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [filters]);

  const handleRunSql = async () => {
    setSqlRunning(true);
    setSqlError(null);
    try {
      const res = await duckDbEngine.runSql(sqlText);
      setSqlResult(res);
    } catch (err) {
      setSqlError(err instanceof Error ? err.message : 'SQL execution error');
    } finally {
      setSqlRunning(false);
    }
  };

  const handleAddFormula = () => {
    if (!formulaName.trim() || !liveValidation.valid) return;
    const next: CalculatedField = {
      id: `f-${Date.now()}`,
      name: formulaName.trim(),
      expression: formulaExpr.trim(),
      format: formulaFormat,
      dependencies: liveValidation.dependencies,
      valid: true,
    };
    const filteredExisting = formulas.filter((f) => f.name.toLowerCase() !== next.name.toLowerCase());
    setFormulas([...filteredExisting, next]);
    setFormulaName('');
    setFormulaExpr('');
  };

  const togglePin = (colName: string) => {
    setPinnedCols((prev) =>
      prev.includes(colName) ? prev.filter((c) => c !== colName) : [...prev, colName]
    );
  };

  const gridTheme = useMemo(
    () =>
      themeQuartz.withPart(theme === 'dark' ? colorSchemeDarkBlue : colorSchemeLight).withParams({
        fontSize: 13,
        rowHeight: 38,
        headerHeight: 40,
      }),
    [theme]
  );

  // Client-side optional Grouping Summary when user selects a group dimension
  const displayedRows = useMemo(() => {
    const rawRows = gridData?.rows || [];
    if (groupByField === 'none') return rawRows;

    const groups = new Map<string, Record<string, string | number>>();
    for (const r of rawRows) {
      const key = String(r[groupByField] ?? 'Other');
      const existing = groups.get(key);
      if (!existing) {
        groups.set(key, {
          [groupByField]: key,
          Records: 1,
          'Loss Value': Number(r['Loss Value'] ?? 0),
          'Sales Value': Number(r['Sales Value'] ?? 0),
          'Recovery Value': Number(r['Recovery Value'] ?? 0),
          'SR Value': Number(r['SR Value'] ?? 0),
          Salvage: Number(r.Salvage ?? 0),
          Units: Number(r.Units ?? 0),
        });
      } else {
        existing.Records = Number(existing.Records) + 1;
        existing['Loss Value'] = Number(existing['Loss Value']) + Number(r['Loss Value'] ?? 0);
        existing['Sales Value'] = Number(existing['Sales Value']) + Number(r['Sales Value'] ?? 0);
        existing['Recovery Value'] = Number(existing['Recovery Value']) + Number(r['Recovery Value'] ?? 0);
        existing['SR Value'] = Number(existing['SR Value']) + Number(r['SR Value'] ?? 0);
        existing.Salvage = Number(existing.Salvage) + Number(r.Salvage ?? 0);
        existing.Units = Number(existing.Units) + Number(r.Units ?? 0);
      }
    }

    return Array.from(groups.values()).map((g) => {
      const sales = Number(g['Sales Value']) || 1;
      const loss = Number(g['Loss Value']) || 0;
      const sr = Number(g['SR Value']) || 0;
      const salvage = Number(g.Salvage) || 0;
      return {
        ...g,
        'Loss %': Number(((loss / sales) * 100).toFixed(2)),
        'Net Recovery': sr + salvage - loss,
      };
    });
  }, [gridData?.rows, groupByField]);

  const columnDefs = useMemo<ColDef[]>(() => {
    if (groupByField !== 'none') {
      const cols = [groupByField, 'Records', 'Loss Value', 'Sales Value', 'Recovery Value', 'Units', 'Loss %', 'Net Recovery'];
      return cols.map((field) => {
        const isNum = field !== groupByField;
        return {
          field,
          headerName: field,
          pinned: field === groupByField ? 'left' : undefined,
          sortable: true,
          filter: isNum ? 'agNumberColumnFilter' : 'agTextColumnFilter',
          minWidth: field === groupByField ? 150 : 125,
          cellClass: isNum ? 'font-mono tabular-nums text-right' : 'font-medium',
          valueFormatter: (p) => {
            if (!isNum || p.value === undefined) return String(p.value ?? '');
            const n = Number(p.value);
            if (field.includes('%')) return `${n.toFixed(2)}%`;
            if (field === 'Records' || field === 'Units') return n.toLocaleString('en-IN');
            return `₹${Math.round(n).toLocaleString('en-IN')}`;
          },
        };
      });
    }

    const baseFields = selectedColumns.map((c) => ({
      field: c.alias,
      dataType: c.dataType,
      format: c.format,
    }));

    const formulaFields = formulas
      .filter((f) => f.valid)
      .map((f) => ({
        field: f.name,
        dataType: 'number' as const,
        format: f.format,
        isCalculated: true,
      }));

    return [...baseFields, ...formulaFields].map((col) => {
      const isNum = col.dataType === 'number';
      const isPinned = pinnedCols.includes(col.field);
      return {
        field: col.field,
        headerName: 'isCalculated' in col && col.isCalculated ? `${col.field} (fx)` : col.field,
        pinned: isPinned ? 'left' : undefined,
        sortable: true,
        resizable: true,
        filter: isNum ? 'agNumberColumnFilter' : 'agTextColumnFilter',
        minWidth: col.field === 'FSN' ? 145 : 120,
        cellClass: (params) => {
          const classes: string[] = [];
          if (isNum) classes.push('font-mono tabular-nums text-right');
          const num = Number(params.value);
          if (col.field === 'Loss Value' && num > 100_000) {
            classes.push('text-rose-600 dark:text-rose-400 font-semibold');
          } else if (col.field === 'Net Recovery' && num < 0) {
            classes.push('text-rose-600 dark:text-rose-400');
          } else if (col.field === 'Net Recovery' && num > 0) {
            classes.push('text-emerald-600 dark:text-emerald-400 font-semibold');
          } else if (col.field === 'Loss %' && num > 22) {
            classes.push('text-amber-600 dark:text-amber-400 font-semibold');
          }
          return classes.join(' ');
        },
        valueFormatter: (p) => {
          if (!isNum || p.value === undefined || p.value === null) return String(p.value ?? '');
          const n = Number(p.value);
          if (col.format === 'percent' || col.field.includes('%')) return `${n.toFixed(2)}%`;
          if (col.field === 'Units') return n.toLocaleString('en-IN');
          return `₹${Math.round(n).toLocaleString('en-IN')}`;
        },
      };
    });
  }, [selectedColumns, formulas, pinnedCols, groupByField]);

  const handleSortChanged = (e: SortChangedEvent) => {
    const colState = e.api.getColumnState().find((c) => c.sort);
    if (colState && colState.colId) {
      setSortBy(colState.colId);
      setSortDir(colState.sort === 'asc' ? 'asc' : 'desc');
      setPage(1);
    }
  };

  const handleExportCsv = () => {
    gridRef.current?.api.exportDataAsCsv({
      fileName: `enterprise-analytics-page-${page}.csv`,
    });
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(displayedRows);
    XLSX.utils.book_append_sheet(wb, ws, 'Analytics Data');
    const formulaSheet = XLSX.utils.json_to_sheet(
      formulas.map((f) => ({ Name: f.name, Formula: f.expression, Format: f.format, Dependencies: f.dependencies.join(', ') }))
    );
    XLSX.utils.book_append_sheet(wb, formulaSheet, 'Calculated Formulas');
    XLSX.writeFile(wb, `enterprise-analytics-export-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const totalPages = gridData ? Math.max(1, Math.ceil(gridData.totalRows / pageSize)) : 1;

  return (
    <div className="space-y-6">
      <FilterBar />

      {/* Excel-Style Formula Studio */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <FunctionSquare className="h-4 w-4 text-sky-600" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900 dark:text-white">Excel-Style Calculated Column Engine</h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                AST-parsed formulas with dependency tracking and live column injection into AG Grid
              </p>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <button
              type="button"
              onClick={() => {
                setFormulaName('Disposal Margin %');
                setFormulaExpr('SAFE_DIV([Salvage], [Loss Value], 0)');
                setFormulaFormat('percent');
              }}
              className="border border-slate-200 px-2.5 py-1 text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              Preset: Disposal Margin %
            </button>
            <button
              type="button"
              onClick={() => {
                setFormulaName('Unit Loss Exposure');
                setFormulaExpr('ROUND(SAFE_DIV([Loss Value], [Units], 0), 2)');
                setFormulaFormat('currency');
              }}
              className="border border-slate-200 px-2.5 py-1 text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              Preset: Unit Loss Exposure
            </button>
          </div>
        </div>

        <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-12">
          <div className="space-y-3 lg:col-span-7">
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
              <input
                type="text"
                value={formulaName}
                onChange={(e) => setFormulaName(e.target.value)}
                placeholder="Calculated column name"
                className="h-9 border border-slate-200 bg-slate-50 px-3 text-xs text-slate-900 outline-none focus:border-sky-600 sm:col-span-2 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
              <select
                value={formulaFormat}
                onChange={(e) => setFormulaFormat(e.target.value as 'currency' | 'percent' | 'number')}
                className="h-9 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                <option value="currency">Currency (₹)</option>
                <option value="percent">Percentage (%)</option>
                <option value="number">Number</option>
              </select>
            </div>

            <div className="relative">
              <div className="flex items-center border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-950">
                <span className="px-3 font-mono text-xs font-semibold text-sky-600">=</span>
                <input
                  type="text"
                  value={formulaExpr}
                  onFocus={() => setShowAutocomplete(true)}
                  onChange={(e) => setFormulaExpr(e.target.value)}
                  placeholder="[SR Value]+[Salvage]-[Loss Value]"
                  className="h-9 w-full bg-transparent pr-3 font-mono text-xs text-slate-900 outline-none dark:text-slate-100"
                />
                <button
                  type="button"
                  onClick={handleAddFormula}
                  disabled={!liveValidation.valid || !formulaName.trim()}
                  className="flex h-9 shrink-0 items-center gap-1 whitespace-nowrap bg-sky-600 px-3.5 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Add Column</span>
                </button>
              </div>
              {showAutocomplete && (
                <div className="mt-2 border border-slate-200 bg-white p-2.5 text-xs dark:border-slate-700 dark:bg-slate-950">
                  <div className="flex items-center justify-between text-[11px] font-medium text-slate-500">
                    <span>Click to insert column or Excel function</span>
                    <button type="button" onClick={() => setShowAutocomplete(false)} className="text-sky-600 hover:underline">
                      Close
                    </button>
                  </div>
                  <div className="mt-2 flex flex-wrap gap-1.5">
                    {availableColNames.map((c) => (
                      <button
                        key={c}
                        type="button"
                        onClick={() => setFormulaExpr((prev) => `${prev}[${c}]`)}
                        className="border border-slate-200 bg-slate-50 px-2 py-0.5 font-mono text-[11px] text-slate-700 hover:border-sky-500 dark:border-slate-800 dark:bg-slate-900 dark:text-slate-300"
                      >
                        [{c}]
                      </button>
                    ))}
                    {FORMULA_FUNCTIONS.map((fn) => (
                      <button
                        key={fn.name}
                        type="button"
                        title={fn.signature}
                        onClick={() => setFormulaExpr((prev) => `${prev}${fn.name}(`)}
                        className="border border-sky-200 bg-sky-50 px-2 py-0.5 font-mono text-[11px] text-sky-700 hover:border-sky-500 dark:border-sky-900 dark:bg-sky-950/40 dark:text-sky-300"
                      >
                        {fn.name}()
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              {formulaExpr.trim() ? (
                liveValidation.valid ? (
                  <span className="text-emerald-600 dark:text-emerald-400">
                    Valid formula · Dependencies: {liveValidation.dependencies.join(' · ') || 'Constants only'}
                  </span>
                ) : (
                  <span className="text-rose-600 dark:text-rose-400">{liveValidation.error}</span>
                )
              ) : (
                <span className="text-slate-500">Enter an Excel expression referencing columns in [Brackets]</span>
              )}
            </div>
          </div>

          <div className="space-y-2 lg:col-span-5">
            <div className="text-xs font-medium text-slate-500 dark:text-slate-400">Active Calculated Fields ({formulas.length})</div>
            <div className="max-h-40 space-y-1.5 overflow-y-auto">
              {formulas.map((f) => (
                <div
                  key={f.id}
                  className="flex items-center justify-between border border-slate-200 bg-slate-50 px-3 py-2 text-xs dark:border-slate-800 dark:bg-slate-950"
                >
                  <div className="min-w-0">
                    <div className="font-semibold text-slate-900 dark:text-white">{f.name}</div>
                    <div className="truncate font-mono text-[11px] text-slate-500 dark:text-slate-400">
                      = {f.expression} · deps: {f.dependencies.join(', ')}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => setFormulas(formulas.filter((item) => item.id !== f.id))}
                    className="ml-2 shrink-0 text-slate-400 hover:text-rose-600"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))}
            </div>
          </div>
        </div>
      </section>

      {/* Enterprise AG Grid Workbench */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-slate-900 dark:text-white">Enterprise Data Grid (Virtualized Server-Side Pagination)</h2>
            <p className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
              {gridData ? `${gridData.virtualScaleRows.toLocaleString()} partitioned rows · ${gridData.totalRows.toLocaleString()} filtered base rows · ${gridData.queryTimeMs} ms` : 'Loading ledger...'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1.5 text-xs text-slate-600 dark:text-slate-300">
              <span>Group By:</span>
              <select
                value={groupByField}
                onChange={(e) => setGroupByField(e.target.value as 'none' | 'City' | 'Vertical' | 'Brand')}
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                <option value="none">Detail Rows</option>
                <option value="City">City Summary</option>
                <option value="Vertical">Vertical Summary</option>
                <option value="Brand">Brand Summary</option>
              </select>
            </div>

            <button
              type="button"
              onClick={() => togglePin('FSN')}
              className={`flex h-8 items-center gap-1 border px-2.5 text-xs ${
                pinnedCols.includes('FSN')
                  ? 'border-sky-600 bg-sky-50 text-sky-700 dark:bg-sky-950/40 dark:text-sky-300'
                  : 'border-slate-200 text-slate-600 dark:border-slate-700 dark:text-slate-300'
              }`}
            >
              <Pin className="h-3.5 w-3.5" />
              <span>Pin FSN</span>
            </button>

            <button
              type="button"
              onClick={handleExportCsv}
              className="flex h-8 items-center gap-1.5 whitespace-nowrap border border-slate-200 px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <Download className="h-3.5 w-3.5" />
              <span>CSV</span>
            </button>

            <button
              type="button"
              onClick={handleExportExcel}
              className="flex h-8 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              <span>Export Excel</span>
            </button>
          </div>
        </div>

        <div className="h-[460px] w-full border border-slate-200 dark:border-slate-800">
          <AgGridReact
            ref={gridRef}
            theme={gridTheme}
            rowData={displayedRows}
            columnDefs={columnDefs}
            animateRows={false}
            suppressColumnVirtualisation={false}
            rowBuffer={20}
            onSortChanged={handleSortChanged}
          />
        </div>

        {/* Pagination Controls */}
        <div className="mt-3 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600 dark:text-slate-400">
          <div className="flex items-center gap-2">
            <span>Rows per page:</span>
            <select
              value={pageSize}
              onChange={(e) => {
                setPageSize(Number(e.target.value));
                setPage(1);
              }}
              className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            >
              {[50, 100, 250, 500].map((sz) => (
                <option key={sz} value={sz}>{sz}</option>
              ))}
            </select>
            {isFetching && <span className="text-sky-600">Streaming page...</span>}
          </div>

          <div className="flex items-center gap-2 font-mono tabular-nums">
            <button
              type="button"
              disabled={page <= 1}
              onClick={() => setPage((p) => Math.max(1, p - 1))}
              className="flex h-8 items-center gap-1 border border-slate-200 px-2.5 disabled:opacity-40 dark:border-slate-700"
            >
              <ChevronLeft className="h-3.5 w-3.5" />
              <span>Prev</span>
            </button>
            <span>
              Page {page} of {totalPages.toLocaleString()}
            </span>
            <button
              type="button"
              disabled={page >= totalPages}
              onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
              className="flex h-8 items-center gap-1 border border-slate-200 px-2.5 disabled:opacity-40 dark:border-slate-700"
            >
              <span>Next</span>
              <ChevronRight className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      </section>

      {/* DuckDB-WASM + Apache Arrow In-Browser SQL Console */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <Cpu className="h-4 w-4 text-teal-600" />
            <div>
              <h3 className="text-sm font-semibold text-slate-900 dark:text-white">DuckDB-WASM & Apache Arrow In-Browser SQL Engine</h3>
              <p className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
                Engine: {duckdbStatus.mode} · Arrow IPC rows loaded: {duckdbStatus.rowsLoaded.toLocaleString()} · Ingestion: {duckdbStatus.loadTimeMs} ms
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={handleRunSql}
            disabled={sqlRunning}
            className="flex h-8 items-center gap-1.5 whitespace-nowrap bg-teal-700 px-3 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-60"
          >
            <Play className="h-3.5 w-3.5" />
            <span>{sqlRunning ? 'Executing...' : 'Run DuckDB SQL'}</span>
          </button>
        </div>

        <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-12">
          <div className="lg:col-span-5">
            <textarea
              value={sqlText}
              onChange={(e) => setSqlText(e.target.value)}
              rows={8}
              spellCheck={false}
              className="w-full border border-slate-200 bg-slate-950 p-3 font-mono text-xs text-emerald-200 outline-none focus:border-teal-500 dark:border-slate-700"
            />
            {sqlError && <p className="mt-2 text-xs text-rose-600 dark:text-rose-400">{sqlError}</p>}
          </div>

          <div className="lg:col-span-7">
            <div className="max-h-56 overflow-auto border border-slate-200 dark:border-slate-800">
              <table className="w-full text-left text-xs tabular-nums">
                <thead className="border-b border-slate-200 bg-slate-50 dark:border-slate-800 dark:bg-slate-950">
                  <tr>
                    {(sqlResult?.columns || []).map((c) => (
                      <th key={c} className="whitespace-nowrap px-3 py-2 font-medium text-slate-600 dark:text-slate-300">{c}</th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {(sqlResult?.rows || []).map((r, i) => (
                    <tr key={i}>
                      {(sqlResult?.columns || []).map((c) => (
                        <td key={c} className="whitespace-nowrap px-3 py-1.5 font-mono text-slate-700 dark:text-slate-300">
                          {typeof r[c] === 'number' ? Number(r[c]).toLocaleString('en-IN') : String(r[c] ?? '')}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {sqlResult && (
              <div className="mt-2 text-right font-mono text-[11px] text-slate-500 tabular-nums">
                Executed via {sqlResult.engine} in {sqlResult.elapsedMs} ms
              </div>
            )}
          </div>
        </div>
      </section>
    </div>
  );
}
