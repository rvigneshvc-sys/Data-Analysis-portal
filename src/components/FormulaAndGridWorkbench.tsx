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
  GitMerge,
  Highlighter,
  Layers,
  Pencil,
  Pin,
  Play,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { fetchArrowStreamBuffer, fetchGridPage, fetchSemanticModels, updateWorkspaceConfigApi } from '../lib/apiClient';
import { duckDbEngine, type DuckDbQueryResult } from '../lib/duckdbEngine';
import { FORMULA_FUNCTIONS, validateAndCompileFormula } from '../lib/formulaEngine';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import { ClearDataButton } from './ClearDataButton';
import { FilterBar } from './FilterBar';
import type {
  CalculatedField,
  ConditionalFormatRule,
  DatasetJoinSpec,
  FormatRuleOperator,
  FormatRuleTone,
  JoinType,
  SemanticModel,
} from '../types/analytics';

ModuleRegistry.registerModules([AllCommunityModule]);

const DEFAULT_DUCKDB_SQL = `SELECT
  City,
  COUNT(*) AS Row_Count,
  ROUND(SUM("Loss Value"), 2) AS Total_Loss,
  ROUND(SUM("Recovery Value"), 2) AS Total_Recovery
FROM fact_analytics
GROUP BY City
ORDER BY Total_Loss DESC`;

function matchesFormatRule(val: unknown, rule: ConditionalFormatRule): boolean {
  if (val === undefined || val === null) return false;
  const numVal = Number(val);
  const targetNum = Number(rule.value);
  switch (rule.operator) {
    case 'gt':
      return Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal > targetNum;
    case 'gte':
      return Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal >= targetNum;
    case 'lt':
      return Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal < targetNum;
    case 'lte':
      return Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal <= targetNum;
    case 'eq':
      return String(val).trim().toLowerCase() === rule.value.trim().toLowerCase();
    case 'contains':
      return String(val).toLowerCase().includes(rule.value.trim().toLowerCase());
    default:
      return false;
  }
}

function toneToClass(tone: FormatRuleTone): string {
  switch (tone) {
    case 'emerald':
      return 'bg-emerald-50 text-emerald-700 font-semibold dark:bg-emerald-950/50 dark:text-emerald-300';
    case 'amber':
      return 'bg-amber-50 text-amber-800 font-semibold dark:bg-amber-950/50 dark:text-amber-300';
    case 'rose':
      return 'bg-rose-50 text-rose-700 font-semibold dark:bg-rose-950/50 dark:text-rose-300';
    case 'sky':
      return 'bg-sky-50 text-sky-700 font-semibold dark:bg-sky-950/50 dark:text-sky-300';
  }
}

function extractInnerColKey(name: string): string {
  const trimmed = name.trim();
  const tableColMatch = trimmed.match(/^[^[\]]+\[([^\]]+)\]$/);
  if (tableColMatch?.[1]) return tableColMatch[1].trim().toLowerCase();
  if (trimmed.startsWith('[') && trimmed.endsWith(']')) return trimmed.slice(1, -1).trim().toLowerCase();
  return trimmed.toLowerCase();
}

function detectCommonJoinKeys(
  leftModel: SemanticModel | undefined,
  rightModel: SemanticModel | undefined
): Array<{ leftKey: string; rightKey: string }> {
  if (!leftModel || !rightModel) return [];
  const leftCols = leftModel.tables.flatMap((t) => t.columns);
  const rightCols = rightModel.tables.flatMap((t) => t.columns);
  const rightByLower = new Map(rightCols.map((c) => [c.name.trim().toLowerCase(), c]));
  const rightByInner = new Map(rightCols.map((c) => [extractInnerColKey(c.name), c]));

  const metricRegex = /^(loss|sales|revenue|gmv|nlc|units|qty|quantity|amount|recovery|salvage|disposal|stock|aging|sla|sr\b|sum|net_|all_|direct_)/i;
  const pairs: Array<{ leftKey: string; rightKey: string }> = [];
  const seen = new Set<string>();

  for (const lc of leftCols) {
    const low = lc.name.trim().toLowerCase();
    const inner = extractInnerColKey(lc.name);
    const rc = rightByLower.get(low) || rightByInner.get(inner);
    if (!rc || seen.has(inner)) continue;
    if (lc.dataType === 'number' || rc.dataType === 'number' || metricRegex.test(inner)) continue;
    seen.add(inner);
    pairs.push({ leftKey: lc.name, rightKey: rc.name });
  }

  if (pairs.length === 0 && leftCols.length > 0 && rightCols.length > 0) {
    pairs.push({ leftKey: leftCols[0].name, rightKey: rightCols[0].name });
  }
  return pairs;
}

export function FormulaAndGridWorkbench() {
  const theme = useAnalyticsStore((s) => s.theme);
  const user = useAnalyticsStore((s) => s.user);
  const filters = useAnalyticsStore((s) => s.filters);
  const selectedColumns = useAnalyticsStore((s) => s.selectedColumns);
  const joins = useAnalyticsStore((s) => s.joins);
  const setJoins = useAnalyticsStore((s) => s.setJoins);
  const formulas = useAnalyticsStore((s) => s.formulas);
  const setFormulas = useAnalyticsStore((s) => s.setFormulas);
  const formattingRules = useAnalyticsStore((s) => s.formattingRules);
  const setFormattingRules = useAnalyticsStore((s) => s.setFormattingRules);
  const workspaceMeta = useAnalyticsStore((s) => s.workspaceMeta);
  const setWorkspaceMeta = useAnalyticsStore((s) => s.setWorkspaceMeta);
  const duckdbStatus = useAnalyticsStore((s) => s.duckdbStatus);
  const setDuckdbStatus = useAnalyticsStore((s) => s.setDuckdbStatus);
  const setPowerBiModalOpen = useAnalyticsStore((s) => s.setPowerBiModalOpen);

  const gridRef = useRef<AgGridReact>(null);
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(100);
  const [sortBy, setSortBy] = useState('');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [pinnedCols, setPinnedCols] = useState<string[]>([]);
  const [pinSelectCol, setPinSelectCol] = useState('');
  const [groupByFields, setGroupByFields] = useState<string[]>([]);
  const [groupCandidateCol, setGroupCandidateCol] = useState('');

  // Multi-key Combine / Join Builder State
  const [showCombinePanel, setShowCombinePanel] = useState(true);
  const [joinLeftModelId, setJoinLeftModelId] = useState('');
  const [joinRightModelId, setJoinRightModelId] = useState('');
  const [joinType, setJoinType] = useState<JoinType>('FULL');
  const [combineMode, setCombineMode] = useState<'aggregate' | 'row'>('aggregate');
  const [joinKeyPairs, setJoinKeyPairs] = useState<Array<{ leftKey: string; rightKey: string }>>([]);

  // Formula Editor State
  const [editingFormulaId, setEditingFormulaId] = useState<string | null>(null);
  const [formulaName, setFormulaName] = useState('');
  const [formulaExpr, setFormulaExpr] = useState('');
  const [formulaFormat, setFormulaFormat] = useState<'currency' | 'percent' | 'number'>('number');
  const [showAutocomplete, setShowAutocomplete] = useState(false);

  // Conditional Formatting Rule Builder State
  const [showFormatBuilder, setShowFormatBuilder] = useState(false);
  const [ruleField, setRuleField] = useState('');
  const [ruleOp, setRuleOp] = useState<FormatRuleOperator>('gt');
  const [ruleVal, setRuleVal] = useState('');
  const [ruleTone, setRuleTone] = useState<FormatRuleTone>('rose');

  // DuckDB SQL Console State
  const [sqlText, setSqlText] = useState(DEFAULT_DUCKDB_SQL);
  const [sqlResult, setSqlResult] = useState<DuckDbQueryResult | null>(null);
  const [sqlError, setSqlError] = useState<string | null>(null);
  const [sqlRunning, setSqlRunning] = useState(false);

  const syncSharedConfig = (patch: {
    formulas?: CalculatedField[];
    formattingRules?: ConditionalFormatRule[];
    joins?: DatasetJoinSpec[];
  }) => {
    if (!user || user.role === 'Viewer') return;
    updateWorkspaceConfigApi(patch)
      .then((res) => {
        setWorkspaceMeta({
          revision: res.revision,
          updatedAt: res.updatedAt,
          updatedBy: res.updatedBy,
          storageMode: res.storageMode,
        });
      })
      .catch(() => {});
  };

  const { data: modelsData } = useQuery({
    queryKey: ['semantic-models', user?.id],
    queryFn: fetchSemanticModels,
    enabled: Boolean(user),
  });

  const models = modelsData?.models || [];

  const leftModelObj = useMemo(
    () => models.find((m) => m.id === joinLeftModelId) || models[0],
    [models, joinLeftModelId]
  );
  const rightModelObj = useMemo(
    () => models.find((m) => m.id === joinRightModelId) || models[1] || models[0],
    [models, joinRightModelId]
  );

  const leftJoinCols = useMemo(
    () => leftModelObj?.tables.flatMap((t) => t.columns.map((c) => c.name)) || [],
    [leftModelObj]
  );
  const rightJoinCols = useMemo(
    () => rightModelObj?.tables.flatMap((t) => t.columns.map((c) => c.name)) || [],
    [rightModelObj]
  );

  const autoSuggestedPairs = useMemo(
    () => detectCommonJoinKeys(leftModelObj, rightModelObj),
    [leftModelObj, rightModelObj]
  );

  useEffect(() => {
    if (models.length >= 1 && !models.some((m) => m.id === joinLeftModelId)) {
      setJoinLeftModelId(models[0].id);
    }
    if (models.length >= 2 && (!joinRightModelId || !models.some((m) => m.id === joinRightModelId))) {
      setJoinRightModelId(models[1].id);
    } else if (models.length === 1 && !joinRightModelId) {
      setJoinRightModelId(models[0].id);
    }
  }, [models, joinLeftModelId, joinRightModelId]);

  useEffect(() => {
    if (leftJoinCols.length === 0 || rightJoinCols.length === 0) {
      setJoinKeyPairs([]);
      return;
    }
    const validExisting = joinKeyPairs.filter(
      (p) => leftJoinCols.includes(p.leftKey) && rightJoinCols.includes(p.rightKey)
    );
    if (validExisting.length > 0 && validExisting.length === joinKeyPairs.length) return;
    if (autoSuggestedPairs.length > 0) {
      setJoinKeyPairs(autoSuggestedPairs);
    } else {
      setJoinKeyPairs([{ leftKey: leftJoinCols[0], rightKey: rightJoinCols[0] }]);
    }
  }, [leftJoinCols, rightJoinCols, autoSuggestedPairs]);

  useEffect(() => {
    setPage(1);
  }, [filters, joins, groupByFields]);

  const { data: gridData, isFetching } = useQuery({
    queryKey: ['grid-page', filters, page, pageSize, sortBy, sortDir, selectedColumns, formulas, joins, groupByFields],
    queryFn: () =>
      fetchGridPage({
        filters,
        page,
        pageSize,
        sortBy: sortBy || undefined,
        sortDir,
        selectedColumns,
        formulas,
        joins,
        groupBy: groupByFields.length > 0 ? groupByFields : undefined,
      }),
    placeholderData: (prev) => prev,
  });

  const hasRows = (gridData?.totalRows ?? 0) > 0;

  const availableColNames = useMemo(() => {
    const names = new Set<string>(selectedColumns.map((c) => c.alias));
    const sampleRow = gridData?.rows?.[0];
    if (sampleRow) {
      Object.keys(sampleRow).forEach((k) => names.add(k));
    }
    for (const m of models) {
      for (const tbl of m.tables) {
        for (const col of tbl.columns) {
          names.add(col.name);
        }
      }
    }
    return Array.from(names);
  }, [selectedColumns, gridData?.rows, models]);

  useEffect(() => {
    if (availableColNames.length > 0 && !availableColNames.includes(ruleField)) {
      setRuleField(availableColNames[0]);
    }
    if (availableColNames.length > 0 && !availableColNames.includes(pinSelectCol)) {
      setPinSelectCol(availableColNames[0]);
    }
    const ungrouped = availableColNames.filter((c) => !groupByFields.includes(c));
    if (ungrouped.length > 0 && !ungrouped.includes(groupCandidateCol)) {
      setGroupCandidateCol(ungrouped[0]);
    }
  }, [availableColNames, ruleField, pinSelectCol, groupByFields, groupCandidateCol]);

  const liveValidation = useMemo(
    () => validateAndCompileFormula(formulaExpr, availableColNames),
    [formulaExpr, availableColNames]
  );

  // Stream Apache Arrow IPC into DuckDB-WASM Web Worker whenever filters/data change
  useEffect(() => {
    let cancelled = false;
    if (!hasRows) {
      duckDbEngine.clearTable().then(() => {
        if (!cancelled) {
          setDuckdbStatus({ ready: false, mode: 'idle', rowsLoaded: 0, loadTimeMs: 0 });
          setSqlResult(null);
          setSqlError(null);
        }
      });
      return () => {
        cancelled = true;
      };
    }

    (async () => {
      try {
        const ipcBytes = await fetchArrowStreamBuffer(filters, 20_000, joins);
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
  }, [filters, joins, hasRows, workspaceMeta.revision, gridData?.totalRows]);

  const handleRunSql = async () => {
    if (!hasRows) return;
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

  const handleSaveFormula = () => {
    if (!formulaName.trim() || !liveValidation.valid) return;
    const nextField: CalculatedField = {
      id: editingFormulaId || `f-${Date.now()}`,
      name: formulaName.trim(),
      expression: formulaExpr.trim(),
      format: formulaFormat,
      dependencies: liveValidation.dependencies,
      valid: true,
    };
    const nextList = editingFormulaId
      ? formulas.map((f) => (f.id === editingFormulaId ? nextField : f))
      : [...formulas.filter((f) => f.name.toLowerCase() !== nextField.name.toLowerCase()), nextField];
    setFormulas(nextList);
    syncSharedConfig({ formulas: nextList });
    setEditingFormulaId(null);
    setFormulaName('');
    setFormulaExpr('');
  };

  const startEditFormula = (f: CalculatedField) => {
    setEditingFormulaId(f.id);
    setFormulaName(f.name);
    setFormulaExpr(f.expression);
    setFormulaFormat(f.format);
  };

  const handleAddFormattingRule = () => {
    if (!ruleField || !ruleVal.trim()) return;
    const rule: ConditionalFormatRule = {
      id: `fmt-${Date.now()}`,
      field: ruleField,
      operator: ruleOp,
      value: ruleVal.trim(),
      tone: ruleTone,
    };
    const next = [...formattingRules, rule];
    setFormattingRules(next);
    syncSharedConfig({ formattingRules: next });
    setRuleVal('');
  };

  const handleRemoveFormattingRule = (id: string) => {
    const next = formattingRules.filter((r) => r.id !== id);
    setFormattingRules(next);
    syncSharedConfig({ formattingRules: next });
  };

  const togglePin = (colName: string) => {
    if (!colName) return;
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

  const handleApplyJoin = (
    customPairs?: Array<{ leftKey: string; rightKey: string }>,
    customType?: JoinType,
    customCombineMode?: 'aggregate' | 'row'
  ) => {
    if (!leftModelObj || !rightModelObj || leftModelObj.id === rightModelObj.id) return;
    const pairs = (customPairs || joinKeyPairs).filter((p) => p.leftKey && p.rightKey);
    if (pairs.length === 0) return;
    const leftTable = leftModelObj.tables[0]?.name || leftModelObj.name;
    const rightTable = rightModelObj.tables[0]?.name || rightModelObj.name;
    const nextJoin: DatasetJoinSpec = {
      id: `join-${Date.now()}`,
      leftModelId: leftModelObj.id,
      leftTable,
      leftKey: pairs[0].leftKey,
      rightModelId: rightModelObj.id,
      rightTable,
      rightKey: pairs[0].rightKey,
      leftKeys: pairs.map((p) => p.leftKey),
      rightKeys: pairs.map((p) => p.rightKey),
      combineMode: customCombineMode || combineMode,
      joinType: customType || joinType,
    };
    const filteredExisting = joins.filter(
      (j) =>
        !(
          (j.leftModelId === leftModelObj.id && j.rightModelId === rightModelObj.id) ||
          (j.leftModelId === rightModelObj.id && j.rightModelId === leftModelObj.id)
        )
    );
    const next = [...filteredExisting, nextJoin];
    setJoins(next);
    syncSharedConfig({ joins: next });
  };

  const displayedRows = gridData?.rows || [];

  const columnDefs = useMemo<ColDef[]>(() => {
    const formulaNameSet = new Set(formulas.filter((f) => f.valid).map((f) => f.name));

    if (groupByFields.length > 0 && displayedRows.length > 0) {
      return Object.keys(displayedRows[0]).map((field) => {
        const isGroupKey = groupByFields.includes(field);
        const isCalc = formulaNameSet.has(field);
        const isNum = !isGroupKey;
        const calcSpec = isCalc ? formulas.find((f) => f.name === field) : undefined;
        return {
          field,
          headerName: isCalc ? `${field} (fx)` : field,
          pinned: isGroupKey ? 'left' : undefined,
          sortable: true,
          resizable: true,
          filter: isNum ? 'agNumberColumnFilter' : 'agTextColumnFilter',
          minWidth: isGroupKey ? 150 : 130,
          cellClass: isNum ? 'font-mono tabular-nums text-right' : 'font-medium',
          valueFormatter: (p) => {
            if (!isNum || p.value === undefined || p.value === null) return String(p.value ?? '');
            const n = Number(p.value);
            if (calcSpec?.format === 'percent' || field.includes('%')) return `${n.toFixed(2)}%`;
            return n.toLocaleString('en-IN', { maximumFractionDigits: 2 });
          },
        };
      });
    }

    const rawBaseFields =
      selectedColumns.length > 0
        ? selectedColumns.map((c) => ({
            field: c.alias,
            dataType: c.dataType,
            format: c.format,
          }))
        : Object.keys(displayedRows[0] || {})
            .filter((k) => !formulaNameSet.has(k))
            .map((k) => ({
              field: k,
              dataType: typeof (displayedRows[0]?.[k]) === 'number' ? ('number' as const) : ('string' as const),
              format: undefined,
            }));

    const seenBase = new Set<string>();
    const baseFields = rawBaseFields.filter((c) => {
      if (seenBase.has(c.field)) return false;
      seenBase.add(c.field);
      return true;
    });

    const formulaFields = formulas
      .filter((f) => f.valid && !seenBase.has(f.name))
      .map((f) => ({
        field: f.name,
        dataType: 'number' as const,
        format: f.format,
        isCalculated: true,
      }));

    return [...baseFields, ...formulaFields].map((col) => {
      const isNum = col.dataType === 'number';
      const isPinned = pinnedCols.includes(col.field);
      const colRules = formattingRules.filter((r) => r.field === col.field);
      return {
        field: col.field,
        headerName: 'isCalculated' in col && col.isCalculated ? `${col.field} (fx)` : col.field,
        pinned: isPinned ? 'left' : undefined,
        sortable: true,
        resizable: true,
        filter: isNum ? 'agNumberColumnFilter' : 'agTextColumnFilter',
        minWidth: 130,
        cellClass: (params) => {
          const classes: string[] = [];
          if (isNum) classes.push('font-mono tabular-nums text-right');
          for (const rule of colRules) {
            if (matchesFormatRule(params.value, rule)) {
              classes.push(toneToClass(rule.tone));
              break;
            }
          }
          if (colRules.length === 0) {
            const num = Number(params.value);
            if (col.field === 'Net Recovery' && num < 0) {
              classes.push('text-rose-600 dark:text-rose-400');
            } else if (col.field === 'Net Recovery' && num > 0) {
              classes.push('text-emerald-600 dark:text-emerald-400 font-semibold');
            }
          }
          return classes.join(' ');
        },
        valueFormatter: (p) => {
          if (!isNum || p.value === undefined || p.value === null) return String(p.value ?? '');
          const n = Number(p.value);
          if (col.format === 'percent' || col.field.includes('%')) return `${n.toFixed(2)}%`;
          return n.toLocaleString('en-IN', { maximumFractionDigits: 2 });
        },
      };
    });
  }, [selectedColumns, formulas, pinnedCols, formattingRules, groupByFields, displayedRows]);

  const pinnedBottomRowData = useMemo(() => {
    if (!gridData?.columnTotals || Object.keys(gridData.columnTotals).length === 0) return undefined;
    const totalsRow: Record<string, string | number> = {};
    const firstCol = columnDefs[0]?.field || Object.keys(gridData.columnTotals)[0] || 'Total';
    totalsRow[firstCol] = `Total (${gridData.totalRows.toLocaleString()} rows)`;
    for (const [k, v] of Object.entries(gridData.columnTotals)) {
      totalsRow[k] = v;
    }
    return [totalsRow];
  }, [gridData, columnDefs]);

  const handleSortChanged = (e: SortChangedEvent) => {
    const colState = e.api.getColumnState().find((c) => c.sort);
    if (colState && colState.colId) {
      setSortBy(colState.colId);
      setSortDir(colState.sort === 'asc' ? 'asc' : 'desc');
      setPage(1);
    } else if (sortBy) {
      setSortBy('');
      setPage(1);
    }
  };

  const handleExportCsv = () => {
    gridRef.current?.api.exportDataAsCsv({
      fileName: `analytics-page-${page}.csv`,
    });
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(displayedRows);
    XLSX.utils.book_append_sheet(wb, ws, 'Analytics Data');
    if (formulas.length > 0) {
      const formulaSheet = XLSX.utils.json_to_sheet(
        formulas.map((f) => ({ Name: f.name, Formula: f.expression, Format: f.format, Dependencies: f.dependencies.join(', ') }))
      );
      XLSX.utils.book_append_sheet(wb, formulaSheet, 'Calculated Formulas');
    }
    if (formattingRules.length > 0) {
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(formattingRules.map((r) => ({ Column: r.field, Operator: r.operator, Value: r.value, Tone: r.tone }))),
        'Formatting Rules'
      );
    }
    XLSX.writeFile(wb, `analytics-export-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const totalPages = gridData ? Math.max(1, Math.ceil(gridData.totalRows / pageSize)) : 1;
  const canEditWorkspace = user?.role !== 'Viewer';

  return (
    <div className="space-y-6">
      <FilterBar
        availableFields={availableColNames}
        rightActions={hasRows ? <ClearDataButton /> : undefined}
      />

      {/* Excel-Style Formula Studio */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <FunctionSquare className="h-4 w-4 text-sky-600" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900 dark:text-white">Excel-Style Calculated Column Engine</h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Shared across all connected users · Reference any loaded column in [Brackets]
              </p>
            </div>
          </div>
          {formulas.length > 0 && canEditWorkspace && (
            <button
              type="button"
              onClick={() => {
                setFormulas([]);
                syncSharedConfig({ formulas: [] });
              }}
              className="border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              Clear All Formulas
            </button>
          )}
        </div>

        <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-12">
          <div className="space-y-3 lg:col-span-7">
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
              <input
                type="text"
                value={formulaName}
                onChange={(e) => setFormulaName(e.target.value)}
                disabled={!canEditWorkspace}
                placeholder="Calculated column name"
                className="h-9 border border-slate-200 bg-slate-50 px-3 text-xs text-slate-900 outline-none focus:border-sky-600 disabled:opacity-60 sm:col-span-2 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
              <select
                value={formulaFormat}
                disabled={!canEditWorkspace}
                onChange={(e) => setFormulaFormat(e.target.value as 'currency' | 'percent' | 'number')}
                className="h-9 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 disabled:opacity-60 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                <option value="number">Number</option>
                <option value="currency">Currency (₹)</option>
                <option value="percent">Percentage (%)</option>
              </select>
            </div>

            <div className="relative">
              <div className="flex items-center border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-950">
                <span className="px-3 font-mono text-xs font-semibold text-sky-600">=</span>
                <input
                  type="text"
                  value={formulaExpr}
                  disabled={!canEditWorkspace}
                  onFocus={() => setShowAutocomplete(true)}
                  onChange={(e) => setFormulaExpr(e.target.value)}
                  placeholder="[Column A] + [Column B]"
                  className="h-9 w-full bg-transparent pr-3 font-mono text-xs text-slate-900 outline-none disabled:opacity-60 dark:text-slate-100"
                />
                {editingFormulaId && (
                  <button
                    type="button"
                    onClick={() => {
                      setEditingFormulaId(null);
                      setFormulaName('');
                      setFormulaExpr('');
                    }}
                    className="h-9 border-l border-slate-200 px-2.5 text-xs text-slate-500 hover:bg-slate-100 dark:border-slate-700 dark:hover:bg-slate-800"
                  >
                    Cancel
                  </button>
                )}
                <button
                  type="button"
                  onClick={handleSaveFormula}
                  disabled={!canEditWorkspace || !liveValidation.valid || !formulaName.trim()}
                  className="flex h-9 shrink-0 items-center gap-1 whitespace-nowrap bg-sky-600 px-3.5 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>{editingFormulaId ? 'Update Column' : 'Add Column'}</span>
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
              {formulas.length === 0 ? (
                <div className="border border-dashed border-slate-200 p-4 text-center text-xs text-slate-500 dark:border-slate-800">
                  No calculated columns defined.
                </div>
              ) : (
                formulas.map((f) => (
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
                    {canEditWorkspace && (
                      <div className="ml-2 flex shrink-0 items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => startEditFormula(f)}
                          title={`Edit ${f.name}`}
                          className="text-slate-400 hover:text-sky-600"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            const next = formulas.filter((item) => item.id !== f.id);
                            setFormulas(next);
                            syncSharedConfig({ formulas: next });
                          }}
                          title={`Remove ${f.name}`}
                          className="text-slate-400 hover:text-rose-600"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    )}
                  </div>
                ))
              )}
            </div>
          </div>
        </div>
      </section>

      {/* Multi-Key Dataset Combine & Join Workbench */}
      {(models.length >= 2 || joins.length > 0) && (
        <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
            <div className="flex items-center gap-2">
              <GitMerge className="h-4 w-4 text-sky-600" />
              <div>
                <h2 className="text-sm font-semibold text-slate-900 dark:text-white">
                  Combine &amp; Join Loaded Datasets (Composite Key Engine)
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  Combine datasets (e.g. Loss + Sales) accurately on multiple matching columns such as analytic_vertical &amp; brand without duplicate inflation
                </p>
              </div>
            </div>
            <div className="flex items-center gap-2">
              {joins.length > 0 && canEditWorkspace && (
                <button
                  type="button"
                  onClick={() => {
                    setJoins([]);
                    syncSharedConfig({ joins: [] });
                  }}
                  className="border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                >
                  Clear Joins ({joins.length})
                </button>
              )}
              <button
                type="button"
                onClick={() => setShowCombinePanel((v) => !v)}
                className="border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
              >
                {showCombinePanel ? 'Hide Builder' : 'Configure Combine'}
              </button>
            </div>
          </div>

          {joins.length === 0 && autoSuggestedPairs.length > 0 && models.length >= 2 && canEditWorkspace && (
            <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border border-sky-200 bg-sky-50/70 px-3.5 py-2.5 text-xs dark:border-sky-900 dark:bg-sky-950/30">
              <div className="text-slate-700 dark:text-slate-200">
                Detected {autoSuggestedPairs.length} shared key column(s) between{' '}
                <strong className="font-semibold">{leftModelObj?.name}</strong> and{' '}
                <strong className="font-semibold">{rightModelObj?.name}</strong>:{' '}
                <span className="font-mono text-sky-700 dark:text-sky-300">
                  {autoSuggestedPairs.map((p) => p.leftKey).join(' + ')}
                </span>
              </div>
              <button
                type="button"
                onClick={() => handleApplyJoin(autoSuggestedPairs, 'FULL', 'aggregate')}
                className="flex h-8 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700"
              >
                <GitMerge className="h-3.5 w-3.5" />
                <span>Combine by {autoSuggestedPairs.map((p) => p.leftKey).join(' + ')}</span>
              </button>
            </div>
          )}

          {showCombinePanel && models.length >= 2 && (
            <div className="mt-3 space-y-3">
              <div className="grid grid-cols-1 gap-2 sm:grid-cols-4">
                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-500">Left Dataset</label>
                  <select
                    value={joinLeftModelId}
                    onChange={(e) => setJoinLeftModelId(e.target.value)}
                    disabled={!canEditWorkspace}
                    className="h-8 w-full border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  >
                    {models.map((m) => (
                      <option key={m.id} value={m.id}>
                        {m.name} ({m.estimatedRows.toLocaleString('en-IN')})
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-500">Right Dataset</label>
                  <select
                    value={joinRightModelId}
                    onChange={(e) => setJoinRightModelId(e.target.value)}
                    disabled={!canEditWorkspace}
                    className="h-8 w-full border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  >
                    {models.map((m) => (
                      <option key={m.id} value={m.id}>
                        {m.name} ({m.estimatedRows.toLocaleString('en-IN')})
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-500">Join Strategy</label>
                  <select
                    value={joinType}
                    onChange={(e) => setJoinType(e.target.value as JoinType)}
                    disabled={!canEditWorkspace}
                    className="h-8 w-full border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  >
                    <option value="FULL">FULL OUTER (Keep All Keys)</option>
                    <option value="INNER">INNER (Matched Keys Only)</option>
                    <option value="LEFT">LEFT JOIN</option>
                    <option value="RIGHT">RIGHT JOIN</option>
                  </select>
                </div>

                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-500">Aggregation Mode</label>
                  <select
                    value={combineMode}
                    onChange={(e) => setCombineMode(e.target.value as 'aggregate' | 'row')}
                    disabled={!canEditWorkspace}
                    className="h-8 w-full border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  >
                    <option value="aggregate">Aggregate Sums by Keys (Exact)</option>
                    <option value="row">Row-by-Row Match</option>
                  </select>
                </div>
              </div>

              <div className="space-y-2 border border-slate-200 bg-slate-50 p-3 dark:border-slate-800 dark:bg-slate-950">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                    Matching Key Columns ({joinKeyPairs.length})
                  </span>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      disabled={!canEditWorkspace || leftJoinCols.length === 0 || rightJoinCols.length === 0}
                      onClick={() =>
                        setJoinKeyPairs((prev) => [
                          ...prev,
                          { leftKey: leftJoinCols[0], rightKey: rightJoinCols[0] },
                        ])
                      }
                      className="flex h-7 items-center gap-1 border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                    >
                      <Plus className="h-3 w-3" />
                      <span>Add Join Key</span>
                    </button>
                    <button
                      type="button"
                      disabled={
                        !canEditWorkspace ||
                        joinKeyPairs.length === 0 ||
                        !leftModelObj ||
                        !rightModelObj ||
                        leftModelObj.id === rightModelObj.id
                      }
                      onClick={() => handleApplyJoin()}
                      className="flex h-7 items-center gap-1 bg-sky-600 px-3 text-[11px] font-medium text-white hover:bg-sky-700 disabled:opacity-50"
                    >
                      <GitMerge className="h-3 w-3" />
                      <span>Apply Combine</span>
                    </button>
                  </div>
                </div>

                {joinKeyPairs.map((pair, idx) => (
                  <div key={idx} className="grid grid-cols-1 items-center gap-2 sm:grid-cols-11">
                    <select
                      value={pair.leftKey}
                      disabled={!canEditWorkspace}
                      onChange={(e) =>
                        setJoinKeyPairs((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, leftKey: e.target.value } : item))
                        )
                      }
                      className="h-8 border border-slate-200 bg-white px-2 font-mono text-xs text-slate-900 sm:col-span-5 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    >
                      {leftJoinCols.map((c) => (
                        <option key={c} value={c}>{c}</option>
                      ))}
                    </select>
                    <div className="text-center font-mono text-xs font-semibold text-slate-400 sm:col-span-1">=</div>
                    <select
                      value={pair.rightKey}
                      disabled={!canEditWorkspace}
                      onChange={(e) =>
                        setJoinKeyPairs((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, rightKey: e.target.value } : item))
                        )
                      }
                      className="h-8 border border-slate-200 bg-white px-2 font-mono text-xs text-slate-900 sm:col-span-4 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    >
                      {rightJoinCols.map((c) => (
                        <option key={c} value={c}>{c}</option>
                      ))}
                    </select>
                    <div className="flex justify-end sm:col-span-1">
                      {joinKeyPairs.length > 1 && canEditWorkspace && (
                        <button
                          type="button"
                          onClick={() => setJoinKeyPairs((prev) => prev.filter((_, i) => i !== idx))}
                          className="p-1 text-slate-400 hover:text-rose-600"
                          aria-label="Remove key pair"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {joins.length > 0 && (
            <div className="mt-3 flex flex-wrap gap-2">
              {joins.map((j) => {
                const lKeys = j.leftKeys?.length ? j.leftKeys : [j.leftKey];
                const rKeys = j.rightKeys?.length ? j.rightKeys : [j.rightKey];
                const keySummary = lKeys.map((k, idx) => `${k} = ${rKeys[idx] ?? rKeys[0] ?? k}`).join(' AND ');
                return (
                  <div
                    key={j.id}
                    className="inline-flex items-center gap-2 border border-sky-200 bg-sky-50 px-3 py-1.5 text-xs dark:border-sky-900 dark:bg-sky-950/30"
                  >
                    <span className="font-mono text-slate-800 dark:text-slate-100">
                      {j.leftTable} <strong className="text-sky-700 dark:text-sky-300">{j.joinType}</strong> {j.rightTable} ON ({keySummary})
                    </span>
                    <span className="border border-sky-300 bg-white px-1.5 py-0.5 text-[10px] font-semibold text-sky-700 dark:border-sky-800 dark:bg-slate-900 dark:text-sky-300">
                      {j.combineMode === 'aggregate' ? 'Aggregate Sums' : 'Row Match'}
                    </span>
                    {canEditWorkspace && (
                      <button
                        type="button"
                        onClick={() => {
                          const next = joins.filter((item) => item.id !== j.id);
                          setJoins(next);
                          syncSharedConfig({ joins: next });
                        }}
                        className="text-slate-400 hover:text-rose-600"
                        aria-label="Remove join"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </section>
      )}

      {/* Enterprise AG Grid Workbench */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-slate-900 dark:text-white">Data Grid (Virtualized Pagination)</h2>
            <p className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
              {gridData ? `${gridData.totalRows.toLocaleString()} rows · ${gridData.queryTimeMs} ms` : 'Loading...'}
              {joins.length > 0 ? ` · ${joins.length} active combine rule(s)` : ''}
              {groupByFields.length > 0 ? ` · Grouped by ${groupByFields.join(' + ')}` : ''}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-600 dark:text-slate-300">
              <Layers className="h-3.5 w-3.5 text-slate-400" />
              <span>Group By:</span>
              {groupByFields.map((gf) => (
                <span
                  key={gf}
                  className="inline-flex h-7 items-center gap-1 border border-sky-600 bg-sky-50 px-2 font-mono text-[11px] font-medium text-sky-800 dark:bg-sky-950/40 dark:text-sky-200"
                >
                  {gf}
                  <button
                    type="button"
                    onClick={() => setGroupByFields((prev) => prev.filter((item) => item !== gf))}
                    className="text-sky-600 hover:text-rose-600"
                    aria-label={`Remove group ${gf}`}
                  >
                    <X className="h-3 w-3" />
                  </button>
                </span>
              ))}
              <select
                value=""
                onChange={(e) => {
                  const val = e.target.value;
                  if (val === '__CLEAR__') {
                    setGroupByFields([]);
                  } else if (val === '__VERTICAL_BRAND__') {
                    const vCol = availableColNames.find((c) => /^analytic_vertical$|^vertical$/i.test(extractInnerColKey(c)));
                    const bCol = availableColNames.find((c) => /^brand$/i.test(extractInnerColKey(c)));
                    setGroupByFields([vCol, bCol].filter((x): x is string => Boolean(x)));
                  } else if (val && !groupByFields.includes(val)) {
                    setGroupByFields((prev) => [...prev, val]);
                  }
                }}
                disabled={!hasRows}
                aria-label="Add group by column"
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                <option value="">{groupByFields.length > 0 ? '+ Add Group Key...' : 'Detail Rows'}</option>
                {availableColNames.some((c) => /^analytic_vertical$|^vertical$/i.test(extractInnerColKey(c))) &&
                  availableColNames.some((c) => /^brand$/i.test(extractInnerColKey(c))) && (
                    <option value="__VERTICAL_BRAND__">Combine by analytic_vertical + brand</option>
                  )}
                {availableColNames
                  .filter((c) => !groupByFields.includes(c))
                  .map((c) => (
                    <option key={c} value={c}>{c}</option>
                  ))}
                {groupByFields.length > 0 && <option value="__CLEAR__">Reset to Detail Rows</option>}
              </select>
            </div>

            {availableColNames.length > 0 && (
              <div className="flex items-center">
                <select
                  value={pinSelectCol}
                  onChange={(e) => setPinSelectCol(e.target.value)}
                  aria-label="Column to pin"
                  className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                >
                  {availableColNames.map((c) => (
                    <option key={c} value={c}>
                      {pinnedCols.includes(c) ? `Pinned: ${c}` : c}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() => togglePin(pinSelectCol)}
                  className={`flex h-8 items-center gap-1 border border-l-0 px-2.5 text-xs ${
                    pinnedCols.includes(pinSelectCol)
                      ? 'border-sky-600 bg-sky-50 text-sky-700 dark:bg-sky-950/40 dark:text-sky-300'
                      : 'border-slate-200 text-slate-600 dark:border-slate-700 dark:text-slate-300'
                  }`}
                >
                  <Pin className="h-3.5 w-3.5" />
                  <span>{pinnedCols.includes(pinSelectCol) ? 'Unpin' : 'Pin'}</span>
                </button>
              </div>
            )}

            <button
              type="button"
              onClick={() => setShowFormatBuilder((v) => !v)}
              className={`flex h-8 items-center gap-1.5 whitespace-nowrap border px-3 text-xs font-medium ${
                formattingRules.length > 0 || showFormatBuilder
                  ? 'border-sky-600 bg-sky-50 text-sky-700 dark:bg-sky-950/40 dark:text-sky-300'
                  : 'border-slate-200 text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800'
              }`}
            >
              <Highlighter className="h-3.5 w-3.5" />
              <span>Rules ({formattingRules.length})</span>
            </button>

            <button
              type="button"
              disabled={!hasRows}
              onClick={handleExportCsv}
              className="flex h-8 items-center gap-1.5 whitespace-nowrap border border-slate-200 px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <Download className="h-3.5 w-3.5" />
              <span>CSV</span>
            </button>

            <button
              type="button"
              disabled={!hasRows}
              onClick={handleExportExcel}
              className="flex h-8 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              <span>Export Excel</span>
            </button>
          </div>
        </div>

        {/* Conditional Formatting Rule Builder */}
        {showFormatBuilder && (
          <div className="mb-4 space-y-3 border border-slate-200 bg-slate-50 p-3.5 dark:border-slate-800 dark:bg-slate-950">
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <span className="font-semibold text-slate-700 dark:text-slate-200">Highlight cells where:</span>
              <select
                value={ruleField}
                onChange={(e) => setRuleField(e.target.value)}
                disabled={!canEditWorkspace}
                className="h-8 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
              >
                {availableColNames.map((c) => (
                  <option key={c} value={c}>{c}</option>
                ))}
              </select>
              <select
                value={ruleOp}
                onChange={(e) => setRuleOp(e.target.value as FormatRuleOperator)}
                disabled={!canEditWorkspace}
                className="h-8 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
              >
                <option value="gt">&gt; Greater than</option>
                <option value="gte">&gt;= At least</option>
                <option value="lt">&lt; Less than</option>
                <option value="lte">&lt;= At most</option>
                <option value="eq">= Equals</option>
                <option value="contains">Contains</option>
              </select>
              <input
                type="text"
                value={ruleVal}
                disabled={!canEditWorkspace}
                onChange={(e) => setRuleVal(e.target.value)}
                placeholder="Threshold or text..."
                className="h-8 w-36 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
              />
              <select
                value={ruleTone}
                onChange={(e) => setRuleTone(e.target.value as FormatRuleTone)}
                disabled={!canEditWorkspace}
                className="h-8 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
              >
                <option value="rose">Alert (Red)</option>
                <option value="amber">Warning (Amber)</option>
                <option value="emerald">Target (Green)</option>
                <option value="sky">Accent (Blue)</option>
              </select>
              <button
                type="button"
                disabled={!canEditWorkspace || !ruleField || !ruleVal.trim()}
                onClick={handleAddFormattingRule}
                className="flex h-8 items-center gap-1 bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Add Rule</span>
              </button>
            </div>

            {formattingRules.length > 0 && (
              <div className="flex flex-wrap gap-2">
                {formattingRules.map((r) => (
                  <div
                    key={r.id}
                    className="inline-flex items-center gap-2 border border-slate-200 bg-white px-2.5 py-1 text-xs dark:border-slate-700 dark:bg-slate-900"
                  >
                    <span className={`px-1.5 py-0.5 text-[11px] ${toneToClass(r.tone)}`}>{r.tone}</span>
                    <span className="font-mono text-slate-700 dark:text-slate-200">
                      {r.field} {r.operator} {r.value}
                    </span>
                    {canEditWorkspace && (
                      <button
                        type="button"
                        onClick={() => handleRemoveFormattingRule(r.id)}
                        className="text-slate-400 hover:text-rose-600"
                        aria-label="Remove rule"
                      >
                        <Trash2 className="h-3 w-3" />
                      </button>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {!hasRows ? (
          <div className="flex h-64 flex-col items-center justify-center gap-3 border border-dashed border-slate-200 bg-slate-50/70 p-6 text-center dark:border-slate-800 dark:bg-slate-950/50">
            <p className="text-sm font-medium text-slate-700 dark:text-slate-300">No rows available in grid</p>
            <p className="text-xs text-slate-500">Pull data from Power BI Service or upload CSV/Excel to view and analyze rows.</p>
            <button
              type="button"
              onClick={() => setPowerBiModalOpen(true)}
              className="h-9 bg-sky-600 px-4 text-xs font-medium text-white hover:bg-sky-700"
            >
              Get Data from Power BI
            </button>
          </div>
        ) : (
          <div className="h-[460px] w-full border border-slate-200 dark:border-slate-800">
            <AgGridReact
              ref={gridRef}
              theme={gridTheme}
              rowData={displayedRows}
              columnDefs={columnDefs}
              pinnedBottomRowData={pinnedBottomRowData}
              animateRows={false}
              suppressColumnVirtualisation={false}
              rowBuffer={20}
              onSortChanged={handleSortChanged}
            />
          </div>
        )}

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
            {isFetching && <span className="text-sky-600">Loading page...</span>}
          </div>

          <div className="flex items-center gap-2 font-mono tabular-nums">
            <button
              type="button"
              disabled={page <= 1 || !hasRows}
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
              disabled={page >= totalPages || !hasRows}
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
                Engine: {duckdbStatus.mode} · Loaded rows: {duckdbStatus.rowsLoaded.toLocaleString()} · {duckdbStatus.loadTimeMs} ms
              </p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setSqlText('SELECT * FROM fact_analytics LIMIT 25')}
              disabled={!hasRows}
              className="h-8 border border-slate-200 px-2.5 text-xs font-medium text-slate-600 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              Sample 25 Rows
            </button>
            <button
              type="button"
              onClick={handleRunSql}
              disabled={sqlRunning || !hasRows}
              className="flex h-8 items-center gap-1.5 whitespace-nowrap bg-teal-700 px-3 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-50"
            >
              <Play className="h-3.5 w-3.5" />
              <span>{sqlRunning ? 'Executing...' : 'Run DuckDB SQL'}</span>
            </button>
          </div>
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
              {!hasRows ? (
                <div className="p-8 text-center text-xs text-slate-500">Load a dataset to execute DuckDB SQL queries.</div>
              ) : (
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
              )}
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
