import { Fragment, useEffect, useMemo, useState } from 'react';
import { useQuery } from '@tanstack/react-query';
import { ChevronDown, ChevronRight, FileSpreadsheet } from 'lucide-react';
import * as XLSX from 'xlsx';
import { fetchPivotMatrix, fetchSemanticModels } from '../lib/apiClient';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import { ClearDataButton } from './ClearDataButton';
import { FilterBar } from './FilterBar';

function formatMetric(val: number, field: string): string {
  if (/unit|qty|count/i.test(field)) return Math.round(val).toLocaleString('en-IN');
  if (Math.abs(val) >= 1e7) return `₹${(val / 1e7).toFixed(2)} Cr`;
  if (Math.abs(val) >= 1e5) return `₹${(val / 1e5).toFixed(1)} L`;
  return `₹${Math.round(val).toLocaleString('en-IN')}`;
}

export function PivotWorkbench() {
  const filters = useAnalyticsStore((s) => s.filters);
  const user = useAnalyticsStore((s) => s.user);
  const setPowerBiModalOpen = useAnalyticsStore((s) => s.setPowerBiModalOpen);

  const [rowField, setRowField] = useState('City');
  const [colField, setColField] = useState('Month');
  const [valueField, setValueField] = useState('Loss Value');
  const [expandedRows, setExpandedRows] = useState<Record<string, boolean>>({});

  const { data: modelsData } = useQuery({
    queryKey: ['semantic-models', user?.id],
    queryFn: fetchSemanticModels,
    enabled: Boolean(user),
  });

  const sourceColumns = modelsData?.datasetStatus?.sourceColumns || [];
  const hasDataset = (modelsData?.datasetStatus?.rowCount ?? 0) > 0;

  const { textCols, numCols } = useMemo(() => {
    const texts = sourceColumns.filter((c) => c.dataType !== 'number').map((c) => c.name);
    const nums = sourceColumns.filter((c) => c.dataType === 'number').map((c) => c.name);
    return {
      textCols: texts.length > 0 ? texts : ['City', 'Vertical', 'Brand', 'Month'],
      numCols: nums.length > 0 ? nums : ['Loss Value', 'Recovery Value', 'Sales Value', 'Units'],
    };
  }, [sourceColumns]);

  useEffect(() => {
    if (sourceColumns.length > 0) {
      if (!textCols.includes(rowField)) setRowField(textCols[0] || 'City');
      if (!textCols.includes(colField)) setColField(textCols[1] || textCols[0] || 'Month');
      if (!numCols.includes(valueField)) setValueField(numCols[0] || 'Loss Value');
    }
  }, [sourceColumns, textCols, numCols, rowField, colField, valueField]);

  const { data, isLoading, isFetching } = useQuery({
    queryKey: ['pivot-matrix', filters, rowField, colField, valueField],
    queryFn: () => fetchPivotMatrix({ filters, rowField, colField, valueField }),
    placeholderData: (prev) => prev,
    enabled: hasDataset,
  });

  const toggleExpand = (rowKey: string) => {
    setExpandedRows((prev) => ({ ...prev, [rowKey]: !prev[rowKey] }));
  };

  const handleExportPivot = () => {
    if (!data) return;
    const sheetRows = data.rows.map((r) => {
      const obj: Record<string, string | number> = { [data.rowField]: r.rowKey };
      for (const c of data.columns) {
        obj[c] = r.cells[c]?.value ?? 0;
      }
      obj['Grand Total'] = r.total;
      return obj;
    });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sheetRows);
    XLSX.utils.book_append_sheet(wb, ws, 'Pivot Matrix');
    XLSX.writeFile(wb, `pivot-${rowField}-by-${colField}.xlsx`);
  };

  const maxCellValue =
    data?.rows.reduce((max, r) => {
      for (const c of data.columns) {
        const v = r.cells[c]?.value ?? 0;
        if (v > max) max = v;
      }
      return max;
    }, 1) || 1;

  return (
    <div className="space-y-6">
      <FilterBar rightActions={hasDataset ? <ClearDataButton /> : undefined} />

      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4 dark:border-slate-800">
          <div>
            <h2 className="text-base font-semibold text-slate-900 dark:text-white">Excel-Style Pivot & Drill-Down Matrix</h2>
            <p className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
              {hasDataset
                ? `Click any row header to drill down · ${data ? `${data.queryTimeMs} ms` : 'Computing...'}${isFetching ? ' · Refreshing' : ''}`
                : 'Load a dataset to configure dynamic pivot rows, columns, and measures'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs">
            <label className="flex items-center gap-1.5 text-slate-600 dark:text-slate-300">
              <span>Rows</span>
              <select
                value={rowField}
                onChange={(e) => {
                  setRowField(e.target.value);
                  setExpandedRows({});
                }}
                disabled={!hasDataset}
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                {textCols.map((d) => (
                  <option key={d} value={d}>{d}</option>
                ))}
              </select>
            </label>

            <label className="flex items-center gap-1.5 text-slate-600 dark:text-slate-300">
              <span>Columns</span>
              <select
                value={colField}
                onChange={(e) => setColField(e.target.value)}
                disabled={!hasDataset}
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                {textCols.map((d) => (
                  <option key={d} value={d}>{d}</option>
                ))}
              </select>
            </label>

            <label className="flex items-center gap-1.5 text-slate-600 dark:text-slate-300">
              <span>Values</span>
              <select
                value={valueField}
                onChange={(e) => setValueField(e.target.value)}
                disabled={!hasDataset}
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                {numCols.map((m) => (
                  <option key={m} value={m}>{m}</option>
                ))}
              </select>
            </label>

            <button
              type="button"
              disabled={!hasDataset || !data?.rows.length}
              onClick={handleExportPivot}
              className="flex h-8 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              <span>Export Pivot</span>
            </button>
          </div>
        </div>

        <div className="mt-4 overflow-x-auto border border-slate-200 dark:border-slate-800">
          {!hasDataset ? (
            <div className="flex h-56 flex-col items-center justify-center gap-3 bg-slate-50/70 p-6 text-center dark:bg-slate-950/50">
              <p className="text-sm font-medium text-slate-700 dark:text-slate-300">No active dataset for pivot analysis</p>
              <button
                type="button"
                onClick={() => setPowerBiModalOpen(true)}
                className="h-9 bg-sky-600 px-4 text-xs font-medium text-white hover:bg-sky-700"
              >
                Get Data from Power BI
              </button>
            </div>
          ) : isLoading && !data ? (
            <div className="p-8 text-center text-sm text-slate-500">Computing pivot matrix...</div>
          ) : (
            <table className="w-full border-collapse text-left text-xs tabular-nums">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-300">
                  <th className="sticky left-0 z-10 min-w-[180px] border-r border-slate-200 bg-slate-50 px-3 py-2.5 font-semibold dark:border-slate-800 dark:bg-slate-950">
                    {rowField} / Drill-down
                  </th>
                  {(data?.columns || []).map((col) => (
                    <th key={col} className="whitespace-nowrap px-3 py-2.5 text-right font-medium">
                      {col}
                    </th>
                  ))}
                  <th className="whitespace-nowrap border-l border-slate-200 bg-slate-100 px-3 py-2.5 text-right font-semibold dark:border-slate-800 dark:bg-slate-900">
                    Grand Total
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {(data?.rows || []).map((row) => {
                  const isExpanded = Boolean(expandedRows[row.rowKey]);
                  return (
                    <Fragment key={row.rowKey}>
                      <tr
                        onClick={() => toggleExpand(row.rowKey)}
                        className="cursor-pointer hover:bg-slate-50 dark:hover:bg-slate-800/50"
                      >
                        <td className="sticky left-0 z-10 flex items-center gap-1.5 border-r border-slate-200 bg-white px-3 py-2 font-medium text-slate-900 dark:border-slate-800 dark:bg-slate-900 dark:text-white">
                          {isExpanded ? (
                            <ChevronDown className="h-3.5 w-3.5 text-sky-600" />
                          ) : (
                            <ChevronRight className="h-3.5 w-3.5 text-slate-400" />
                          )}
                          <span>{row.rowKey}</span>
                        </td>
                        {(data?.columns || []).map((col) => {
                          const val = row.cells[col]?.value ?? 0;
                          const intensity = val / maxCellValue;
                          const heatBg =
                            intensity > 0.72
                              ? 'bg-rose-50/80 dark:bg-rose-950/35'
                              : intensity > 0.42
                                ? 'bg-sky-50/70 dark:bg-sky-950/25'
                                : '';
                          return (
                            <td key={col} className={`whitespace-nowrap px-3 py-2 text-right font-mono text-slate-700 dark:text-slate-300 ${heatBg}`}>
                              {formatMetric(val, valueField)}
                            </td>
                          );
                        })}
                        <td className="whitespace-nowrap border-l border-slate-200 bg-slate-50 px-3 py-2 text-right font-mono font-semibold text-slate-900 dark:border-slate-800 dark:bg-slate-950 dark:text-white">
                          {formatMetric(row.total, valueField)}
                        </td>
                      </tr>

                      {isExpanded && (
                        <tr>
                          <td colSpan={(data?.columns.length || 0) + 2} className="bg-slate-50/80 p-3 dark:bg-slate-950/80">
                            <div className="mb-2 text-[11px] font-semibold text-slate-600 dark:text-slate-300">
                              Top Item Drill-down for {row.rowKey}
                            </div>
                            <div className="overflow-x-auto border border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-900">
                              <table className="w-full text-left text-[11px] tabular-nums">
                                <thead className="border-b border-slate-200 bg-slate-50 text-slate-500 dark:border-slate-800 dark:bg-slate-950">
                                  <tr>
                                    <th className="px-2.5 py-1.5">FSN / Item</th>
                                    <th className="px-2.5 py-1.5">Vertical</th>
                                    <th className="px-2.5 py-1.5">Brand</th>
                                    <th className="px-2.5 py-1.5 text-right">Units</th>
                                    <th className="px-2.5 py-1.5 text-right">Loss Value</th>
                                    <th className="px-2.5 py-1.5 text-right">Recovery Value</th>
                                    <th className="px-2.5 py-1.5 text-right">Net Impact</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                                  {row.drillItems.map((item) => (
                                    <tr key={item.fsn}>
                                      <td className="px-2.5 py-1 font-mono font-medium text-sky-700 dark:text-sky-400">{item.fsn}</td>
                                      <td className="px-2.5 py-1 text-slate-600 dark:text-slate-300">{item.vertical}</td>
                                      <td className="px-2.5 py-1 text-slate-600 dark:text-slate-300">{item.brand}</td>
                                      <td className="px-2.5 py-1 text-right font-mono">{item.units.toLocaleString('en-IN')}</td>
                                      <td className="px-2.5 py-1 text-right font-mono text-rose-600 dark:text-rose-400">
                                        ₹{Math.round(item.lossValue).toLocaleString('en-IN')}
                                      </td>
                                      <td className="px-2.5 py-1 text-right font-mono text-emerald-600 dark:text-emerald-400">
                                        ₹{Math.round(item.recoveryValue).toLocaleString('en-IN')}
                                      </td>
                                      <td className="px-2.5 py-1 text-right font-mono">
                                        ₹{Math.round(item.netImpact).toLocaleString('en-IN')}
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="border-t-2 border-slate-300 bg-slate-100 font-semibold text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-white">
                  <td className="sticky left-0 z-10 border-r border-slate-200 bg-slate-100 px-3 py-2.5 dark:border-slate-800 dark:bg-slate-950">
                    Column Total
                  </td>
                  {(data?.columns || []).map((col) => (
                    <td key={col} className="whitespace-nowrap px-3 py-2.5 text-right font-mono">
                      {formatMetric(data?.columnTotals[col] ?? 0, valueField)}
                    </td>
                  ))}
                  <td className="whitespace-nowrap border-l border-slate-200 px-3 py-2.5 text-right font-mono dark:border-slate-800">
                    {formatMetric(data?.grandTotal ?? 0, valueField)}
                  </td>
                </tr>
              </tfoot>
            </table>
          )}
        </div>
      </section>
    </div>
  );
}
