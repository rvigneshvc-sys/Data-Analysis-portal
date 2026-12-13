import { useMemo, useState } from 'react';
import { useQuery, useMutation } from '@tanstack/react-query';
import { ArrowDownRight, ArrowUpRight, Database, FileSpreadsheet, RefreshCw, Send, Sparkles, Upload } from 'lucide-react';
import * as XLSX from 'xlsx';
import { askAiQuestion, fetchAnalyticsSummary, fetchGeminiInsights } from '../lib/apiClient';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import { ClearDataButton } from './ClearDataButton';
import { EChartPanel } from './EChartPanel';
import { FilterBar } from './FilterBar';
import type { AiInsightCard } from '../types/analytics';

function formatCr(val: number): string {
  const abs = Math.abs(val);
  if (abs >= 1e7) return `₹${(val / 1e7).toFixed(2)} Cr`;
  if (abs >= 1e5) return `₹${(val / 1e5).toFixed(2)} L`;
  return `₹${Math.round(val).toLocaleString('en-IN')}`;
}

export function ExecutiveDashboard() {
  const filters = useAnalyticsStore((s) => s.filters);
  const updateFilters = useAnalyticsStore((s) => s.updateFilters);
  const theme = useAnalyticsStore((s) => s.theme);
  const setPowerBiModalOpen = useAnalyticsStore((s) => s.setPowerBiModalOpen);
  const setActiveSection = useAnalyticsStore((s) => s.setActiveSection);

  const [nlQuestion, setNlQuestion] = useState('');
  const [aiInsightsOverride, setAiInsightsOverride] = useState<{ cards: AiInsightCard[]; source: string } | null>(null);

  const { data, isLoading, isFetching, error } = useQuery({
    queryKey: ['analytics-summary', filters],
    queryFn: () => fetchAnalyticsSummary(filters),
    placeholderData: (prev) => prev,
  });

  const refreshAiMutation = useMutation({
    mutationFn: () => fetchGeminiInsights(filters),
    onSuccess: (res) => {
      setAiInsightsOverride({ cards: res.insights, source: res.source });
    },
  });

  const askMutation = useMutation({
    mutationFn: (q: string) => askAiQuestion(q, filters),
  });

  const axisColor = theme === 'dark' ? '#94a3b8' : '#475569';
  const splitLineColor = theme === 'dark' ? 'rgba(148,163,184,0.12)' : 'rgba(15,23,42,0.08)';

  const barOption = useMemo(() => {
    const rows = data?.charts.byCity || [];
    return {
      tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
      legend: { top: 0, right: 0, textStyle: { color: axisColor, fontSize: 12 } },
      grid: { left: 16, right: 16, top: 36, bottom: 12, containLabel: true },
      xAxis: {
        type: 'category',
        data: rows.map((r) => r.city),
        axisLabel: { color: axisColor, fontSize: 11 },
        axisLine: { lineStyle: { color: splitLineColor } },
      },
      yAxis: {
        type: 'value',
        axisLabel: {
          color: axisColor,
          fontSize: 11,
          formatter: (v: number) => (v >= 1e7 ? `₹${(v / 1e7).toFixed(0)}Cr` : `₹${Math.round(v / 1000)}k`),
        },
        splitLine: { lineStyle: { color: splitLineColor } },
      },
      series: [
        {
          name: 'Gross Loss',
          type: 'bar',
          barMaxWidth: 26,
          itemStyle: { color: '#0F6CBD', borderRadius: [2, 2, 0, 0] },
          data: rows.map((r) => r.lossValue),
        },
        {
          name: 'Recovery',
          type: 'bar',
          barMaxWidth: 26,
          itemStyle: { color: '#0D9488', borderRadius: [2, 2, 0, 0] },
          data: rows.map((r) => r.recoveryValue),
        },
      ],
    };
  }, [data?.charts.byCity, axisColor, splitLineColor]);

  const lineOption = useMemo(() => {
    const rows = data?.charts.byMonth || [];
    return {
      tooltip: { trigger: 'axis' },
      legend: { top: 0, right: 0, textStyle: { color: axisColor, fontSize: 12 } },
      grid: { left: 16, right: 16, top: 36, bottom: 12, containLabel: true },
      xAxis: {
        type: 'category',
        data: rows.map((r) => r.month.replace(' 2026', '')),
        axisLabel: { color: axisColor, fontSize: 11 },
      },
      yAxis: [
        {
          type: 'value',
          axisLabel: {
            color: axisColor,
            fontSize: 11,
            formatter: (v: number) => (v >= 1e7 ? `₹${(v / 1e7).toFixed(0)}Cr` : `₹${Math.round(v / 1000)}k`),
          },
          splitLine: { lineStyle: { color: splitLineColor } },
        },
        {
          type: 'value',
          axisLabel: { color: axisColor, fontSize: 11, formatter: '{value}%' },
          splitLine: { show: false },
        },
      ],
      series: [
        {
          name: 'Loss Value',
          type: 'line',
          smooth: true,
          symbolSize: 6,
          itemStyle: { color: '#DC2626' },
          areaStyle: { color: 'rgba(220,38,38,0.08)' },
          data: rows.map((r) => r.lossValue),
        },
        {
          name: 'Recovery Value',
          type: 'line',
          smooth: true,
          symbolSize: 6,
          itemStyle: { color: '#16A34A' },
          data: rows.map((r) => r.recoveryValue),
        },
        {
          name: 'Loss %',
          type: 'line',
          yAxisIndex: 1,
          smooth: true,
          lineStyle: { type: 'dashed', width: 2 },
          itemStyle: { color: '#D97706' },
          data: rows.map((r) => r.lossPct),
        },
      ],
    };
  }, [data?.charts.byMonth, axisColor, splitLineColor]);

  const pieOption = useMemo(() => {
    const rows = data?.charts.byVertical || [];
    return {
      tooltip: { trigger: 'item', formatter: '{b}: ₹{c} ({d}%)' },
      legend: { bottom: 0, textStyle: { color: axisColor, fontSize: 11 } },
      color: ['#0F6CBD', '#0D9488', '#D97706', '#4F46E5', '#DB2777', '#64748B'],
      series: [
        {
          name: 'Vertical Loss Share',
          type: 'pie',
          radius: ['45%', '72%'],
          center: ['50%', '44%'],
          avoidLabelOverlap: true,
          label: { color: axisColor, fontSize: 11, formatter: '{b}\n{d}%' },
          data: rows.map((r) => ({ name: r.vertical, value: r.lossValue })),
        },
      ],
    };
  }, [data?.charts.byVertical, axisColor]);

  const waterfallOption = useMemo(() => {
    const steps = data?.charts.waterfall || [];
    if (steps.length < 5) return {};
    const gross = steps[0].value;
    const disposal = steps[1].value;
    const sr = Math.abs(steps[2].value);
    const salvage = Math.abs(steps[3].value);
    const net = steps[4].value;

    const helper = [0, gross, gross + disposal - sr, gross + disposal - sr - salvage, 0];
    const positive = [gross, disposal, '-', '-', net];
    const negative = ['-', '-', sr, salvage, '-'];

    return {
      tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
      grid: { left: 16, right: 16, top: 24, bottom: 12, containLabel: true },
      xAxis: {
        type: 'category',
        data: steps.map((s) => s.step),
        axisLabel: { color: axisColor, fontSize: 11 },
      },
      yAxis: {
        type: 'value',
        axisLabel: {
          color: axisColor,
          fontSize: 11,
          formatter: (v: number) => (v >= 1e7 ? `₹${(v / 1e7).toFixed(0)}Cr` : `₹${Math.round(v / 1000)}k`),
        },
        splitLine: { lineStyle: { color: splitLineColor } },
      },
      series: [
        {
          name: 'Base',
          type: 'bar',
          stack: 'Total',
          silent: true,
          itemStyle: { borderColor: 'transparent', color: 'transparent' },
          data: helper,
        },
        {
          name: 'Exposure',
          type: 'bar',
          stack: 'Total',
          itemStyle: { color: '#0F6CBD' },
          data: positive,
        },
        {
          name: 'Recovery Offset',
          type: 'bar',
          stack: 'Total',
          itemStyle: { color: '#16A34A' },
          data: negative,
        },
      ],
    };
  }, [data?.charts.waterfall, axisColor, splitLineColor]);

  const heatmapOption = useMemo(() => {
    const items = data?.charts.heatmap || [];
    const cities = Array.from(new Set(items.map((i) => i.city)));
    const verticals = Array.from(new Set(items.map((i) => i.vertical)));
    const maxVal = Math.max(1, ...items.map((i) => i.lossValue));

    const points = items.map((i) => [verticals.indexOf(i.vertical), cities.indexOf(i.city), i.lossValue]);

    return {
      tooltip: {
        position: 'top',
        formatter: (p: { value: [number, number, number] }) => {
          const v = verticals[p.value[0]] || '';
          const c = cities[p.value[1]] || '';
          return `${c} · ${v}<br/>Loss: ${formatCr(p.value[2])}`;
        },
      },
      grid: { left: 16, right: 16, top: 16, bottom: 48, containLabel: true },
      xAxis: {
        type: 'category',
        data: verticals,
        axisLabel: { color: axisColor, fontSize: 11 },
        splitArea: { show: true },
      },
      yAxis: {
        type: 'category',
        data: cities,
        axisLabel: { color: axisColor, fontSize: 11 },
        splitArea: { show: true },
      },
      visualMap: {
        min: 0,
        max: maxVal,
        calculable: false,
        orient: 'horizontal',
        left: 'center',
        bottom: 0,
        textStyle: { color: axisColor, fontSize: 11 },
        inRange: {
          color: theme === 'dark' ? ['#1e293b', '#0284c7', '#dc2626'] : ['#e0f2fe', '#0284c7', '#b91c1c'],
        },
      },
      series: [
        {
          name: 'Loss Intensity',
          type: 'heatmap',
          data: points,
          label: { show: false },
          emphasis: { itemStyle: { shadowBlur: 6, shadowColor: 'rgba(0,0,0,0.25)' } },
        },
      ],
    };
  }, [data?.charts.heatmap, axisColor, theme]);

  const treemapOption = useMemo(() => {
    const nodes = data?.charts.treemap || [];
    return {
      tooltip: {
        formatter: (info: { name: string; value: number }) => `${info.name}: ${formatCr(info.value)}`,
      },
      color: ['#0F6CBD', '#0D9488', '#D97706', '#4F46E5', '#0284C7', '#64748B'],
      series: [
        {
          type: 'treemap',
          roam: false,
          nodeClick: 'zoomToNode',
          breadcrumb: { show: true, top: 0, itemStyle: { color: theme === 'dark' ? '#1e293b' : '#f1f5f9' } },
          label: { show: true, formatter: '{b}', fontSize: 11 },
          upperLabel: { show: true, height: 22, color: '#fff', fontSize: 11 },
          itemStyle: { borderColor: theme === 'dark' ? '#0f172a' : '#ffffff', borderWidth: 1, gapWidth: 1 },
          data: nodes,
        },
      ],
    };
  }, [data?.charts.treemap, theme]);

  const sankeyOption = useMemo(() => {
    const sankey = data?.charts.sankey;
    if (!sankey) return {};
    return {
      tooltip: { trigger: 'item', triggerOn: 'mousemove' },
      series: [
        {
          type: 'sankey',
          layout: 'none',
          emphasis: { focus: 'adjacency' },
          nodeAlign: 'justify',
          label: { color: axisColor, fontSize: 11 },
          lineStyle: { color: 'gradient', curveness: 0.45, opacity: 0.35 },
          data: sankey.nodes,
          links: sankey.links,
        },
      ],
    };
  }, [data?.charts.sankey, axisColor]);

  const kpis = data?.kpis;
  const datasetRowCount = data?.datasetRowCount ?? kpis?.totalRecords ?? 0;
  const insights = aiInsightsOverride?.cards ?? data?.insights ?? [];
  const resetFilters = useAnalyticsStore((s) => s.resetFilters);

  const handleAsk = (e: React.FormEvent) => {
    e.preventDefault();
    if (!nlQuestion.trim()) return;
    askMutation.mutate(nlQuestion.trim());
  };

  if (!isLoading && kpis && datasetRowCount === 0) {
    return (
      <div className="space-y-6">
        <section className="border border-slate-200 bg-white p-10 text-center dark:border-slate-800 dark:bg-slate-900">
          <div className="mx-auto max-w-lg space-y-4">
            <h1 className="font-display text-xl font-semibold text-slate-900 dark:text-white">
              No dataset loaded in workspace
            </h1>
            <p className="text-sm leading-relaxed text-slate-600 dark:text-slate-400">
              Connect your Microsoft Power BI Service workspace or import a CSV, Excel, or JSON file to populate executive KPIs, charts, pivot tables, and formula analysis.
            </p>
            <div className="flex flex-wrap items-center justify-center gap-3 pt-2">
              <button
                type="button"
                onClick={() => setPowerBiModalOpen(true)}
                className="flex h-10 items-center gap-2 whitespace-nowrap bg-sky-600 px-5 text-xs font-semibold text-white hover:bg-sky-700"
              >
                <Database className="h-4 w-4" />
                <span>Get Data from Power BI Service</span>
              </button>
              <button
                type="button"
                onClick={() => setActiveSection('models')}
                className="flex h-10 items-center gap-2 whitespace-nowrap border border-slate-200 bg-white px-5 text-xs font-semibold text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200 dark:hover:bg-slate-800"
              >
                <Upload className="h-4 w-4" />
                <span>Import CSV / Excel File</span>
              </button>
            </div>
          </div>
        </section>
      </div>
    );
  }

  if (!isLoading && kpis && datasetRowCount > 0 && kpis.totalRecords === 0) {
    return (
      <div className="space-y-6">
        <FilterBar
          cascading={data?.cascading}
          rightActions={<ClearDataButton onCleared={() => setAiInsightsOverride(null)} />}
        />
        <section className="border border-slate-200 bg-white p-8 text-center dark:border-slate-800 dark:bg-slate-900">
          <p className="text-sm font-medium text-slate-800 dark:text-slate-200">
            No rows match the active filters ({datasetRowCount.toLocaleString('en-IN')} rows loaded in workspace)
          </p>
          <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">
            Adjust or reset your filter selections to view executive metrics and charts.
          </p>
          <button
            type="button"
            onClick={resetFilters}
            className="mt-4 h-9 bg-sky-600 px-4 text-xs font-semibold text-white hover:bg-sky-700"
          >
            Reset Filters
          </button>
        </section>
      </div>
    );
  }

  const handleExportSnapshot = () => {
    if (!data) return;
    const wb = XLSX.utils.book_new();
    const kpiSheet = XLSX.utils.json_to_sheet([
      { Metric: 'Total Loss', Value: data.kpis.totalLoss },
      { Metric: 'Total Recovery', Value: data.kpis.totalRecovery },
      { Metric: 'Net Impact', Value: data.kpis.netImpact },
      { Metric: 'Loss % of Sales', Value: data.kpis.lossPct },
      { Metric: 'Recovery %', Value: data.kpis.recoveryPct },
      { Metric: 'Sales Value', Value: data.kpis.salesValue },
      { Metric: 'Total Records', Value: data.kpis.totalRecords },
    ]);
    XLSX.utils.book_append_sheet(wb, kpiSheet, 'Executive KPIs');
    if (data.charts.byCity.length > 0) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data.charts.byCity), 'By City');
    }
    if (data.charts.byMonth.length > 0) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data.charts.byMonth), 'By Month');
    }
    if (data.charts.byVertical.length > 0) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data.charts.byVertical), 'By Vertical');
    }
    if (insights.length > 0) {
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(insights.map((i) => ({ Category: i.category, Title: i.title, Metric: i.metricValue, Summary: i.summary, Action: i.recommendedAction }))),
        'Insights'
      );
    }
    XLSX.writeFile(wb, `executive-snapshot-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  return (
    <div className="space-y-6">
      <FilterBar
        cascading={data?.cascading}
        rightActions={
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={!data || (kpis?.totalRecords ?? 0) === 0}
              onClick={handleExportSnapshot}
              className="flex h-9 items-center gap-1.5 whitespace-nowrap border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <FileSpreadsheet className="h-3.5 w-3.5 text-sky-600" />
              <span>Export Snapshot</span>
            </button>
            <ClearDataButton onCleared={() => setAiInsightsOverride(null)} />
          </div>
        }
      />

      {error && (
        <div className="border border-rose-300 bg-rose-50 px-4 py-3 text-sm text-rose-800 dark:border-rose-800 dark:bg-rose-950/40 dark:text-rose-200">
          Failed to query analytics engine: {error instanceof Error ? error.message : 'Unknown error'}
        </div>
      )}

      {/* KPI Strip */}
      <section aria-label="Executive KPIs" className="grid grid-cols-2 gap-4 md:grid-cols-3 xl:grid-cols-6">
        {isLoading && !kpis
          ? Array.from({ length: 6 }).map((_, idx) => (
              <div key={idx} className="h-24 animate-pulse border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900" />
            ))
          : kpis && [
              {
                label: 'Total Loss',
                value: formatCr(kpis.totalLoss),
                meta: `${kpis.lossPct}% of sales`,
                tone: 'text-rose-600 dark:text-rose-400',
                Icon: ArrowUpRight,
              },
              {
                label: 'Total Recovery',
                value: formatCr(kpis.totalRecovery),
                meta: `${kpis.recoveryPct}% recovery yield`,
                tone: 'text-emerald-600 dark:text-emerald-400',
                Icon: ArrowDownRight,
              },
              {
                label: 'Net Impact',
                value: formatCr(kpis.netImpact),
                meta: 'Recovery minus loss',
                tone: kpis.netImpact >= 0 ? 'text-emerald-600 dark:text-emerald-400' : 'text-slate-900 dark:text-white',
                Icon: ArrowDownRight,
              },
              {
                label: 'Loss %',
                value: `${kpis.lossPct}%`,
                meta: `Sales ${formatCr(kpis.salesValue)}`,
                tone: 'text-amber-600 dark:text-amber-400',
                Icon: ArrowUpRight,
              },
              {
                label: 'Recovery %',
                value: `${kpis.recoveryPct}%`,
                meta: 'SR + Salvage claims',
                tone: 'text-teal-700 dark:text-teal-400',
                Icon: ArrowDownRight,
              },
              {
                label: 'Total Records',
                value: kpis.totalRecords.toLocaleString('en-IN'),
                meta: `Query time · ${kpis.queryTimeMs} ms`,
                tone: 'text-sky-700 dark:text-sky-400',
                Icon: ArrowUpRight,
              },
            ].map((item) => (
              <div
                key={item.label}
                className="flex flex-col justify-between border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900"
              >
                <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400">
                  <span>{item.label}</span>
                  {isFetching && <span className="text-[11px] text-sky-600">Updating</span>}
                </div>
                <div className={`mt-2 font-mono text-2xl font-semibold tracking-tight tabular-nums ${item.tone}`}>
                  {item.value}
                </div>
                <div className="mt-1 truncate text-xs text-slate-500 tabular-nums dark:text-slate-400">
                  {item.meta}
                </div>
              </div>
            ))}
      </section>

      {/* AI Insight Layer & Natural Language Analytics */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 md:flex-row md:items-center md:justify-between dark:border-slate-800">
          <div>
            <h2 className="text-base font-semibold text-slate-900 dark:text-white">Executive AI Insights & Natural Language Query</h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Automated variance detection across active dataset · {aiInsightsOverride?.source === 'gemini' ? 'Gemini synthesized' : 'Statistical scan'}
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <form onSubmit={handleAsk} className="flex items-center gap-2">
              <input
                type="text"
                value={nlQuestion}
                onChange={(e) => setNlQuestion(e.target.value)}
                placeholder="Ask a question about your loaded data..."
                className="h-9 w-72 border border-slate-200 bg-slate-50 px-3 text-xs text-slate-900 outline-none focus:border-sky-600 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
              <button
                type="submit"
                disabled={askMutation.isPending}
                className="flex h-9 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-60"
              >
                <Send className="h-3.5 w-3.5" />
                <span>{askMutation.isPending ? 'Analyzing...' : 'Ask'}</span>
              </button>
            </form>
            <button
              type="button"
              onClick={() => refreshAiMutation.mutate()}
              disabled={refreshAiMutation.isPending}
              className="flex h-9 items-center gap-1.5 whitespace-nowrap border border-slate-200 px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${refreshAiMutation.isPending ? 'animate-spin' : ''}`} />
              <span>Synthesize Insights</span>
            </button>
          </div>
        </div>

        {askMutation.data && (
          <div className="mt-4 flex flex-col justify-between gap-3 border border-sky-200 bg-sky-50/70 p-3.5 text-sm text-slate-800 md:flex-row md:items-center dark:border-sky-900 dark:bg-sky-950/30 dark:text-slate-200">
            <div className="flex items-start gap-2.5">
              <Sparkles className="mt-0.5 h-4 w-4 shrink-0 text-sky-600" />
              <p className="text-xs leading-relaxed">{askMutation.data.answer}</p>
            </div>
            {askMutation.data.suggestedFilters && (
              <button
                type="button"
                onClick={() => updateFilters(askMutation.data!.suggestedFilters!)}
                className="shrink-0 whitespace-nowrap bg-sky-600 px-3 py-1.5 text-xs font-medium text-white hover:bg-sky-700"
              >
                Apply Suggested Filters
              </button>
            )}
          </div>
        )}

        <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-4">
          {insights.map((card) => (
            <article
              key={card.id}
              className="flex flex-col justify-between border border-slate-200 bg-slate-50/60 p-4 dark:border-slate-800 dark:bg-slate-950/60"
            >
              <div>
                <div className="flex items-center justify-between text-xs text-slate-500 dark:text-slate-400">
                  <span>{card.category}</span>
                  <span
                    className={`font-medium ${
                      card.severity === 'high'
                        ? 'text-rose-600 dark:text-rose-400'
                        : card.severity === 'positive'
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : 'text-amber-600 dark:text-amber-400'
                    }`}
                  >
                    {card.metricValue}
                  </span>
                </div>
                <h3 className="mt-2 text-sm font-semibold text-slate-900 dark:text-white">{card.title}</h3>
                <p className="mt-1.5 text-xs leading-relaxed text-slate-600 dark:text-slate-300">{card.summary}</p>
              </div>
              <div className="mt-3 border-t border-slate-200 pt-2 text-[11px] text-slate-500 dark:border-slate-800 dark:text-slate-400">
                {card.deltaText} · {card.recommendedAction}
              </div>
            </article>
          ))}
        </div>
      </section>

      {/* Primary Charts Grid (Bar + Line) */}
      <div className="grid grid-cols-1 gap-6 xl:grid-cols-2">
        <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3 flex items-center justify-between">
            <div>
              <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Regional Loss vs Recovery (Click bar to filter)</h3>
              <p className="text-xs text-slate-500 dark:text-slate-400">City-level aggregation</p>
            </div>
          </div>
          <EChartPanel
            option={barOption}
            height={290}
            onItemClick={(p) => {
              if (p.name) {
                const exists = filters.cities.includes(p.name);
                updateFilters({ cities: exists ? filters.cities.filter((c) => c !== p.name) : [...filters.cities, p.name] });
              }
            }}
          />
        </div>

        <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3">
            <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Period Loss Velocity & Loss % Trend</h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">Dual-axis temporal tracking</p>
          </div>
          <EChartPanel option={lineOption} height={290} />
        </div>
      </div>

      {/* Secondary Charts Grid (Pie + Waterfall) */}
      <div className="grid grid-cols-1 gap-6 xl:grid-cols-2">
        <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3">
            <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Vertical Loss Distribution</h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">Proportional exposure share by category</p>
          </div>
          <EChartPanel
            option={pieOption}
            height={300}
            onItemClick={(p) => {
              if (p.name) {
                const exists = filters.verticals.includes(p.name);
                updateFilters({
                  verticals: exists ? filters.verticals.filter((v) => v !== p.name) : [...filters.verticals, p.name],
                });
              }
            }}
          />
        </div>

        <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3">
            <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Loss-to-Net Exposure Waterfall</h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">Gross Loss + Disposal − SR Claims − Salvage = Net Exposure</p>
          </div>
          <EChartPanel option={waterfallOption} height={300} />
        </div>
      </div>

      {/* Analytical Depth Charts (Heat Map + Treemap) */}
      <div className="grid grid-cols-1 gap-6 xl:grid-cols-2">
        <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3">
            <h3 className="text-sm font-semibold text-slate-900 dark:text-white">City × Vertical Loss Heat Map</h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">Concentration across regions and categories</p>
          </div>
          <EChartPanel option={heatmapOption} height={320} />
        </div>

        <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3">
            <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Vertical → Brand Exposure Treemap</h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">Click any block to zoom</p>
          </div>
          <EChartPanel option={treemapOption} height={320} />
        </div>
      </div>

      {/* Full-Width Sankey Flow */}
      <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="mb-3">
          <h3 className="text-sm font-semibold text-slate-900 dark:text-white">End-to-End Loss & Recovery Sankey Flow</h3>
          <p className="text-xs text-slate-500 dark:text-slate-400">Vertical → Root Cause → Recovery Channel</p>
        </div>
        <EChartPanel option={sankeyOption} height={340} />
      </div>
    </div>
  );
}
