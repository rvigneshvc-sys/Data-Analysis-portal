import { useEffect, useRef } from 'react';
import * as echarts from 'echarts';
import { useAnalyticsStore } from '../store/useAnalyticsStore';

interface EChartPanelProps {
  option: echarts.EChartsCoreOption;
  height?: number;
  onItemClick?: (params: { name?: string; seriesName?: string; value?: unknown }) => void;
}

export function EChartPanel({ option, height = 300, onItemClick }: EChartPanelProps) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const chartRef = useRef<echarts.ECharts | null>(null);
  const theme = useAnalyticsStore((s) => s.theme);

  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;

    if (chartRef.current) {
      chartRef.current.dispose();
    }

    const instance = echarts.init(el, theme === 'dark' ? 'dark' : undefined, {
      renderer: 'canvas',
    });
    chartRef.current = instance;

    const ro = new ResizeObserver(() => {
      instance.resize();
    });
    ro.observe(el);

    return () => {
      ro.disconnect();
      instance.dispose();
      chartRef.current = null;
    };
  }, [theme]);

  useEffect(() => {
    const chart = chartRef.current;
    if (!chart) return;
    chart.setOption(
      {
        backgroundColor: 'transparent',
        textStyle: {
          fontFamily: '"DM Sans", sans-serif',
        },
        ...option,
      },
      true
    );
  }, [option, theme]);

  useEffect(() => {
    const chart = chartRef.current;
    if (!chart || !onItemClick) return;
    const handler = (params: unknown) => {
      const p = params as { name?: string; seriesName?: string; value?: unknown };
      onItemClick(p);
    };
    chart.on('click', handler);
    return () => {
      chart.off('click', handler);
    };
  }, [onItemClick]);

  return <div ref={containerRef} style={{ height: `${height}px`, width: '100%' }} />;
}
