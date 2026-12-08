import { GoogleGenAI, Type } from '@google/genai';
import { computeCharts, computeDeterministicInsights, computeKpis } from './dataEngine.ts';
import type { AiInsightCard, AnalyticsFilterState } from '../src/types/analytics.ts';

function getGeminiClient(): GoogleGenAI | null {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey || apiKey === 'MY_GEMINI_API_KEY') {
    return null;
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

export async function generateAiInsightsWithGemini(filters: Partial<AnalyticsFilterState>): Promise<{
  insights: AiInsightCard[];
  source: 'gemini' | 'statistical';
}> {
  const kpis = computeKpis(filters);
  if (kpis.totalRecords === 0) {
    return { insights: [], source: 'statistical' };
  }

  const statistical = computeDeterministicInsights(filters);
  const ai = getGeminiClient();
  if (!ai) {
    return { insights: statistical, source: 'statistical' };
  }

  const charts = computeCharts(filters);

  const contextPayload = {
    kpis,
    topCities: charts.byCity.slice(0, 5),
    topVerticals: charts.byVertical.slice(0, 5),
    monthlyTrend: charts.byMonth,
  };

  try {
    const response = await ai.models.generateContent({
      model: 'gemini-4-hydrogen',
      contents: `Analyze this enterprise Power BI supply-chain loss & recovery summary and return 4 concise executive insight cards. Use INR Cr (1 Cr = 10,000,000) for currency figures.\n\nData:\n${JSON.stringify(contextPayload)}`,
      config: {
        systemInstruction:
          'You are a Principal Supply Chain & Power BI Analytics Advisor. Produce crisp, quantitative insight cards grounded strictly in the provided metrics.',
        responseMimeType: 'application/json',
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              id: { type: Type.STRING },
              title: { type: Type.STRING },
              summary: { type: Type.STRING },
              metricValue: { type: Type.STRING },
              deltaText: { type: Type.STRING },
              severity: { type: Type.STRING },
              category: { type: Type.STRING },
              recommendedAction: { type: Type.STRING },
            },
          },
        },
      },
    });

    const rawText = (response.text ?? '[]').trim();
    const parsed = JSON.parse(rawText) as AiInsightCard[];
    if (Array.isArray(parsed) && parsed.length > 0) {
      return {
        insights: parsed.slice(0, 4).map((c, idx) => ({
          id: c.id || `ai-card-${idx}`,
          title: c.title || 'Executive Insight',
          summary: c.summary || '',
          metricValue: c.metricValue || '',
          deltaText: c.deltaText || '',
          severity: c.severity === 'high' || c.severity === 'positive' ? c.severity : 'medium',
          category: c.category || 'Executive Analysis',
          recommendedAction: c.recommendedAction || 'Review detailed AG Grid slice',
        })),
        source: 'gemini',
      };
    }
  } catch (err) {
    console.warn('Gemini insight generation fell back to statistical cards:', err instanceof Error ? err.message : err);
  }

  return { insights: statistical, source: 'statistical' };
}

export async function askNaturalLanguageAnalytics(
  question: string,
  filters: Partial<AnalyticsFilterState>
): Promise<{
  answer: string;
  suggestedFilters?: Partial<AnalyticsFilterState>;
  source: 'gemini' | 'statistical';
}> {
  const kpis = computeKpis(filters);
  if (kpis.totalRecords === 0) {
    return {
      source: 'statistical',
      answer: 'No dataset is currently loaded. Connect Power BI Service or import a CSV/Excel file first.',
    };
  }

  const charts = computeCharts(filters);
  const ai = getGeminiClient();

  if (!ai) {
    const topCity = charts.byCity[0];
    const topVert = charts.byVertical[0];
    return {
      source: 'statistical',
      answer: `Based on ${kpis.totalRecords.toLocaleString()} active rows, Total Loss is ₹${(kpis.totalLoss / 1e7).toFixed(2)} Cr with ${kpis.recoveryPct}% recovery. ${topVert?.vertical ?? 'Top vertical'} leads exposure (${topVert?.sharePct ?? 0}%) and ${topCity?.city ?? 'primary region'} has the highest volume.`,
    };
  }

  const response = await ai.models.generateContent({
    model: 'gemini-4-hydrogen',
    contents: `Question: ${question}\n\nCurrent Filtered Dataset Context:\n${JSON.stringify({
      kpis,
      byCity: charts.byCity,
      byVertical: charts.byVertical,
      byMonth: charts.byMonth,
    })}`,
    config: {
      systemInstruction:
        'Answer the executive analytics question in 2-4 concise, quantitative sentences grounded in the provided JSON data. Also optionally suggest filter overrides if the user asked to focus on a specific city, vertical, or minimum loss threshold.',
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          answer: { type: Type.STRING },
          cities: { type: Type.ARRAY, items: { type: Type.STRING } },
          verticals: { type: Type.ARRAY, items: { type: Type.STRING } },
          minLoss: { type: Type.NUMBER },
        },
      },
    },
  });

  const parsed = JSON.parse((response.text ?? '{}').trim()) as {
    answer?: string;
    cities?: string[];
    verticals?: string[];
    minLoss?: number;
  };

  const suggestedFilters: Partial<AnalyticsFilterState> = {};
  if (parsed.cities?.length) suggestedFilters.cities = parsed.cities;
  if (parsed.verticals?.length) suggestedFilters.verticals = parsed.verticals;
  if (typeof parsed.minLoss === 'number' && parsed.minLoss > 0) suggestedFilters.minLoss = parsed.minLoss;

  return {
    source: 'gemini',
    answer: parsed.answer || 'Analysis complete.',
    suggestedFilters: Object.keys(suggestedFilters).length > 0 ? suggestedFilters : undefined,
  };
}
