import { useState } from 'react';
import { useQuery } from '@tanstack/react-query';
import { Filter, Plus, RotateCcw, Search, X } from 'lucide-react';
import { fetchSemanticModels } from '../lib/apiClient';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import type { CascadingOptions, FilterCondition, FilterOperator } from '../types/analytics';

interface FilterBarProps {
  cascading?: CascadingOptions;
  availableFields?: string[];
  rightActions?: React.ReactNode;
}

const DEFAULT_RULE_FIELDS = ['City', 'Vertical', 'Brand', 'Month', 'Loss Value', 'Sales Value', 'Recovery Value', 'Units'];
const RULE_OPERATORS: Array<{ value: FilterOperator; label: string }> = [
  { value: 'eq', label: '=' },
  { value: 'gt', label: '>' },
  { value: 'lt', label: '<' },
  { value: 'in', label: 'IN' },
  { value: 'between', label: 'BETWEEN' },
  { value: 'contains', label: 'CONTAINS' },
];

export function FilterBar({ cascading, availableFields, rightActions }: FilterBarProps) {
  const user = useAnalyticsStore((s) => s.user);
  const filters = useAnalyticsStore((s) => s.filters);
  const updateFilters = useAnalyticsStore((s) => s.updateFilters);
  const resetFilters = useAnalyticsStore((s) => s.resetFilters);

  const { data: modelsData } = useQuery({
    queryKey: ['semantic-models', user?.id],
    queryFn: fetchSemanticModels,
    enabled: Boolean(user),
  });
  const loadedModels = (modelsData?.models || []).filter((m) => m.hasAccess);

  const [showRuleBuilder, setShowRuleBuilder] = useState(false);
  const ruleFields = availableFields?.length ? availableFields : DEFAULT_RULE_FIELDS;
  const [ruleField, setRuleField] = useState(ruleFields[0] || 'City');
  const [ruleOp, setRuleOp] = useState<FilterOperator>('eq');
  const [ruleVal, setRuleVal] = useState('');
  const [ruleValTo, setRuleValTo] = useState('');

  const cities = cascading?.cities ?? [];
  const verticals = cascading?.verticals ?? [];

  const toggleMulti = (key: 'cities' | 'verticals', val: string) => {
    const current = filters[key];
    const next = current.includes(val) ? current.filter((v) => v !== val) : [...current, val];
    updateFilters({ [key]: next });
  };

  const toggleModelFilter = (modelId: string) => {
    const current = filters.modelIds || [];
    const next = current.includes(modelId) ? current.filter((id) => id !== modelId) : [...current, modelId];
    updateFilters({ modelIds: next });
  };

  const addCustomRule = () => {
    if (!ruleVal.trim()) return;
    const rule: FilterCondition = {
      id: `rule-${Date.now()}`,
      field: ruleField,
      operator: ruleOp,
      value: ruleVal.trim(),
      valueTo: ruleOp === 'between' ? ruleValTo.trim() : undefined,
    };
    updateFilters({ customRules: [...filters.customRules, rule] });
    setRuleVal('');
    setRuleValTo('');
  };

  const removeCustomRule = (id: string) => {
    updateFilters({ customRules: filters.customRules.filter((r) => r.id !== id) });
  };

  const hasActiveFilters =
    (filters.modelIds?.length ?? 0) > 0 ||
    filters.cities.length > 0 ||
    filters.verticals.length > 0 ||
    filters.months.length > 0 ||
    filters.minLoss !== null ||
    filters.searchFsn.trim().length > 0 ||
    filters.customRules.length > 0 ||
    filters.dateFrom !== '2026-01-01' ||
    filters.dateTo !== '2026-12-31';

  return (
    <section className="border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="pointer-events-none absolute left-2.5 top-2.5 h-4 w-4 text-slate-400" />
            <input
              type="text"
              value={filters.searchFsn}
              onChange={(e) => updateFilters({ searchFsn: e.target.value })}
              placeholder="Search rows..."
              className="h-9 w-56 border border-slate-200 bg-slate-50 pl-8 pr-3 text-sm text-slate-900 outline-none focus:border-sky-600 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            />
          </div>

          <div className="flex items-center gap-1.5 text-xs text-slate-500 dark:text-slate-400">
            <span>Date</span>
            <input
              type="date"
              value={filters.dateFrom}
              onChange={(e) => updateFilters({ dateFrom: e.target.value })}
              className="h-9 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            />
            <span>to</span>
            <input
              type="date"
              value={filters.dateTo}
              onChange={(e) => updateFilters({ dateTo: e.target.value })}
              className="h-9 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            />
          </div>

          <button
            type="button"
            onClick={() => updateFilters({ minLoss: filters.minLoss === 100000 ? null : 100000 })}
            className={`h-9 whitespace-nowrap border px-3 text-xs font-medium transition-colors ${
              filters.minLoss === 100000
                ? 'border-sky-600 bg-sky-600 text-white'
                : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
            }`}
          >
            Loss &gt; 100,000
          </button>

          <button
            type="button"
            onClick={() => setShowRuleBuilder((v) => !v)}
            className="flex h-9 items-center gap-1.5 whitespace-nowrap border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800"
          >
            <Filter className="h-3.5 w-3.5" />
            <span>Custom Rule</span>
          </button>
        </div>

        <div className="flex items-center gap-2">
          {hasActiveFilters && (
            <button
              type="button"
              onClick={resetFilters}
              className="flex h-9 items-center gap-1 whitespace-nowrap border border-slate-200 px-3 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              <span>Reset Filters</span>
            </button>
          )}
          {rightActions}
        </div>
      </div>

      {loadedModels.length > 1 && (
        <div className="mt-3 flex flex-wrap items-center gap-1.5 border-t border-slate-100 pt-3 dark:border-slate-800">
          <span className="mr-1 text-xs font-medium text-slate-500 dark:text-slate-400">Sheets / Models</span>
          <button
            type="button"
            onClick={() => updateFilters({ modelIds: [] })}
            className={`whitespace-nowrap border px-2.5 py-1 text-xs font-medium transition-colors ${
              (filters.modelIds?.length ?? 0) === 0
                ? 'border-emerald-600 bg-emerald-600 text-white'
                : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300'
            }`}
          >
            All ({loadedModels.length})
          </button>
          {loadedModels.map((m) => {
            const active = (filters.modelIds || []).includes(m.id);
            return (
              <button
                key={m.id}
                type="button"
                onClick={() => toggleModelFilter(m.id)}
                className={`whitespace-nowrap border px-2.5 py-1 text-xs font-medium transition-colors ${
                  active
                    ? 'border-sky-600 bg-sky-600 text-white'
                    : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300'
                }`}
              >
                {m.name} ({m.estimatedRows.toLocaleString('en-IN')})
              </button>
            );
          })}
        </div>
      )}

      {(cities.length > 0 || verticals.length > 0) && (
        <div className="mt-3 flex flex-col gap-2.5 border-t border-slate-100 pt-3 lg:flex-row lg:items-center lg:justify-between dark:border-slate-800">
          {cities.length > 0 && (
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="mr-1 text-xs font-medium text-slate-500 dark:text-slate-400">Cities</span>
              {cities.map((city) => {
                const active = filters.cities.includes(city);
                return (
                  <button
                    key={city}
                    type="button"
                    onClick={() => toggleMulti('cities', city)}
                    className={`whitespace-nowrap border px-2.5 py-1 text-xs font-medium transition-colors ${
                      active
                        ? 'border-sky-600 bg-sky-600 text-white'
                        : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300 dark:hover:border-slate-600'
                    }`}
                  >
                    {city}
                  </button>
                );
              })}
            </div>
          )}

          {verticals.length > 0 && (
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="mr-1 text-xs font-medium text-slate-500 dark:text-slate-400">Verticals</span>
              {verticals.map((vert) => {
                const active = filters.verticals.includes(vert);
                return (
                  <button
                    key={vert}
                    type="button"
                    onClick={() => toggleMulti('verticals', vert)}
                    className={`whitespace-nowrap border px-2.5 py-1 text-xs font-medium transition-colors ${
                      active
                        ? 'border-teal-700 bg-teal-700 text-white'
                        : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300 dark:hover:border-slate-600'
                    }`}
                  >
                    {vert}
                  </button>
                );
              })}
            </div>
          )}
        </div>
      )}

      {showRuleBuilder && (
        <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-slate-100 pt-3 dark:border-slate-800">
          <select
            value={ruleField}
            onChange={(e) => setRuleField(e.target.value)}
            className="h-9 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
          >
            {ruleFields.map((f) => (
              <option key={f} value={f}>{f}</option>
            ))}
          </select>
          <select
            value={ruleOp}
            onChange={(e) => setRuleOp(e.target.value as FilterOperator)}
            className="h-9 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
          >
            {RULE_OPERATORS.map((op) => (
              <option key={op.value} value={op.value}>{op.label}</option>
            ))}
          </select>
          <input
            type="text"
            value={ruleVal}
            onChange={(e) => setRuleVal(e.target.value)}
            placeholder="Value..."
            className="h-9 w-44 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
          />
          {ruleOp === 'between' && (
            <input
              type="text"
              value={ruleValTo}
              onChange={(e) => setRuleValTo(e.target.value)}
              placeholder="Max value"
              className="h-9 w-32 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            />
          )}
          <button
            type="button"
            onClick={addCustomRule}
            className="flex h-9 items-center gap-1 bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700"
          >
            <Plus className="h-3.5 w-3.5" />
            <span>Apply Rule</span>
          </button>
        </div>
      )}

      {filters.customRules.length > 0 && (
        <div className="mt-2.5 flex flex-wrap items-center gap-3 border-t border-slate-100 pt-2.5 text-xs text-slate-600 dark:border-slate-800 dark:text-slate-300">
          <span className="font-medium text-slate-500">Active Rules:</span>
          {filters.customRules.map((rule) => (
            <span key={rule.id} className="inline-flex items-center gap-1.5 border border-slate-200 bg-slate-50 px-2 py-0.5 font-mono dark:border-slate-700 dark:bg-slate-950">
              <span>{rule.field} {rule.operator.toUpperCase()} {rule.value}{rule.valueTo ? `..${rule.valueTo}` : ''}</span>
              <button type="button" onClick={() => removeCustomRule(rule.id)} className="text-slate-400 hover:text-rose-600">
                <X className="h-3 w-3" />
              </button>
            </span>
          ))}
        </div>
      )}
    </section>
  );
}
