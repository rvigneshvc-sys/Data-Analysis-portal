import { create } from 'zustand';
import type {
  AnalyticsFilterState,
  AuthUser,
  CalculatedField,
  DatasetJoinSpec,
  SelectedColumnSpec,
} from '../types/analytics';

export type PortalSection = 'dashboard' | 'models' | 'grid' | 'pivot' | 'governance';

interface AnalyticsState {
  theme: 'light' | 'dark';
  activeSection: PortalSection;
  user: AuthUser | null;
  filters: AnalyticsFilterState;
  selectedModels: string[];
  selectedColumns: SelectedColumnSpec[];
  joins: DatasetJoinSpec[];
  formulas: CalculatedField[];
  activeViewId: string;
  duckdbStatus: {
    ready: boolean;
    mode: string;
    rowsLoaded: number;
    loadTimeMs: number;
  };
  setTheme: (theme: 'light' | 'dark') => void;
  toggleTheme: () => void;
  setActiveSection: (section: PortalSection) => void;
  setUser: (user: AuthUser | null) => void;
  updateFilters: (patch: Partial<AnalyticsFilterState>) => void;
  resetFilters: () => void;
  setSelectedModels: (models: string[]) => void;
  setSelectedColumns: (cols: SelectedColumnSpec[]) => void;
  setJoins: (joins: DatasetJoinSpec[]) => void;
  setFormulas: (formulas: CalculatedField[]) => void;
  setActiveViewId: (viewId: string) => void;
  setDuckdbStatus: (status: Partial<AnalyticsState['duckdbStatus']>) => void;
}

export const DEFAULT_FILTERS: AnalyticsFilterState = {
  cities: [],
  verticals: [],
  months: [],
  dateFrom: '2026-01-01',
  dateTo: '2026-12-31',
  minLoss: null,
  searchFsn: '',
  scaleMultiplier: 1, // 1 = 5M partition scale, 10 = 50M partition scale
  customRules: [],
};

export const DEFAULT_COLUMNS: SelectedColumnSpec[] = [
  { id: 'col-1', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'FSN', alias: 'FSN', dataType: 'string' },
  { id: 'col-2', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'City', alias: 'City', dataType: 'string' },
  { id: 'col-3', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'Vertical', alias: 'Vertical', dataType: 'string' },
  { id: 'col-4', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'Brand', alias: 'Brand', dataType: 'string' },
  { id: 'col-5', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'Month', alias: 'Month', dataType: 'string' },
  { id: 'col-6', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'Loss Value', alias: 'Loss Value', dataType: 'number', format: 'currency' },
  { id: 'col-7', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'Sales Value', alias: 'Sales Value', dataType: 'number', format: 'currency' },
  { id: 'col-8', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'NLC', alias: 'NLC', dataType: 'number', format: 'currency' },
  { id: 'col-9', modelId: 'loss-summary-model', tableName: 'Loss Summary', columnName: 'Units', alias: 'Units', dataType: 'number', format: 'number' },
  { id: 'col-10', modelId: 'sr-model', tableName: 'SR', columnName: 'SR Value', alias: 'SR Value', dataType: 'number', format: 'currency' },
  { id: 'col-11', modelId: 'disposal-model', tableName: 'Disposal', columnName: 'Salvage', alias: 'Salvage', dataType: 'number', format: 'currency' },
  { id: 'col-12', modelId: 'recovery-model', tableName: 'Recovery', columnName: 'Recovery Value', alias: 'Recovery Value', dataType: 'number', format: 'currency' },
];

export const DEFAULT_JOINS: DatasetJoinSpec[] = [
  {
    id: 'join-1',
    leftModelId: 'loss-summary-model',
    leftTable: 'Loss Summary',
    leftKey: 'FSN',
    rightModelId: 'recovery-model',
    rightTable: 'Recovery',
    rightKey: 'FSN',
    joinType: 'LEFT',
  },
  {
    id: 'join-2',
    leftModelId: 'loss-summary-model',
    leftTable: 'Loss Summary',
    leftKey: 'FSN',
    rightModelId: 'sr-model',
    rightTable: 'SR',
    rightKey: 'FSN',
    joinType: 'LEFT',
  },
  {
    id: 'join-3',
    leftModelId: 'loss-summary-model',
    leftTable: 'Loss Summary',
    leftKey: 'FSN',
    rightModelId: 'disposal-model',
    rightTable: 'Disposal',
    rightKey: 'FSN',
    joinType: 'LEFT',
  },
];

export const DEFAULT_FORMULAS: CalculatedField[] = [
  {
    id: 'f-loss-pct',
    name: 'Loss %',
    expression: '[Loss Value]/[Sales Value]',
    format: 'percent',
    dependencies: ['Loss Value', 'Sales Value'],
    valid: true,
  },
  {
    id: 'f-net-recovery',
    name: 'Net Recovery',
    expression: '[SR Value]+[Salvage]-[Loss Value]',
    format: 'currency',
    dependencies: ['SR Value', 'Salvage', 'Loss Value'],
    valid: true,
  },
  {
    id: 'f-impact',
    name: 'Impact',
    expression: '[NLC]*[Units]',
    format: 'currency',
    dependencies: ['NLC', 'Units'],
    valid: true,
  },
];

export const useAnalyticsStore = create<AnalyticsState>((set) => ({
  theme: 'light',
  activeSection: 'dashboard',
  user: null,
  filters: DEFAULT_FILTERS,
  selectedModels: ['loss-summary-model', 'recovery-model', 'sr-model', 'disposal-model'],
  selectedColumns: DEFAULT_COLUMNS,
  joins: DEFAULT_JOINS,
  formulas: DEFAULT_FORMULAS,
  activeViewId: 'view-exec-loss-recovery',
  duckdbStatus: {
    ready: false,
    mode: 'initializing',
    rowsLoaded: 0,
    loadTimeMs: 0,
  },
  setTheme: (theme) => {
    if (typeof document !== 'undefined') {
      document.documentElement.classList.toggle('dark', theme === 'dark');
    }
    set({ theme });
  },
  toggleTheme: () =>
    set((state) => {
      const next = state.theme === 'light' ? 'dark' : 'light';
      if (typeof document !== 'undefined') {
        document.documentElement.classList.toggle('dark', next === 'dark');
      }
      return { theme: next };
    }),
  setActiveSection: (activeSection) => set({ activeSection }),
  setUser: (user) => set({ user }),
  updateFilters: (patch) =>
    set((state) => ({
      filters: { ...state.filters, ...patch },
    })),
  resetFilters: () => set({ filters: DEFAULT_FILTERS }),
  setSelectedModels: (selectedModels) => set({ selectedModels }),
  setSelectedColumns: (selectedColumns) => set({ selectedColumns }),
  setJoins: (joins) => set({ joins }),
  setFormulas: (formulas) => set({ formulas }),
  setActiveViewId: (activeViewId) => set({ activeViewId }),
  setDuckdbStatus: (patch) =>
    set((state) => ({
      duckdbStatus: { ...state.duckdbStatus, ...patch },
    })),
}));
