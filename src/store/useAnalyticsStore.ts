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
  powerBiModalOpen: boolean;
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
  setPowerBiModalOpen: (open: boolean) => void;
  setUser: (user: AuthUser | null) => void;
  updateFilters: (patch: Partial<AnalyticsFilterState>) => void;
  resetFilters: () => void;
  setSelectedModels: (models: string[]) => void;
  setSelectedColumns: (cols: SelectedColumnSpec[]) => void;
  setJoins: (joins: DatasetJoinSpec[]) => void;
  setFormulas: (formulas: CalculatedField[]) => void;
  setActiveViewId: (viewId: string) => void;
  setDuckdbStatus: (status: Partial<AnalyticsState['duckdbStatus']>) => void;
  clearWorkspaceState: () => void;
}

export const DEFAULT_FILTERS: AnalyticsFilterState = {
  cities: [],
  verticals: [],
  months: [],
  dateFrom: '2026-01-01',
  dateTo: '2026-12-31',
  minLoss: null,
  searchFsn: '',
  scaleMultiplier: 1,
  customRules: [],
};

export const useAnalyticsStore = create<AnalyticsState>((set) => ({
  theme: 'light',
  activeSection: 'dashboard',
  powerBiModalOpen: false,
  user: null,
  filters: DEFAULT_FILTERS,
  selectedModels: [],
  selectedColumns: [],
  joins: [],
  formulas: [],
  activeViewId: '',
  duckdbStatus: {
    ready: false,
    mode: 'idle',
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
  setPowerBiModalOpen: (powerBiModalOpen) => set({ powerBiModalOpen }),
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
  clearWorkspaceState: () =>
    set({
      filters: DEFAULT_FILTERS,
      selectedModels: [],
      selectedColumns: [],
      joins: [],
      formulas: [],
      activeViewId: '',
      duckdbStatus: {
        ready: false,
        mode: 'idle',
        rowsLoaded: 0,
        loadTimeMs: 0,
      },
    }),
}));
