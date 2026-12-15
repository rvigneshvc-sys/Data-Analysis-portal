import { create } from 'zustand';
import type {
  AnalyticsFilterState,
  AuthUser,
  CalculatedField,
  ConditionalFormatRule,
  DatasetJoinSpec,
  LiveXlsxConnection,
  SelectedColumnSpec,
  WorkspaceSyncState,
} from '../types/analytics';

export type PortalSection = 'models' | 'grid' | 'governance';

export interface WorkspaceMetaState {
  revision: number;
  updatedAt: string;
  updatedBy: string;
  storageMode: 'cloud-kv' | 'server-file' | 'memory-only';
  supportsSse?: boolean;
}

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
  formattingRules: ConditionalFormatRule[];
  liveConnections: LiveXlsxConnection[];
  activeViewId: string;
  workspaceMeta: WorkspaceMetaState;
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
  setFormattingRules: (rules: ConditionalFormatRule[]) => void;
  setLiveConnections: (conns: LiveXlsxConnection[]) => void;
  setActiveViewId: (viewId: string) => void;
  setWorkspaceMeta: (meta: Partial<WorkspaceMetaState>) => void;
  applyRemoteWorkspace: (state: WorkspaceSyncState) => void;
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
  modelIds: [],
};

function getInitialTheme(): 'light' | 'dark' {
  if (typeof window === 'undefined') return 'light';
  try {
    const saved = window.localStorage.getItem('enterprise-analytics-theme');
    if (saved === 'dark' || saved === 'light') {
      document.documentElement.classList.toggle('dark', saved === 'dark');
      return saved;
    }
  } catch {
    // ignore storage errors
  }
  return 'light';
}

export const useAnalyticsStore = create<AnalyticsState>((set) => ({
  theme: getInitialTheme(),
  activeSection: 'models',
  powerBiModalOpen: false,
  user: null,
  filters: DEFAULT_FILTERS,
  selectedModels: [],
  selectedColumns: [],
  joins: [],
  formulas: [],
  formattingRules: [],
  liveConnections: [],
  activeViewId: '',
  workspaceMeta: {
    revision: 0,
    updatedAt: '',
    updatedBy: 'system',
    storageMode: 'server-file',
  },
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
    try {
      window.localStorage.setItem('enterprise-analytics-theme', theme);
    } catch {
      // ignore
    }
    set({ theme });
  },
  toggleTheme: () =>
    set((state) => {
      const next = state.theme === 'light' ? 'dark' : 'light';
      if (typeof document !== 'undefined') {
        document.documentElement.classList.toggle('dark', next === 'dark');
      }
      try {
        window.localStorage.setItem('enterprise-analytics-theme', next);
      } catch {
        // ignore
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
  setFormattingRules: (formattingRules) => set({ formattingRules }),
  setLiveConnections: (liveConnections) => set({ liveConnections }),
  setActiveViewId: (activeViewId) => set({ activeViewId }),
  setWorkspaceMeta: (patch) =>
    set((state) => ({
      workspaceMeta: { ...state.workspaceMeta, ...patch },
    })),
  applyRemoteWorkspace: (remote) =>
    set((state) => {
      const prevById = new Map(state.liveConnections.map((c) => [c.id, c]));
      const mergedConns = (remote.config?.liveConnections || []).map((rc) => {
        const local = prevById.get(rc.id);
        if (rc.sourceType === 'local-file' && local?.status === 'watching') {
          return { ...rc, status: local.status };
        }
        return rc;
      });
      return {
        selectedModels: remote.config?.selectedModels || [],
        selectedColumns: remote.config?.selectedColumns || [],
        joins: remote.config?.joins || [],
        formulas: remote.config?.formulas || [],
        formattingRules: remote.config?.formattingRules || [],
        liveConnections: mergedConns,
        workspaceMeta: {
          revision: remote.revision,
          updatedAt: remote.updatedAt,
          updatedBy: remote.updatedBy,
          storageMode: remote.storageMode,
          supportsSse: remote.supportsSse ?? state.workspaceMeta.supportsSse,
        },
      };
    }),
  setDuckdbStatus: (patch) =>
    set((state) => ({
      duckdbStatus: { ...state.duckdbStatus, ...patch },
    })),
  clearWorkspaceState: () =>
    set((state) => ({
      filters: DEFAULT_FILTERS,
      selectedModels: [],
      selectedColumns: [],
      joins: [],
      formulas: [],
      formattingRules: [],
      liveConnections: [],
      activeViewId: '',
      workspaceMeta: {
        ...state.workspaceMeta,
        revision: state.workspaceMeta.revision + 1,
      },
      duckdbStatus: {
        ready: false,
        mode: 'idle',
        rowsLoaded: 0,
        loadTimeMs: 0,
      },
    })),
}));
