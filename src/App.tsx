import { useCallback, useEffect, useState } from 'react';
import { QueryClient, QueryClientProvider } from '@tanstack/react-query';
import {
  Database,
  Grid3X3,
  Menu,
  Moon,
  RefreshCw,
  Shield,
  Sun,
  X,
} from 'lucide-react';
import { ClearDataButton } from './components/ClearDataButton';
import { FormulaAndGridWorkbench } from './components/FormulaAndGridWorkbench';
import { GovernanceAndMailer } from './components/GovernanceAndMailer';
import { PowerBiGetDataModal } from './components/PowerBiGetDataModal';
import { SemanticModelBuilder } from './components/SemanticModelBuilder';
import {
  clearWorkspaceBackupNow,
  fetchWorkspaceRevision,
  fetchWorkspaceState,
  loginSession,
  openWorkspaceEventSource,
  restoreWorkspaceBackupToServer,
  scheduleWorkspaceBackup,
} from './lib/apiClient';
import { hydrateSavedLocalHandles, pollDueLiveConnections } from './lib/liveXlsxManager';
import { useAnalyticsStore, type PortalSection } from './store/useAnalyticsStore';

const queryClient = new QueryClient({
  defaultOptions: {
    queries: {
      staleTime: 15_000,
      refetchOnWindowFocus: false,
    },
  },
});

const NAV_ITEMS: Array<{
  id: PortalSection;
  label: string;
  breadcrumb: string;
  Icon: typeof Database;
}> = [
  { id: 'models', label: 'Semantic Models', breadcrumb: 'Power BI Models & Data', Icon: Database },
  { id: 'grid', label: 'Formula & Grid', breadcrumb: 'Formula Studio & AG Grid', Icon: Grid3X3 },
  { id: 'governance', label: 'Security & Mailer', breadcrumb: 'RBAC, Audit & Auto-Mailer', Icon: Shield },
];

function PortalShell() {
  const theme = useAnalyticsStore((s) => s.theme);
  const toggleTheme = useAnalyticsStore((s) => s.toggleTheme);
  const activeSection = useAnalyticsStore((s) => s.activeSection);
  const setActiveSection = useAnalyticsStore((s) => s.setActiveSection);
  const powerBiModalOpen = useAnalyticsStore((s) => s.powerBiModalOpen);
  const setPowerBiModalOpen = useAnalyticsStore((s) => s.setPowerBiModalOpen);
  const user = useAnalyticsStore((s) => s.user);
  const setUser = useAnalyticsStore((s) => s.setUser);
  const selectedModels = useAnalyticsStore((s) => s.selectedModels);
  const formulas = useAnalyticsStore((s) => s.formulas);
  const liveConnections = useAnalyticsStore((s) => s.liveConnections);
  const workspaceMeta = useAnalyticsStore((s) => s.workspaceMeta);
  const applyRemoteWorkspace = useAnalyticsStore((s) => s.applyRemoteWorkspace);

  const [mobileNavOpen, setMobileNavOpen] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [syncing, setSyncing] = useState(false);
  const inFlightSyncRef = useState<{ promise: Promise<void> | null; lastRunAt: number }>({
    promise: null,
    lastRunAt: 0,
  })[0];

  const syncWorkspaceNow = useCallback(
    async (forceRefresh = false) => {
      if (inFlightSyncRef.promise) {
        return inFlightSyncRef.promise;
      }

      const run = (async () => {
        try {
          setSyncing(true);
          const currentRev = useAnalyticsStore.getState().workspaceMeta.revision;

          if (!forceRefresh) {
            const revMeta = await fetchWorkspaceRevision();
            inFlightSyncRef.lastRunAt = Date.now();

            if (
              revMeta.storageMode !== 'cloud-kv' &&
              revMeta.revision === 0 &&
              revMeta.eventType === 'WORKSPACE_INIT' &&
              currentRev > 0
            ) {
              const restored = await restoreWorkspaceBackupToServer();
              if (restored) {
                applyRemoteWorkspace(restored);
                queryClient.invalidateQueries();
              }
              return;
            }

            if (revMeta.revision === currentRev) {
              useAnalyticsStore.getState().setWorkspaceMeta({
                revision: revMeta.revision,
                updatedAt: revMeta.updatedAt,
                updatedBy: revMeta.updatedBy,
                storageMode: revMeta.storageMode,
                supportsSse: revMeta.supportsSse,
              });
              return;
            }
          }

          const remote = await fetchWorkspaceState();
          inFlightSyncRef.lastRunAt = Date.now();

          if (remote.eventType === 'DATASET_CLEARED') {
            await clearWorkspaceBackupNow();
            if (forceRefresh || remote.revision !== currentRev) {
              applyRemoteWorkspace(remote);
              queryClient.invalidateQueries();
            }
            return;
          }

          if (
            remote.storageMode !== 'cloud-kv' &&
            remote.revision === 0 &&
            remote.eventType === 'WORKSPACE_INIT' &&
            remote.datasetStatus.rowCount === 0
          ) {
            const restored = await restoreWorkspaceBackupToServer();
            if (restored) {
              applyRemoteWorkspace(restored);
              queryClient.invalidateQueries();
              return;
            }
            if (currentRev > 0 && !forceRefresh) {
              return;
            }
          }

          if (forceRefresh || remote.revision !== currentRev) {
            applyRemoteWorkspace(remote);
            queryClient.invalidateQueries();
            if (remote.storageMode !== 'cloud-kv' && remote.datasetStatus.rowCount > 0) {
              scheduleWorkspaceBackup(1000);
            }
          }
        } catch {
          // ignore transient sync errors
        } finally {
          setSyncing(false);
          inFlightSyncRef.promise = null;
        }
      })();

      inFlightSyncRef.promise = run;
      return run;
    },
    [applyRemoteWorkspace, inFlightSyncRef]
  );

  useEffect(() => {
    loginSession('usr-admin-01')
      .then(async (res) => {
        if (res.workspaceState) {
          if (res.workspaceState.eventType === 'DATASET_CLEARED') {
            await clearWorkspaceBackupNow();
            applyRemoteWorkspace(res.workspaceState);
          } else if (
            res.workspaceState.storageMode !== 'cloud-kv' &&
            res.workspaceState.revision === 0 &&
            res.workspaceState.eventType === 'WORKSPACE_INIT' &&
            res.workspaceState.datasetStatus.rowCount === 0
          ) {
            const restored = await restoreWorkspaceBackupToServer();
            applyRemoteWorkspace(restored || res.workspaceState);
            if (restored) {
              queryClient.invalidateQueries();
            }
          } else {
            applyRemoteWorkspace(res.workspaceState);
            if (
              res.workspaceState.storageMode !== 'cloud-kv' &&
              res.workspaceState.datasetStatus.rowCount > 0
            ) {
              scheduleWorkspaceBackup(800);
            }
          }
          inFlightSyncRef.lastRunAt = Date.now();
          setUser(res.user);
        } else {
          await syncWorkspaceNow(true);
          setUser(res.user);
        }
        await hydrateSavedLocalHandles();
      })
      .catch((err) => setAuthError(err instanceof Error ? err.message : 'Session initialization failed'));
  }, [setUser, applyRemoteWorkspace, syncWorkspaceNow, inFlightSyncRef]);

  // Background watcher for active local .xlsx files & Cloud XLSX URLs across all workspace tabs
  useEffect(() => {
    if (!user || user.role === 'Viewer') return;
    const activeCount = liveConnections.filter((c) => c.enabled).length;
    if (activeCount === 0) return;

    const timer = setInterval(() => {
      pollDueLiveConnections(() => {
        queryClient.invalidateQueries();
      });
    }, 2000);

    return () => clearInterval(timer);
  }, [user?.id, user?.role, liveConnections]);

  // Real-time SSE broadcast (Node/Docker) + lightweight revision polling (Vercel serverless)
  useEffect(() => {
    if (!user) return;

    const supportsSse = useAnalyticsStore.getState().workspaceMeta.supportsSse !== false;
    const closeSse = supportsSse
      ? openWorkspaceEventSource((evt) => {
          const currentRev = useAnalyticsStore.getState().workspaceMeta.revision;
          if (evt.revision > currentRev) {
            syncWorkspaceNow(true);
          }
        })
      : () => {};

    const onVisibilityOrFocus = () => {
      if (document.visibilityState === 'visible' && Date.now() - inFlightSyncRef.lastRunAt > 3000) {
        syncWorkspaceNow(false);
      }
    };

    window.addEventListener('focus', onVisibilityOrFocus);
    document.addEventListener('visibilitychange', onVisibilityOrFocus);

    const interval = setInterval(() => {
      if (document.visibilityState === 'visible' && Date.now() - inFlightSyncRef.lastRunAt > 3000) {
        syncWorkspaceNow(false);
      }
    }, 10_000);

    return () => {
      closeSse();
      window.removeEventListener('focus', onVisibilityOrFocus);
      document.removeEventListener('visibilitychange', onVisibilityOrFocus);
      clearInterval(interval);
    };
  }, [user?.id, workspaceMeta.supportsSse, syncWorkspaceNow, inFlightSyncRef]);

  const currentNav = NAV_ITEMS.find((n) => n.id === activeSection) || NAV_ITEMS[0];

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900 dark:bg-slate-950 dark:text-slate-100">
      {/* Mobile Sidebar Backdrop */}
      {mobileNavOpen && (
        <div
          onClick={() => setMobileNavOpen(false)}
          className="fixed inset-0 z-30 bg-slate-900/50 lg:hidden"
        />
      )}

      {/* Workspace Sidebar (256px) */}
      <aside
        className={`fixed inset-y-0 left-0 z-40 flex w-64 flex-col border-r border-slate-200 bg-white transition-transform duration-150 lg:static lg:translate-x-0 dark:border-slate-800 dark:bg-slate-900 ${
          mobileNavOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div className="flex h-14 items-center justify-between border-b border-slate-200 px-5 dark:border-slate-800">
          <div className="flex items-center gap-2.5">
            <svg width="20" height="20" viewBox="0 0 20 20" fill="none" aria-hidden="true">
              <rect x="2" y="10" width="4" height="8" fill="#0F6CBD" />
              <rect x="8" y="6" width="4" height="12" fill="#0D9488" />
              <rect x="14" y="2" width="4" height="16" fill="#0284C7" />
            </svg>
            <span className="font-display text-sm font-bold tracking-tight whitespace-nowrap text-slate-900 dark:text-white">
              Enterprise Analytics
            </span>
          </div>
          <button
            type="button"
            onClick={() => setMobileNavOpen(false)}
            className="p-1 text-slate-500 lg:hidden"
            aria-label="Close navigation"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <nav className="flex-1 space-y-1 px-3 py-4" aria-label="Workspace modules">
          {NAV_ITEMS.map((item) => {
            const active = activeSection === item.id;
            const Icon = item.Icon;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  setActiveSection(item.id);
                  setMobileNavOpen(false);
                }}
                className={`flex w-full items-center gap-3 px-3 py-2.5 text-left text-sm font-medium transition-colors ${
                  active
                    ? 'bg-sky-50 text-sky-700 dark:bg-sky-950/50 dark:text-sky-300'
                    : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-slate-100'
                }`}
              >
                <Icon className={`h-4 w-4 shrink-0 ${active ? 'text-sky-600 dark:text-sky-400' : 'text-slate-400'}`} />
                <span className="truncate whitespace-nowrap">{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="border-t border-slate-200 p-4 text-xs text-slate-500 dark:border-slate-800 dark:text-slate-400">
          <div className="flex items-center justify-between font-medium text-slate-700 dark:text-slate-300">
            <span>Shared Workspace</span>
            <span className="font-mono text-[11px] text-sky-700 dark:text-sky-400">Rev #{workspaceMeta.revision}</span>
          </div>
          <div className="mt-1 tabular-nums">
            {selectedModels.length} Models · {formulas.length} Formulas
          </div>
          {workspaceMeta.updatedBy && workspaceMeta.revision > 0 && (
            <div className="mt-1 truncate text-[11px] text-slate-400">
              Updated by {workspaceMeta.updatedBy}
            </div>
          )}
          <div className="mt-2.5">
            <ClearDataButton label="Clear All Data" compact />
          </div>
          {user && (
            <div className="mt-3 border-t border-slate-100 pt-3 dark:border-slate-800">
              <div className="truncate font-medium text-slate-900 dark:text-white">{user.name}</div>
              <div className="truncate text-[11px]">{user.role} · {user.email}</div>
            </div>
          )}
        </div>
      </aside>

      {/* Main Content Area */}
      <div className="flex min-w-0 flex-1 flex-col">
        <header className="sticky top-0 z-20 flex h-14 items-center justify-between gap-4 border-b border-slate-200 bg-white px-4 lg:px-6 dark:border-slate-800 dark:bg-slate-900">
          <div className="flex min-w-0 items-center gap-3">
            <button
              type="button"
              onClick={() => setMobileNavOpen(true)}
              className="p-1.5 text-slate-600 hover:bg-slate-100 lg:hidden dark:text-slate-300 dark:hover:bg-slate-800"
              aria-label="Open navigation"
            >
              <Menu className="h-5 w-5" />
            </button>
            <div className="flex items-center gap-2 truncate text-sm">
              <span className="hidden text-slate-400 sm:inline">Enterprise Analytics Portal</span>
              <span className="hidden text-slate-300 sm:inline dark:text-slate-700">/</span>
              <span className="truncate font-semibold text-slate-900 dark:text-white">{currentNav.breadcrumb}</span>
            </div>
          </div>

          <div className="flex shrink-0 items-center gap-2.5">
            {liveConnections.some((c) => c.enabled) && (
              <button
                type="button"
                onClick={() => setActiveSection('models')}
                title="Live Excel (.xlsx) watcher is active — click to manage connections"
                className="hidden h-9 items-center gap-1.5 whitespace-nowrap border border-emerald-200 bg-emerald-50 px-3 text-xs font-medium text-emerald-700 hover:bg-emerald-100 md:flex dark:border-emerald-900 dark:bg-emerald-950/40 dark:text-emerald-300"
              >
                <span className="h-2 w-2 animate-pulse rounded-full bg-emerald-500" />
                <span>Live XLSX ({liveConnections.filter((c) => c.enabled).length})</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => syncWorkspaceNow(true)}
              disabled={syncing}
              title={
                workspaceMeta.updatedAt
                  ? `Centralized Revision #${workspaceMeta.revision} · Last updated by ${workspaceMeta.updatedBy} at ${new Date(workspaceMeta.updatedAt).toLocaleTimeString()}`
                  : 'Sync shared workspace state'
              }
              className="hidden h-9 items-center gap-1.5 whitespace-nowrap border border-slate-200 bg-slate-50 px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 sm:flex dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <RefreshCw className={`h-3.5 w-3.5 text-sky-600 ${syncing ? 'animate-spin' : ''}`} />
              <span>Sync · Rev #{workspaceMeta.revision}</span>
            </button>

            <button
              type="button"
              onClick={() => setPowerBiModalOpen(true)}
              className="flex h-9 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3.5 text-xs font-medium text-white hover:bg-sky-700"
            >
              <Database className="h-3.5 w-3.5" />
              <span>Get Data · Power BI</span>
            </button>

            <button
              type="button"
              onClick={toggleTheme}
              className="flex h-9 items-center gap-1.5 whitespace-nowrap border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200 dark:hover:bg-slate-800"
              aria-label="Toggle color theme"
            >
              {theme === 'dark' ? <Sun className="h-3.5 w-3.5" /> : <Moon className="h-3.5 w-3.5" />}
              <span className="hidden md:inline">{theme === 'dark' ? 'Light Mode' : 'Dark Mode'}</span>
            </button>
          </div>
        </header>

        <main className="mx-auto w-full max-w-[1440px] flex-1 p-4 lg:p-6">
          {authError ? (
            <div className="border border-rose-300 bg-rose-50 p-4 text-sm text-rose-800 dark:border-rose-800 dark:bg-rose-950/40 dark:text-rose-200">
              {authError}
            </div>
          ) : !user ? (
            <div className="border border-slate-200 bg-white p-8 text-center text-sm text-slate-500 dark:border-slate-800 dark:bg-slate-900">
              Initializing session workspace...
            </div>
          ) : (
            <>
              {activeSection === 'models' && <SemanticModelBuilder />}
              {activeSection === 'grid' && <FormulaAndGridWorkbench />}
              {activeSection === 'governance' && <GovernanceAndMailer />}
            </>
          )}
        </main>
      </div>
      <PowerBiGetDataModal open={powerBiModalOpen} onClose={() => setPowerBiModalOpen(false)} />
    </div>
  );
}

export default function App() {
  return (
    <QueryClientProvider client={queryClient}>
      <PortalShell />
    </QueryClientProvider>
  );
}
