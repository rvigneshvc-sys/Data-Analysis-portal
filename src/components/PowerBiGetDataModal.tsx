import { useEffect, useMemo, useState } from 'react';
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query';
import {
  Check,
  CheckSquare,
  Copy,
  Database,
  ExternalLink,
  Folder,
  KeyRound,
  LogOut,
  RefreshCw,
  Search,
  Square,
  Table2,
  X,
} from 'lucide-react';
import {
  connectPowerBiWithToken,
  disconnectPowerBiService,
  fetchPowerBiDatasetSchema,
  fetchPowerBiDatasets,
  fetchPowerBiServiceStatus,
  fetchPowerBiWorkspaces,
  pollPowerBiDeviceCode,
  pullPowerBiServiceData,
  startPowerBiDeviceCode,
} from '../lib/apiClient';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import type { SelectedColumnSpec } from '../types/analytics';

interface PowerBiGetDataModalProps {
  open: boolean;
  onClose: () => void;
}

export function PowerBiGetDataModal({ open, onClose }: PowerBiGetDataModalProps) {
  const queryClient = useQueryClient();
  const setSelectedColumns = useAnalyticsStore((s) => s.setSelectedColumns);
  const setActiveSection = useAnalyticsStore((s) => s.setActiveSection);

  const [authTab, setAuthTab] = useState<'device' | 'token'>('device');
  const [deviceFlow, setDeviceFlow] = useState<{
    flowId: string;
    userCode: string;
    verificationUri: string;
    interval: number;
  } | null>(null);
  const [copiedCode, setCopiedCode] = useState(false);
  const [pastedToken, setPastedToken] = useState('');
  const [authError, setAuthError] = useState<string | null>(null);

  // Navigator selection state
  const [searchText, setSearchText] = useState('');
  const [selectedWorkspaceId, setSelectedWorkspaceId] = useState<string>('myorg');
  const [selectedDataset, setSelectedDataset] = useState<{ id: string; name: string } | null>(null);
  const [selectedTable, setSelectedTable] = useState<string>('');
  const [checkedColumns, setCheckedColumns] = useState<Array<{ tableName: string; name: string }>>([]);
  const [checkedMeasures, setCheckedMeasures] = useState<string[]>([]);
  const [useCustomDax, setUseCustomDax] = useState(false);
  const [customDax, setCustomDax] = useState('');
  const [topN, setTopN] = useState(10_000);
  const [loadMode, setLoadMode] = useState<'replace' | 'append'>('replace');
  const [pullError, setPullError] = useState<string | null>(null);

  const { data: statusData, refetch: refetchStatus } = useQuery({
    queryKey: ['powerbi-service-status'],
    queryFn: fetchPowerBiServiceStatus,
    enabled: open,
  });

  const isConnected = Boolean(statusData?.connected);

  const { data: workspacesData, isLoading: loadingWorkspaces } = useQuery({
    queryKey: ['powerbi-workspaces'],
    queryFn: fetchPowerBiWorkspaces,
    enabled: open && isConnected,
  });

  const { data: datasetsData, isLoading: loadingDatasets } = useQuery({
    queryKey: ['powerbi-datasets', selectedWorkspaceId],
    queryFn: () => fetchPowerBiDatasets(selectedWorkspaceId),
    enabled: open && isConnected && Boolean(selectedWorkspaceId),
  });

  const { data: schemaData, isLoading: loadingSchema, error: schemaError } = useQuery({
    queryKey: ['powerbi-schema', selectedWorkspaceId, selectedDataset?.id],
    queryFn: () => fetchPowerBiDatasetSchema(selectedWorkspaceId, selectedDataset!.id),
    enabled: open && isConnected && Boolean(selectedDataset?.id),
    retry: false,
  });

  // Auto-select first table when schema loads
  useEffect(() => {
    if (schemaData?.tables.length && !selectedTable) {
      setSelectedTable(schemaData.tables[0].name);
    }
  }, [schemaData?.tables, selectedTable]);

  // Poll Microsoft Device Code Flow automatically
  useEffect(() => {
    if (!open || !deviceFlow || isConnected) return;
    const timer = setInterval(async () => {
      try {
        const res = await pollPowerBiDeviceCode(deviceFlow.flowId);
        if (res.status === 'connected') {
          setDeviceFlow(null);
          setAuthError(null);
          refetchStatus();
        }
      } catch (err) {
        setAuthError(err instanceof Error ? err.message : 'Sign-in failed');
        setDeviceFlow(null);
      }
    }, Math.max(3000, (deviceFlow.interval || 5) * 1000));

    return () => clearInterval(timer);
  }, [open, deviceFlow, isConnected, refetchStatus]);

  const startDeviceMutation = useMutation({
    mutationFn: startPowerBiDeviceCode,
    onSuccess: (res) => {
      setAuthError(null);
      setDeviceFlow({
        flowId: res.flowId,
        userCode: res.userCode,
        verificationUri: res.verificationUri,
        interval: res.interval,
      });
    },
    onError: (err) => setAuthError(err instanceof Error ? err.message : 'Failed to start Microsoft sign-in'),
  });

  const tokenConnectMutation = useMutation({
    mutationFn: () => connectPowerBiWithToken(pastedToken),
    onSuccess: () => {
      setAuthError(null);
      setPastedToken('');
      refetchStatus();
    },
    onError: (err) => setAuthError(err instanceof Error ? err.message : 'Token validation failed'),
  });

  const disconnectMutation = useMutation({
    mutationFn: disconnectPowerBiService,
    onSuccess: () => {
      setSelectedDataset(null);
      setSelectedTable('');
      setCheckedColumns([]);
      setCheckedMeasures([]);
      refetchStatus();
    },
  });

  const setSelectedModels = useAnalyticsStore((s) => s.setSelectedModels);
  const selectedModels = useAnalyticsStore((s) => s.selectedModels);
  const selectedColumns = useAnalyticsStore((s) => s.selectedColumns);
  const setWorkspaceMeta = useAnalyticsStore((s) => s.setWorkspaceMeta);
  const pullMutation = useMutation({
    mutationFn: () =>
      pullPowerBiServiceData({
        workspaceId: selectedWorkspaceId,
        datasetId: selectedDataset!.id,
        datasetName: selectedDataset!.name,
        tableName: selectedTable || schemaData?.tables[0]?.name || 'Table',
        columns: checkedColumns,
        measures: checkedMeasures,
        customDax: useCustomDax ? customDax : undefined,
        topN,
        mode: loadMode,
      }),
    onSuccess: (res) => {
      setPullError(null);
      setSelectedModels(loadMode === 'append' ? Array.from(new Set([...selectedModels, res.modelId])) : [res.modelId]);
      if (res.sourceColumns.length > 0) {
        const newCols: SelectedColumnSpec[] = res.sourceColumns.map((sc, idx) => ({
          id: `pbi-col-${res.modelId}-${idx}`,
          modelId: res.modelId,
          tableName: selectedTable || selectedDataset?.name || 'Power BI',
          columnName: sc.name,
          alias: sc.name,
          dataType: sc.dataType,
          format: sc.dataType === 'number' ? 'number' : undefined,
        }));
        setSelectedColumns(loadMode === 'append' ? [...selectedColumns, ...newCols] : newCols);
      }
      if (typeof res.revision === 'number') {
        setWorkspaceMeta({ revision: res.revision });
      }
      queryClient.invalidateQueries();
      setActiveSection('grid');
      onClose();
    },
    onError: (err) => setPullError(err instanceof Error ? err.message : 'Failed to pull data from Power BI'),
  });

  const filteredDatasets = useMemo(() => {
    const list = datasetsData?.datasets || [];
    if (!searchText.trim()) return list;
    const q = searchText.toLowerCase();
    return list.filter((d) => d.name.toLowerCase().includes(q));
  }, [datasetsData?.datasets, searchText]);

  const tableColumns = useMemo(() => {
    const cols = schemaData?.columns || [];
    if (!selectedTable) return cols;
    return cols.filter((c) => c.tableName === selectedTable);
  }, [schemaData?.columns, selectedTable]);

  const toggleColumn = (tableName: string, name: string) => {
    setCheckedColumns((prev) => {
      const exists = prev.some((c) => c.tableName === tableName && c.name === name);
      return exists ? prev.filter((c) => !(c.tableName === tableName && c.name === name)) : [...prev, { tableName, name }];
    });
  };

  const toggleMeasure = (name: string) => {
    setCheckedMeasures((prev) => (prev.includes(name) ? prev.filter((m) => m !== name) : [...prev, name]));
  };

  const handleCopyCode = () => {
    if (!deviceFlow) return;
    navigator.clipboard?.writeText(deviceFlow.userCode);
    setCopiedCode(true);
    setTimeout(() => setCopiedCode(false), 2000);
  };

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 p-4">
      <div className="flex max-h-[90vh] w-full max-w-5xl flex-col border border-slate-200 bg-white shadow-xl dark:border-slate-700 dark:bg-slate-900">
        {/* Modal Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5 dark:border-slate-800">
          <div className="flex items-center gap-2.5">
            <Database className="h-4 w-4 text-amber-500" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900 dark:text-white">Get Data from Power BI Service</h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Sign in with your Microsoft Work account and load tables or measures directly into the portal
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
            aria-label="Close modal"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5">
          {!isConnected ? (
            <div className="mx-auto max-w-xl space-y-5 py-4">
              <div className="flex border border-slate-200 bg-slate-100 p-1 dark:border-slate-700 dark:bg-slate-950">
                <button
                  type="button"
                  onClick={() => setAuthTab('device')}
                  className={`flex-1 py-2 text-xs font-medium transition-colors ${
                    authTab === 'device'
                      ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                      : 'text-slate-600 dark:text-slate-400'
                  }`}
                >
                  Sign in with Microsoft Account
                </button>
                <button
                  type="button"
                  onClick={() => setAuthTab('token')}
                  className={`flex-1 py-2 text-xs font-medium transition-colors ${
                    authTab === 'token'
                      ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                      : 'text-slate-600 dark:text-slate-400'
                  }`}
                >
                  Paste Power BI Session Token
                </button>
              </div>

              {authTab === 'device' ? (
                <div className="space-y-4 border border-slate-200 p-5 dark:border-slate-800">
                  <p className="text-xs leading-relaxed text-slate-600 dark:text-slate-300">
                    Connect using your regular Microsoft 365 / Power BI login—no Azure Portal or App Registration needed.
                  </p>

                  {!deviceFlow ? (
                    <button
                      type="button"
                      disabled={startDeviceMutation.isPending}
                      onClick={() => startDeviceMutation.mutate()}
                      className="flex h-10 w-full items-center justify-center gap-2 bg-sky-600 text-xs font-semibold text-white hover:bg-sky-700 disabled:opacity-60"
                    >
                      <KeyRound className="h-4 w-4" />
                      <span>{startDeviceMutation.isPending ? 'Generating Code...' : 'Sign in to Power BI'}</span>
                    </button>
                  ) : (
                    <div className="space-y-4 bg-slate-50 p-4 dark:bg-slate-950">
                      <div className="text-xs font-medium text-slate-700 dark:text-slate-300">
                        1. Copy this verification code:
                      </div>
                      <div className="flex items-center justify-between border border-slate-200 bg-white px-4 py-3 dark:border-slate-700 dark:bg-slate-900">
                        <span className="font-mono text-2xl font-bold tracking-widest text-sky-700 dark:text-sky-400">
                          {deviceFlow.userCode}
                        </span>
                        <button
                          type="button"
                          onClick={handleCopyCode}
                          className="flex items-center gap-1.5 border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                        >
                          {copiedCode ? <Check className="h-3.5 w-3.5 text-emerald-600" /> : <Copy className="h-3.5 w-3.5" />}
                          <span>{copiedCode ? 'Copied' : 'Copy Code'}</span>
                        </button>
                      </div>

                      <div className="text-xs font-medium text-slate-700 dark:text-slate-300">
                        2. Open Microsoft Sign-In and paste the code:
                      </div>
                      <a
                        href={deviceFlow.verificationUri}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="flex h-10 w-full items-center justify-center gap-2 bg-sky-600 text-xs font-semibold text-white hover:bg-sky-700"
                      >
                        <ExternalLink className="h-3.5 w-3.5" />
                        <span>Open microsoft.com/devicelogin</span>
                      </a>

                      <div className="flex items-center justify-center gap-2 text-xs text-slate-500">
                        <RefreshCw className="h-3.5 w-3.5 animate-spin" />
                        <span>Waiting for you to finish signing in on Microsoft...</span>
                      </div>
                    </div>
                  )}
                </div>
              ) : (
                <div className="space-y-4 border border-slate-200 p-5 dark:border-slate-800">
                  <div className="space-y-1.5 text-xs text-slate-600 dark:text-slate-300">
                    <p className="font-medium text-slate-800 dark:text-slate-100">Quick Copy from Power BI Web:</p>
                    <p>1. Open <span className="font-mono">app.powerbi.com</span> in a browser tab where you are already logged in.</p>
                    <p>2. Press <span className="font-mono">F12</span> → Console, run <span className="font-mono bg-slate-100 px-1 py-0.5 dark:bg-slate-800">copy(powerBIAccessToken)</span> (or copy a Bearer token from any Power BI network request).</p>
                    <p>3. Paste the token below to browse your Workspaces and pull data.</p>
                  </div>

                  <textarea
                    value={pastedToken}
                    onChange={(e) => setPastedToken(e.target.value)}
                    rows={4}
                    placeholder="Paste eyJ0eXAiOiJKV1Qi... Power BI access token"
                    className="w-full border border-slate-200 bg-slate-50 p-3 font-mono text-xs text-slate-900 outline-none focus:border-sky-600 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  />

                  <button
                    type="button"
                    disabled={!pastedToken.trim() || tokenConnectMutation.isPending}
                    onClick={() => tokenConnectMutation.mutate()}
                    className="flex h-10 w-full items-center justify-center bg-sky-600 text-xs font-semibold text-white hover:bg-sky-700 disabled:opacity-50"
                  >
                    {tokenConnectMutation.isPending ? 'Verifying with Power BI...' : 'Connect to Power BI Service'}
                  </button>
                </div>
              )}

              {authError && (
                <div className="border border-rose-200 bg-rose-50 p-3 text-xs text-rose-800 dark:border-rose-900 dark:bg-rose-950/30 dark:text-rose-200">
                  {authError}
                </div>
              )}
            </div>
          ) : (
            <div className="space-y-4">
              {/* Connected Account Bar */}
              <div className="flex flex-wrap items-center justify-between gap-2 border border-emerald-200 bg-emerald-50/70 px-4 py-2.5 text-xs dark:border-emerald-900 dark:bg-emerald-950/20">
                <div className="text-emerald-900 dark:text-emerald-200">
                  Connected to Power BI Service as <span className="font-semibold">{statusData?.accountEmail || statusData?.accountName || 'Microsoft User'}</span>
                </div>
                <button
                  type="button"
                  onClick={() => disconnectMutation.mutate()}
                  className="flex items-center gap-1 text-slate-600 hover:text-rose-600 dark:text-slate-300"
                >
                  <LogOut className="h-3.5 w-3.5" />
                  <span>Disconnect</span>
                </button>
              </div>

              {/* Excel-Style Two-Pane Navigator */}
              <div className="grid grid-cols-1 gap-4 lg:grid-cols-12">
                {/* Left Pane: Workspaces & Semantic Models */}
                <div className="space-y-3 border border-slate-200 p-3.5 lg:col-span-5 dark:border-slate-800">
                  <div>
                    <label className="mb-1 block text-[11px] font-semibold text-slate-500">Workspace</label>
                    <select
                      value={selectedWorkspaceId}
                      onChange={(e) => {
                        setSelectedWorkspaceId(e.target.value);
                        setSelectedDataset(null);
                        setSelectedTable('');
                        setCheckedColumns([]);
                        setCheckedMeasures([]);
                      }}
                      className="h-9 w-full border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                    >
                      {loadingWorkspaces ? (
                        <option>Loading workspaces...</option>
                      ) : (
                        (workspacesData?.workspaces || []).map((w) => (
                          <option key={w.id} value={w.id}>
                            {w.name}
                          </option>
                        ))
                      )}
                    </select>
                  </div>

                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2.5 top-2.5 h-3.5 w-3.5 text-slate-400" />
                    <input
                      type="text"
                      value={searchText}
                      onChange={(e) => setSearchText(e.target.value)}
                      placeholder="Filter semantic models..."
                      className="h-8 w-full border border-slate-200 bg-slate-50 pl-8 pr-2 text-xs text-slate-900 outline-none focus:border-sky-600 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                    />
                  </div>

                  <div className="max-h-72 space-y-1 overflow-y-auto border border-slate-200 p-1.5 dark:border-slate-800">
                    {loadingDatasets ? (
                      <div className="p-3 text-xs text-slate-500">Loading datasets...</div>
                    ) : filteredDatasets.length === 0 ? (
                      <div className="p-3 text-xs text-slate-500">No semantic models found in this workspace.</div>
                    ) : (
                      filteredDatasets.map((ds) => {
                        const active = selectedDataset?.id === ds.id;
                        return (
                          <button
                            key={ds.id}
                            type="button"
                            onClick={() => {
                              setSelectedDataset({ id: ds.id, name: ds.name });
                              setSelectedTable('');
                              setCheckedColumns([]);
                              setCheckedMeasures([]);
                            }}
                            className={`flex w-full items-center gap-2 px-2.5 py-2 text-left text-xs transition-colors ${
                              active
                                ? 'bg-sky-600 text-white'
                                : 'text-slate-700 hover:bg-slate-100 dark:text-slate-200 dark:hover:bg-slate-800'
                            }`}
                          >
                            <Folder className="h-3.5 w-3.5 shrink-0" />
                            <span className="truncate font-medium">{ds.name}</span>
                          </button>
                        );
                      })
                    )}
                  </div>
                </div>

                {/* Right Pane: Tables, Columns, Measures & Options */}
                <div className="space-y-3 border border-slate-200 p-3.5 lg:col-span-7 dark:border-slate-800">
                  {!selectedDataset ? (
                    <div className="flex h-64 items-center justify-center text-xs text-slate-500">
                      Select a Power BI Semantic Model on the left to browse its tables, columns, and measures.
                    </div>
                  ) : (
                    <>
                      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2 dark:border-slate-800">
                        <div>
                          <div className="text-xs font-semibold text-slate-900 dark:text-white">{selectedDataset.name}</div>
                          <div className="text-[11px] text-slate-500">
                            {checkedColumns.length} columns · {checkedMeasures.length} measures selected
                          </div>
                        </div>
                        <button
                          type="button"
                          onClick={() => setUseCustomDax((v) => !v)}
                          className="border border-slate-200 px-2.5 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                        >
                          {useCustomDax ? 'Use Column Picker' : 'Paste Custom DAX'}
                        </button>
                      </div>

                      {useCustomDax ? (
                        <div className="space-y-2">
                          <label className="block text-[11px] font-medium text-slate-500">
                            DAX Query (e.g. copy directly from DAX Studio or Power BI Performance Analyzer)
                          </label>
                          <textarea
                            value={customDax}
                            onChange={(e) => setCustomDax(e.target.value)}
                            rows={10}
                            placeholder={`EVALUATE\nTOPN(5000, SUMMARIZECOLUMNS('Loss'[Vertical], "SumCurrent_Month_Total_Loss_Adj", [SumCurrent_Month_Total_Loss_Adj]))`}
                            className="w-full border border-slate-200 bg-slate-950 p-3 font-mono text-xs text-sky-200 outline-none dark:border-slate-700"
                          />
                        </div>
                      ) : loadingSchema ? (
                        <div className="py-10 text-center text-xs text-slate-500">Discovering tables, columns & measures...</div>
                      ) : schemaError ? (
                        <div className="space-y-2 border border-amber-200 bg-amber-50 p-3 text-xs text-amber-800 dark:border-amber-900 dark:bg-amber-950/30 dark:text-amber-200">
                          <div>Metadata discovery (`INFO.TABLES()`) is restricted on this dataset. Switch to "Paste Custom DAX" above or specify the table name directly:</div>
                          <input
                            type="text"
                            value={selectedTable}
                            onChange={(e) => setSelectedTable(e.target.value)}
                            placeholder="Enter Table Name (e.g. AllLossesDashboardNov2026)"
                            className="h-8 w-full border border-amber-300 bg-white px-2.5 text-xs text-slate-900"
                          />
                        </div>
                      ) : (
                        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                          {/* Tables & Columns */}
                          <div>
                            <label className="mb-1 block text-[11px] font-semibold text-slate-500">Table</label>
                            <select
                              value={selectedTable}
                              onChange={(e) => setSelectedTable(e.target.value)}
                              className="mb-2 h-8 w-full border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                            >
                              {(schemaData?.tables || []).map((t) => (
                                <option key={t.id} value={t.name}>{t.name}</option>
                              ))}
                            </select>
                            <div className="max-h-48 space-y-1 overflow-y-auto border border-slate-200 p-1.5 dark:border-slate-800">
                              {tableColumns.map((col) => {
                                const checked = checkedColumns.some((c) => c.tableName === col.tableName && c.name === col.name);
                                return (
                                  <button
                                    key={`${col.tableName}-${col.name}`}
                                    type="button"
                                    onClick={() => toggleColumn(col.tableName, col.name)}
                                    className="flex w-full items-center gap-2 px-2 py-1 text-left text-xs text-slate-700 hover:bg-slate-50 dark:text-slate-300 dark:hover:bg-slate-800"
                                  >
                                    {checked ? <CheckSquare className="h-3.5 w-3.5 text-sky-600" /> : <Square className="h-3.5 w-3.5 text-slate-400" />}
                                    <Table2 className="h-3 w-3 text-slate-400" />
                                    <span className="truncate">{col.name}</span>
                                  </button>
                                );
                              })}
                            </div>
                          </div>

                          {/* Measures */}
                          <div>
                            <div className="mb-1 text-[11px] font-semibold text-slate-500">
                              Measures ({schemaData?.measures.length ?? 0})
                            </div>
                            <div className="max-h-58 space-y-1 overflow-y-auto border border-slate-200 p-1.5 dark:border-slate-800">
                              {(schemaData?.measures || []).length === 0 ? (
                                <div className="p-2 text-xs text-slate-400">No explicit measures detected</div>
                              ) : (
                                (schemaData?.measures || []).map((m) => {
                                  const checked = checkedMeasures.includes(m.name);
                                  return (
                                    <button
                                      key={m.name}
                                      type="button"
                                      onClick={() => toggleMeasure(m.name)}
                                      className="flex w-full items-center gap-2 px-2 py-1 text-left text-xs text-slate-700 hover:bg-slate-50 dark:text-slate-300 dark:hover:bg-slate-800"
                                    >
                                      {checked ? <CheckSquare className="h-3.5 w-3.5 text-teal-600" /> : <Square className="h-3.5 w-3.5 text-slate-400" />}
                                      <span className="truncate font-mono">{m.name}</span>
                                    </button>
                                  );
                                })
                              )}
                            </div>
                          </div>
                        </div>
                      )}

                      <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3 text-xs dark:border-slate-800">
                        <div className="flex items-center gap-2">
                          <select
                            value={topN}
                            onChange={(e) => setTopN(Number(e.target.value))}
                            className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                          >
                            <option value={1000}>Top 1,000 rows</option>
                            <option value={5000}>Top 5,000 rows</option>
                            <option value={10000}>Top 10,000 rows</option>
                            <option value={25000}>Top 25,000 rows</option>
                          </select>
                          <select
                            value={loadMode}
                            onChange={(e) => setLoadMode(e.target.value as 'replace' | 'append')}
                            className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                          >
                            <option value="replace">Replace Active Data</option>
                            <option value="append">Append to Active Data</option>
                          </select>
                        </div>

                        <button
                          type="button"
                          disabled={pullMutation.isPending || (!useCustomDax && !selectedTable && checkedColumns.length === 0)}
                          onClick={() => pullMutation.mutate()}
                          className="h-9 bg-sky-600 px-4 text-xs font-semibold text-white hover:bg-sky-700 disabled:opacity-50"
                        >
                          {pullMutation.isPending ? 'Pulling from Power BI...' : 'Load Data into Portal'}
                        </button>
                      </div>

                      {pullError && (
                        <div className="border border-rose-200 bg-rose-50 p-2.5 text-xs text-rose-800 dark:border-rose-900 dark:bg-rose-950/30 dark:text-rose-200">
                          {pullError}
                        </div>
                      )}
                    </>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
