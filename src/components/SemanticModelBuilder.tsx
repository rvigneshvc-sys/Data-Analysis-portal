import { useEffect, useMemo, useRef, useState } from 'react';
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query';
import {
  Activity,
  Check,
  Database,
  ExternalLink,
  FileSpreadsheet,
  GitMerge,
  Link2,
  Lock,
  Pause,
  Play,
  Plus,
  RefreshCw,
  Save,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  deleteSavedViewApi,
  deleteSemanticModel,
  executeDaxQuery,
  fetchColumnProfile,
  fetchSavedViews,
  fetchSemanticModels,
  fetchWorkspaceState,
  generateDaxPreview,
  saveDatasetView,
  syncCloudXlsxUrlApi,
  updateWorkspaceConfigApi,
  uploadDatasetFile,
} from '../lib/apiClient';
import { duckDbEngine } from '../lib/duckdbEngine';
import {
  connectLocalXlsxFromHandle,
  inspectLocalXlsxFile,
  isLocalFileWatcherSupported,
  isRunningInsideIframe,
  reconnectLocalXlsxFile,
  removePersistedFileHandle,
  syncCloudConnectionNow,
  syncLocalConnectionNow,
  updateLiveConnectionSheets,
  type InspectedLocalXlsxWorkbook,
} from '../lib/liveXlsxManager';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import { ClearDataButton } from './ClearDataButton';
import type { DatasetJoinSpec, JoinType, LiveXlsxConnection, SelectedColumnSpec } from '../types/analytics';

interface PendingSheetInfo {
  name: string;
  rows: Array<Record<string, unknown>>;
  columns: string[];
  selected: boolean;
}

interface PendingWorkbookImport {
  fileName: string;
  baseName: string;
  sheets: PendingSheetInfo[];
  importStrategy: 'separate-models' | 'combine-single';
}

export function SemanticModelBuilder() {
  const queryClient = useQueryClient();
  const user = useAnalyticsStore((s) => s.user);
  const filters = useAnalyticsStore((s) => s.filters);
  const selectedModels = useAnalyticsStore((s) => s.selectedModels);
  const setSelectedModels = useAnalyticsStore((s) => s.setSelectedModels);
  const selectedColumns = useAnalyticsStore((s) => s.selectedColumns);
  const setSelectedColumns = useAnalyticsStore((s) => s.setSelectedColumns);
  const joins = useAnalyticsStore((s) => s.joins);
  const setJoins = useAnalyticsStore((s) => s.setJoins);
  const formulas = useAnalyticsStore((s) => s.formulas);
  const liveConnections = useAnalyticsStore((s) => s.liveConnections);
  const setLiveConnections = useAnalyticsStore((s) => s.setLiveConnections);
  const setPowerBiModalOpen = useAnalyticsStore((s) => s.setPowerBiModalOpen);
  const setWorkspaceMeta = useAnalyticsStore((s) => s.setWorkspaceMeta);

  const [viewName, setViewName] = useState('');
  const [daxQuery, setDaxQuery] = useState('');
  const [dragColId, setDragColId] = useState<string | null>(null);
  const [newJoinLeftModel, setNewJoinLeftModel] = useState('');
  const [newJoinRightModel, setNewJoinRightModel] = useState('');
  const [newJoinType, setNewJoinType] = useState<JoinType>('FULL');
  const [newJoinCombineMode, setNewJoinCombineMode] = useState<'aggregate' | 'row'>('aggregate');
  const [newJoinLeftKey, setNewJoinLeftKey] = useState('FSN');
  const [newJoinRightKey, setNewJoinRightKey] = useState('FSN');
  const [extraJoinPairs, setExtraJoinPairs] = useState<Array<{ leftKey: string; rightKey: string }>>([]);
  const [uploadMode, setUploadMode] = useState<'replace' | 'append'>('replace');
  const [uploadStatus, setUploadStatus] = useState<string | null>(null);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [liveTab, setLiveTab] = useState<'local' | 'cloud'>('local');
  const [localIntervalSec, setLocalIntervalSec] = useState(5);
  const [localSyncAllSheets, setLocalSyncAllSheets] = useState(true);
  const [liveError, setLiveError] = useState<string | null>(null);
  const [showIframeHint, setShowIframeHint] = useState(false);
  const [cloudConnName, setCloudConnName] = useState('');
  const [cloudUrl, setCloudUrl] = useState('');
  const [cloudSheet, setCloudSheet] = useState('');
  const [cloudIntervalSec, setCloudIntervalSec] = useState(30);
  const [connectingLocal, setConnectingLocal] = useState(false);
  const [syncingConnId, setSyncingConnId] = useState<string | null>(null);
  const [pendingWorkbook, setPendingWorkbook] = useState<PendingWorkbookImport | null>(null);
  const [importingWorkbook, setImportingWorkbook] = useState(false);
  const [pendingLiveWatch, setPendingLiveWatch] = useState<{
    inspected: InspectedLocalXlsxWorkbook;
    selectedSheets: string[];
    syncAllSheets: boolean;
  } | null>(null);
  const [startingLiveWatch, setStartingLiveWatch] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const applyRemoteWorkspace = useAnalyticsStore((s) => s.applyRemoteWorkspace);

  const pushWorkspaceConfig = (patch: {
    selectedModels?: string[];
    selectedColumns?: SelectedColumnSpec[];
    joins?: DatasetJoinSpec[];
    liveConnections?: LiveXlsxConnection[];
  }) => {
    if (!user || user.role === 'Viewer') return;
    updateWorkspaceConfigApi(patch)
      .then((res) => {
        setWorkspaceMeta({
          revision: res.revision,
          updatedAt: res.updatedAt,
          updatedBy: res.updatedBy,
          storageMode: res.storageMode,
        });
      })
      .catch(() => {});
  };

  const { data: modelsData } = useQuery({
    queryKey: ['semantic-models', user?.id],
    queryFn: fetchSemanticModels,
    enabled: Boolean(user),
  });

  const { data: viewsData } = useQuery({
    queryKey: ['saved-views', user?.id],
    queryFn: fetchSavedViews,
    enabled: Boolean(user),
  });

  const hasDatasetRows = (modelsData?.datasetStatus?.rowCount ?? 0) > 0;
  const { data: profileData, isFetching: profiling } = useQuery({
    queryKey: ['data-profile', filters, modelsData?.datasetStatus?.rowCount],
    queryFn: () => fetchColumnProfile(filters),
    enabled: Boolean(user && hasDatasetRows),
  });

  useEffect(() => {
    if (!user) return;
    generateDaxPreview({
      columns: selectedColumns,
      filters,
      joins,
      topN: 500,
    })
      .then((res) => setDaxQuery(res.dax))
      .catch(() => {});
  }, [selectedColumns, filters, joins, user]);

  const executeMutation = useMutation({
    mutationFn: () =>
      executeDaxQuery({
        datasetId: selectedModels[0] || 'workspace-dataset',
        modelId: selectedModels[0] || 'workspace-dataset',
        columns: selectedColumns,
        filters,
        joins,
        customDax: daxQuery,
      }),
  });

  const saveViewMutation = useMutation({
    mutationFn: () =>
      saveDatasetView({
        id: `view-${Date.now()}`,
        name: viewName.trim() || 'Untitled View',
        description: `${selectedModels.length} models · ${selectedColumns.length} columns`,
        selectedModels,
        columns: selectedColumns,
        joins,
        formulas,
        createdBy: user?.email || 'analyst@enterprise.com',
        updatedAt: new Date().toISOString(),
      }),
    onSuccess: () => {
      setViewName('');
      queryClient.invalidateQueries({ queryKey: ['saved-views'] });
    },
  });

  const deleteViewMutation = useMutation({
    mutationFn: (id: string) => deleteSavedViewApi(id),
    onSuccess: () => queryClient.invalidateQueries({ queryKey: ['saved-views'] }),
  });

  const uploadMutation = useMutation({
    mutationFn: uploadDatasetFile,
    onSuccess: (res) => {
      setUploadError(null);
      setUploadStatus(`Loaded ${res.datasetLabel}`);
      setSelectedModels(uploadMode === 'append' ? Array.from(new Set([...selectedModels, res.modelId])) : [res.modelId]);
      if (res.sourceColumns && res.sourceColumns.length > 0) {
        const newCols: SelectedColumnSpec[] = res.sourceColumns.map((sc, idx) => ({
          id: `up-${res.modelId}-${idx}`,
          modelId: res.modelId,
          tableName: res.datasetLabel.split(' (')[0] || 'Uploaded',
          columnName: sc.name,
          alias: sc.name,
          dataType: sc.dataType,
          format: sc.dataType === 'number' ? 'number' : undefined,
        }));
        setSelectedColumns(uploadMode === 'append' ? [...selectedColumns, ...newCols] : newCols);
      }
      if (typeof res.revision === 'number') {
        setWorkspaceMeta({ revision: res.revision });
      }
      queryClient.invalidateQueries();
    },
    onError: (err) => {
      setUploadError(err instanceof Error ? err.message : 'Failed to upload dataset');
    },
  });

  const removeModelMutation = useMutation({
    mutationFn: async (modelId: string) => {
      const res = await deleteSemanticModel(modelId);
      if (res.rowCount === 0) {
        await duckDbEngine.clearTable();
      }
      return { modelId, res };
    },
    onSuccess: ({ modelId, res }) => {
      setSelectedModels(selectedModels.filter((m) => m !== modelId));
      setSelectedColumns(selectedColumns.filter((c) => c.modelId !== modelId));
      setJoins(joins.filter((j) => j.leftModelId !== modelId && j.rightModelId !== modelId));
      const nextLiveConnections: LiveXlsxConnection[] = [];
      for (const conn of liveConnections) {
        const sheetModels = conn.sheetModels ? { ...conn.sheetModels } : {};
        const matchedSheet = Object.entries(sheetModels).find(([, mId]) => mId === modelId)?.[0];
        if (!matchedSheet && conn.modelId !== modelId) {
          nextLiveConnections.push(conn);
          continue;
        }
        if (matchedSheet) {
          delete sheetModels[matchedSheet];
          const remainingSheets = Object.keys(sheetModels);
          if (remainingSheets.length > 0) {
            const nextRowCounts = { ...(conn.sheetRowCounts || {}) };
            delete nextRowCounts[matchedSheet];
            nextLiveConnections.push({
              ...conn,
              modelId: sheetModels[remainingSheets[0]],
              sheetName: remainingSheets[0],
              selectedSheets: remainingSheets,
              syncAllSheets: false,
              sheetModels,
              sheetRowCounts: nextRowCounts,
              lastRowCount: Object.values(nextRowCounts).reduce((sum, n) => sum + n, 0),
            });
            continue;
          }
        }
        removePersistedFileHandle(conn.id);
      }
      setLiveConnections(nextLiveConnections);
      if (typeof res.revision === 'number') {
        setWorkspaceMeta({ revision: res.revision });
      }
      setUploadStatus(res.rowCount === 0 ? 'All datasets cleared.' : `Removed model · ${res.rowCount.toLocaleString()} rows remaining.`);
      queryClient.invalidateQueries();
    },
  });

  const connectCloudMutation = useMutation({
    mutationFn: () => {
      const sheetInput = cloudSheet.trim();
      const sheetList = sheetInput.includes(',')
        ? sheetInput.split(',').map((s) => s.trim()).filter(Boolean)
        : undefined;
      return syncCloudXlsxUrlApi({
        name: cloudConnName.trim() || undefined,
        url: cloudUrl.trim(),
        sheetName: !sheetList && sheetInput ? sheetInput : undefined,
        sheetNames: sheetList,
        syncAllSheets: !sheetInput,
        intervalSeconds: cloudIntervalSec,
        mode: uploadMode,
        force: true,
      });
    },
    onSuccess: async (res) => {
      setLiveError(null);
      if (res.connection) {
        const base = uploadMode === 'replace' ? [] : liveConnections.filter((c) => c.id !== res.connection!.id);
        setLiveConnections([...base, res.connection]);
      }
      try {
        const latestState = await fetchWorkspaceState();
        applyRemoteWorkspace(latestState);
      } catch {
        if (res.modelIds && res.modelIds.length > 0) {
          setSelectedModels(
            uploadMode === 'append'
              ? Array.from(new Set([...selectedModels, ...res.modelIds]))
              : res.modelIds
          );
        } else if (res.modelId) {
          setSelectedModels(
            uploadMode === 'append' ? Array.from(new Set([...selectedModels, res.modelId])) : [res.modelId]
          );
        }
        if (typeof res.revision === 'number') {
          setWorkspaceMeta({ revision: res.revision });
        }
      }
      const sheetCount = res.sheetsSummary?.length || res.connection?.selectedSheets?.length || 1;
      setCloudConnName('');
      setCloudUrl('');
      setCloudSheet('');
      setUploadStatus(
        `Live Cloud XLSX connected (${(res.connection?.lastRowCount ?? res.rowCount).toLocaleString()} rows across ${sheetCount} sheet${sheetCount === 1 ? '' : 's'}).`
      );
      queryClient.invalidateQueries();
    },
    onError: (err) => {
      setLiveError(err instanceof Error ? err.message : 'Unable to connect spreadsheet URL');
    },
  });

  const handleLinkLocalXlsx = async () => {
    setLiveError(null);
    setShowIframeHint(false);
    setPendingLiveWatch(null);
    setConnectingLocal(true);
    try {
      const inspected = await inspectLocalXlsxFile();
      const nonEmptySheets = inspected.sheets.filter((s) => s.rows.length > 0);

      // Single-sheet workbook or CSV: start watching right away
      if (inspected.sheets.length <= 1) {
        const conn = await connectLocalXlsxFromHandle({
          inspected,
          mode: uploadMode,
          intervalSeconds: localIntervalSec,
          selectedSheets: nonEmptySheets.map((s) => s.name),
          syncAllSheets: true,
          onDataUpdated: () => queryClient.invalidateQueries(),
        });
        setUploadStatus(
          `Live watch active for "${conn.name}" (${conn.lastRowCount?.toLocaleString()} rows · Sheet: ${conn.sheetName}).`
        );
        queryClient.invalidateQueries();
        return;
      }

      // Multi-sheet workbook: let user select which sheet(s) to live-watch before uploading
      const defaultSelected = localSyncAllSheets
        ? nonEmptySheets.map((s) => s.name)
        : nonEmptySheets.slice(0, 1).map((s) => s.name);

      setPendingLiveWatch({
        inspected,
        selectedSheets: defaultSelected,
        syncAllSheets: localSyncAllSheets,
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to open local Excel file';
      if (msg === 'CANCELLED') return;
      if (msg === 'IFRAME_PICKER_BLOCKED') {
        setShowIframeHint(true);
        setLiveError('Browser security restricts local file auto-watching inside an embedded preview iframe.');
      } else if (msg === 'UNSUPPORTED_BROWSER') {
        setLiveError('This browser does not support File System Access auto-watching. Use Chrome/Edge in a standalone tab or connect a Cloud XLSX URL.');
      } else {
        setLiveError(msg);
      }
    } finally {
      setConnectingLocal(false);
    }
  };

  const handleConfirmPendingLiveWatch = async () => {
    if (!pendingLiveWatch) return;
    const chosen = pendingLiveWatch.syncAllSheets
      ? pendingLiveWatch.inspected.sheets.filter((s) => s.rows.length > 0).map((s) => s.name)
      : pendingLiveWatch.selectedSheets;
    if (chosen.length === 0) {
      setLiveError('Select at least one non-empty sheet to start live watch.');
      return;
    }

    setLiveError(null);
    setStartingLiveWatch(true);
    try {
      const conn = await connectLocalXlsxFromHandle({
        inspected: pendingLiveWatch.inspected,
        mode: uploadMode,
        intervalSeconds: localIntervalSec,
        selectedSheets: chosen,
        syncAllSheets: pendingLiveWatch.syncAllSheets,
        onDataUpdated: () => queryClient.invalidateQueries(),
      });
      const sheetCount = conn.selectedSheets?.length || 1;
      setUploadStatus(
        `Live watch active for "${conn.name}" (${conn.lastRowCount?.toLocaleString()} rows across ${sheetCount} sheet${sheetCount === 1 ? '' : 's'}).`
      );
      setPendingLiveWatch(null);
      queryClient.invalidateQueries();
    } catch (err) {
      setLiveError(err instanceof Error ? err.message : 'Failed to start live watch');
    } finally {
      setStartingLiveWatch(false);
    }
  };

  const handleSwitchConnectionSheetMode = async (conn: LiveXlsxConnection, targetValue: string) => {
    setLiveError(null);
    setSyncingConnId(conn.id);
    try {
      if (targetValue === '__ALL__') {
        await updateLiveConnectionSheets(conn.id, {
          syncAllSheets: true,
          onDataUpdated: () => queryClient.invalidateQueries(),
        });
      } else {
        await updateLiveConnectionSheets(conn.id, {
          selectedSheets: [targetValue],
          syncAllSheets: false,
          onDataUpdated: () => queryClient.invalidateQueries(),
        });
      }
      queryClient.invalidateQueries();
    } finally {
      setSyncingConnId(null);
    }
  };

  const handleManualLiveSync = async (conn: LiveXlsxConnection, sheetOverride?: string) => {
    setLiveError(null);
    setSyncingConnId(conn.id);
    try {
      if (conn.sourceType === 'local-file') {
        await syncLocalConnectionNow(conn.id, {
          force: true,
          sheetOverride,
          onDataUpdated: () => queryClient.invalidateQueries(),
        });
      } else {
        await syncCloudConnectionNow(conn.id, {
          force: true,
          sheetOverride,
          onDataUpdated: () => queryClient.invalidateQueries(),
        });
      }
      queryClient.invalidateQueries();
    } finally {
      setSyncingConnId(null);
    }
  };

  const handleToggleSheetOnConnection = async (conn: LiveXlsxConnection, sheetName: string) => {
    const currentSelected =
      conn.selectedSheets && conn.selectedSheets.length > 0
        ? conn.selectedSheets
        : conn.sheetName
          ? [conn.sheetName]
          : [];
    const isCurrentlyActive = currentSelected.includes(sheetName);
    const nextSelected = isCurrentlyActive
      ? currentSelected.filter((s) => s !== sheetName)
      : [...currentSelected, sheetName];

    if (nextSelected.length === 0) {
      setLiveError('At least one worksheet must remain active on a live connection.');
      return;
    }

    setLiveError(null);
    setSyncingConnId(conn.id);
    try {
      await updateLiveConnectionSheets(conn.id, {
        selectedSheets: nextSelected,
        syncAllSheets: false,
        onDataUpdated: () => queryClient.invalidateQueries(),
      });
      queryClient.invalidateQueries();
    } finally {
      setSyncingConnId(null);
    }
  };

  const handleToggleSyncAllSheets = async (conn: LiveXlsxConnection) => {
    setLiveError(null);
    setSyncingConnId(conn.id);
    try {
      const nextSyncAll = !conn.syncAllSheets;
      await updateLiveConnectionSheets(conn.id, {
        syncAllSheets: nextSyncAll,
        selectedSheets: nextSyncAll
          ? undefined
          : conn.selectedSheets && conn.selectedSheets.length > 0
            ? conn.selectedSheets
            : conn.sheetName
              ? [conn.sheetName]
              : undefined,
        onDataUpdated: () => queryClient.invalidateQueries(),
      });
      queryClient.invalidateQueries();
    } finally {
      setSyncingConnId(null);
    }
  };

  const handleToggleConnection = (connId: string) => {
    const next = liveConnections.map((c) =>
      c.id === connId
        ? { ...c, enabled: !c.enabled, status: !c.enabled ? ('watching' as const) : ('paused' as const) }
        : c
    );
    setLiveConnections(next);
    pushWorkspaceConfig({ liveConnections: next });
  };

  const handleRemoveConnection = async (connId: string) => {
    await removePersistedFileHandle(connId);
    const next = liveConnections.filter((c) => c.id !== connId);
    setLiveConnections(next);
    pushWorkspaceConfig({ liveConnections: next });
  };

  const handleFileChange = async (file: File | undefined) => {
    if (!file) return;
    setUploadError(null);
    setPendingWorkbook(null);
    try {
      const baseName = file.name.replace(/\.[^.]+$/, '') || 'Uploaded Dataset';
      if (file.name.toLowerCase().endsWith('.json')) {
        const text = await file.text();
        const parsed = JSON.parse(text);
        const rows = Array.isArray(parsed) ? parsed : [];
        if (!rows.length) {
          setUploadError('No rows detected in the selected JSON file.');
          return;
        }
        uploadMutation.mutate({
          datasetName: baseName,
          rows,
          mode: uploadMode,
        });
        return;
      }

      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const parsedSheets: PendingSheetInfo[] = (wb.SheetNames || []).map((name) => {
        const rawSheetRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(wb.Sheets[name]);
        const sheetRows = rawSheetRows.filter((r) =>
          Object.values(r).some((v) => v !== null && v !== undefined && String(v).trim() !== '')
        );
        const cols = sheetRows[0] ? Object.keys(sheetRows[0]).filter((k) => !k.startsWith('_')) : [];
        return {
          name,
          rows: sheetRows,
          columns: cols,
          selected: sheetRows.length > 0,
        };
      });

      const nonEmpty = parsedSheets.filter((s) => s.rows.length > 0);
      if (nonEmpty.length === 0) {
        setUploadError('No data rows detected in any worksheet.');
        return;
      }

      // Single-sheet workbook or CSV: import directly without extra step
      if (parsedSheets.length <= 1) {
        uploadMutation.mutate({
          datasetName: baseName,
          rows: nonEmpty[0].rows,
          mode: uploadMode,
          sheetName: nonEmpty[0].name,
        });
        return;
      }

      // Multi-sheet workbook: present inline worksheet selector
      setPendingWorkbook({
        fileName: file.name,
        baseName,
        sheets: parsedSheets,
        importStrategy: 'separate-models',
      });
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Unable to parse file');
    }
  };

  const handleImportSelectedSheets = async () => {
    if (!pendingWorkbook) return;
    const chosen = pendingWorkbook.sheets.filter((s) => s.selected && s.rows.length > 0);
    if (chosen.length === 0) {
      setUploadError('Select at least one non-empty worksheet to import.');
      return;
    }

    setUploadError(null);
    setImportingWorkbook(true);
    try {
      if (pendingWorkbook.importStrategy === 'combine-single') {
        const combinedRows = chosen.flatMap((s) =>
          s.rows.map((r) => (Object.prototype.hasOwnProperty.call(r, 'Worksheet') ? r : { Worksheet: s.name, ...r }))
        );
        await uploadMutation.mutateAsync({
          datasetName: pendingWorkbook.baseName,
          rows: combinedRows,
          mode: uploadMode,
          sheetName: chosen.map((s) => s.name).join(', ').slice(0, 60),
        });
        setPendingWorkbook(null);
        return;
      }

      const baseTs = Date.now();
      const createdModelIds: string[] = [];
      const createdColumns: SelectedColumnSpec[] = [];
      let totalRows = 0;
      let latestRevision: number | undefined;

      for (let idx = 0; idx < chosen.length; idx++) {
        const sheet = chosen[idx];
        const slug = sheet.name.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 20) || `s${idx}`;
        const modelId = `local-upload-${baseTs}-${idx}-${slug}`;
        const isFirstReplace = idx === 0 && uploadMode === 'replace';
        const displayName =
          chosen.length > 1 ? `${pendingWorkbook.baseName} · ${sheet.name}`.slice(0, 80) : pendingWorkbook.baseName;

        const res = await uploadDatasetFile({
          datasetName: displayName,
          rows: sheet.rows,
          mode: isFirstReplace ? 'replace' : 'upsert-model',
          targetModelId: isFirstReplace ? undefined : modelId,
          sheetName: sheet.name,
        });

        const finalModelId = res.modelId || modelId;
        createdModelIds.push(finalModelId);
        totalRows += sheet.rows.length;
        if (typeof res.revision === 'number') latestRevision = res.revision;

        (res.sourceColumns || []).forEach((sc, cIdx) => {
          createdColumns.push({
            id: `up-${finalModelId}-${cIdx}`,
            modelId: finalModelId,
            tableName: sheet.name,
            columnName: sc.name,
            alias: sc.name,
            dataType: sc.dataType,
            format: sc.dataType === 'number' ? 'number' : undefined,
          });
        });
      }

      setSelectedModels(
        uploadMode === 'append' ? Array.from(new Set([...selectedModels, ...createdModelIds])) : createdModelIds
      );
      setSelectedColumns(uploadMode === 'append' ? [...selectedColumns, ...createdColumns] : createdColumns);
      if (typeof latestRevision === 'number') {
        setWorkspaceMeta({ revision: latestRevision });
      }
      setUploadStatus(
        `Imported ${chosen.length} sheets from "${pendingWorkbook.fileName}" (${totalRows.toLocaleString()} total rows).`
      );
      setPendingWorkbook(null);
      queryClient.invalidateQueries();
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Failed to import worksheets');
    } finally {
      setImportingWorkbook(false);
    }
  };

  const models = modelsData?.models || [];
  const datasetStatus = modelsData?.datasetStatus;
  const hasAnyData = models.length > 0 || (datasetStatus?.rowCount ?? 0) > 0;

  const leftModelCols = useMemo(() => {
    const m = models.find((item) => item.id === newJoinLeftModel) || models[0];
    return m?.tables.flatMap((t) => t.columns.map((c) => c.name)) || ['FSN'];
  }, [models, newJoinLeftModel]);

  const rightModelCols = useMemo(() => {
    const m = models.find((item) => item.id === newJoinRightModel) || models[1] || models[0];
    return m?.tables.flatMap((t) => t.columns.map((c) => c.name)) || ['FSN'];
  }, [models, newJoinRightModel]);

  useEffect(() => {
    if (models.length >= 1 && !models.some((m) => m.id === newJoinLeftModel)) {
      setNewJoinLeftModel(models[0].id);
    }
    if (models.length >= 2 && !models.some((m) => m.id === newJoinRightModel)) {
      setNewJoinRightModel(models[1].id);
    } else if (models.length === 1 && !newJoinRightModel) {
      setNewJoinRightModel(models[0].id);
    }
  }, [models, newJoinLeftModel, newJoinRightModel]);

  useEffect(() => {
    if (leftModelCols.length > 0 && !leftModelCols.includes(newJoinLeftKey)) {
      setNewJoinLeftKey(leftModelCols[0]);
    }
  }, [leftModelCols, newJoinLeftKey]);

  useEffect(() => {
    if (rightModelCols.length > 0 && !rightModelCols.includes(newJoinRightKey)) {
      const common = rightModelCols.find((c) => c.toLowerCase() === newJoinLeftKey.toLowerCase());
      setNewJoinRightKey(common || rightModelCols[0]);
    }
  }, [rightModelCols, newJoinRightKey, newJoinLeftKey]);

  const toggleModelSelection = (id: string, hasAccess: boolean) => {
    if (!hasAccess) return;
    const next = selectedModels.includes(id)
      ? selectedModels.filter((m) => m !== id)
      : [...selectedModels, id];
    setSelectedModels(next);
    pushWorkspaceConfig({ selectedModels: next });
  };

  const toggleColumn = (spec: Omit<SelectedColumnSpec, 'id' | 'alias'>) => {
    const exists = selectedColumns.find(
      (c) => c.modelId === spec.modelId && c.columnName === spec.columnName
    );
    const next = exists
      ? selectedColumns.filter((c) => c.id !== exists.id)
      : [
          ...selectedColumns,
          {
            id: `col-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            alias: spec.columnName,
            ...spec,
          },
        ];
    setSelectedColumns(next);
    pushWorkspaceConfig({ selectedColumns: next });
  };

  const updateAlias = (id: string, alias: string) => {
    const next = selectedColumns.map((c) => (c.id === id ? { ...c, alias } : c));
    setSelectedColumns(next);
    pushWorkspaceConfig({ selectedColumns: next });
  };

  const handleDropReorder = (targetId: string) => {
    if (!dragColId || dragColId === targetId) return;
    const fromIdx = selectedColumns.findIndex((c) => c.id === dragColId);
    const toIdx = selectedColumns.findIndex((c) => c.id === targetId);
    if (fromIdx < 0 || toIdx < 0) return;
    const next = [...selectedColumns];
    const [moved] = next.splice(fromIdx, 1);
    next.splice(toIdx, 0, moved);
    setSelectedColumns(next);
    pushWorkspaceConfig({ selectedColumns: next });
    setDragColId(null);
  };

  const addJoin = () => {
    const leftModel = models.find((m) => m.id === newJoinLeftModel) || models[0];
    const rightModel = models.find((m) => m.id === newJoinRightModel) || models[1] || models[0];
    if (!leftModel || !rightModel) return;
    const leftTable = leftModel.tables[0]?.name || leftModel.name;
    const rightTable = rightModel.tables[0]?.name || rightModel.name;
    const primaryLeft = newJoinLeftKey || leftModelCols[0] || 'FSN';
    const primaryRight = newJoinRightKey || newJoinLeftKey || rightModelCols[0] || 'FSN';
    const allLeftKeys = [primaryLeft, ...extraJoinPairs.map((p) => p.leftKey).filter(Boolean)];
    const allRightKeys = [primaryRight, ...extraJoinPairs.map((p) => p.rightKey).filter(Boolean)];
    const newJoin: DatasetJoinSpec = {
      id: `join-${Date.now()}`,
      leftModelId: leftModel.id,
      leftTable,
      leftKey: primaryLeft,
      rightModelId: rightModel.id,
      rightTable,
      rightKey: primaryRight,
      leftKeys: allLeftKeys,
      rightKeys: allRightKeys,
      combineMode: newJoinCombineMode,
      joinType: newJoinType,
    };
    const next = [...joins, newJoin];
    setJoins(next);
    setExtraJoinPairs([]);
    pushWorkspaceConfig({ joins: next });
  };

  return (
    <div className="space-y-6">
      {/* Direct Data Connector Bar */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-slate-900 dark:text-white">
              Data Sources & Local Dataset Manager
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              {datasetStatus?.activeDatasetLabel || 'No dataset loaded'} · Connect Power BI Service or upload CSV, Excel (.xlsx), or JSON
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              value={uploadMode}
              onChange={(e) => setUploadMode(e.target.value as 'replace' | 'append')}
              className="h-9 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            >
              <option value="replace">Replace Active Dataset</option>
              <option value="append">Append to Dataset</option>
            </select>

            <input
              ref={fileInputRef}
              type="file"
              accept=".csv,.xlsx,.xls,.json"
              onChange={(e) => {
                handleFileChange(e.target.files?.[0]);
                e.target.value = '';
              }}
              className="hidden"
            />

            <button
              type="button"
              disabled={user?.role === 'Viewer'}
              onClick={() => setPowerBiModalOpen(true)}
              className="flex h-9 items-center gap-1.5 whitespace-nowrap bg-amber-600 px-3.5 text-xs font-medium text-white hover:bg-amber-700 disabled:opacity-50"
            >
              <Database className="h-3.5 w-3.5" />
              <span>From Power BI Service</span>
            </button>

            <button
              type="button"
              disabled={uploadMutation.isPending || user?.role === 'Viewer'}
              onClick={() => fileInputRef.current?.click()}
              className="flex h-9 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3.5 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
            >
              <Upload className="h-3.5 w-3.5" />
              <span>{uploadMutation.isPending ? 'Importing...' : 'Import CSV / Excel'}</span>
            </button>

            {hasAnyData && (
              <ClearDataButton
                label="Clear All Data"
                onCleared={() => {
                  setUploadError(null);
                  setUploadStatus('All datasets, models, and cached views cleared.');
                }}
              />
            )}
          </div>
        </div>

        {uploadStatus && (
          <div className="mt-3 border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-800 dark:border-emerald-900 dark:bg-emerald-950/30 dark:text-emerald-200">
            {uploadStatus}
          </div>
        )}
        {uploadError && (
          <div className="mt-3 border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800 dark:border-rose-900 dark:bg-rose-950/30 dark:text-rose-200">
            {uploadError}
          </div>
        )}

        {pendingWorkbook && (
          <div className="mt-4 border border-sky-200 bg-sky-50/60 p-4 text-xs dark:border-sky-900 dark:bg-sky-950/20">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-sky-200/80 pb-2.5 dark:border-sky-900">
              <div>
                <div className="font-semibold text-slate-900 dark:text-white">
                  Multiple Worksheets Detected in &ldquo;{pendingWorkbook.fileName}&rdquo;
                </div>
                <p className="text-[11px] text-slate-600 dark:text-slate-400">
                  Choose which sheets to import and whether to keep them as separate joinable models or stack into one table.
                </p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() =>
                    setPendingWorkbook({
                      ...pendingWorkbook,
                      sheets: pendingWorkbook.sheets.map((s) => ({ ...s, selected: s.rows.length > 0 })),
                    })
                  }
                  className="border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  Select All
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setPendingWorkbook({
                      ...pendingWorkbook,
                      sheets: pendingWorkbook.sheets.map((s) => ({ ...s, selected: false })),
                    })
                  }
                  className="border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  Clear
                </button>
                <select
                  value={pendingWorkbook.importStrategy}
                  onChange={(e) =>
                    setPendingWorkbook({
                      ...pendingWorkbook,
                      importStrategy: e.target.value as 'separate-models' | 'combine-single',
                    })
                  }
                  aria-label="Multi-sheet import strategy"
                  className="h-7 border border-slate-200 bg-white px-2 text-[11px] text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                >
                  <option value="separate-models">Separate Model per Sheet (Joinable)</option>
                  <option value="combine-single">Combine Selected Sheets into One Table</option>
                </select>
              </div>
            </div>

            <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-3">
              {pendingWorkbook.sheets.map((sheet, idx) => {
                const disabled = sheet.rows.length === 0;
                return (
                  <label
                    key={sheet.name}
                    className={`flex cursor-pointer items-start gap-2.5 border p-2.5 transition-colors ${
                      disabled
                        ? 'cursor-not-allowed border-slate-200 bg-slate-100/60 opacity-60 dark:border-slate-800 dark:bg-slate-900/40'
                        : sheet.selected
                          ? 'border-sky-500 bg-white dark:border-sky-500 dark:bg-slate-900'
                          : 'border-slate-200 bg-white/70 dark:border-slate-800 dark:bg-slate-950/60'
                    }`}
                  >
                    <input
                      type="checkbox"
                      disabled={disabled}
                      checked={sheet.selected}
                      onChange={() =>
                        setPendingWorkbook({
                          ...pendingWorkbook,
                          sheets: pendingWorkbook.sheets.map((item, i) =>
                            i === idx ? { ...item, selected: !item.selected } : item
                          ),
                        })
                      }
                      className="mt-0.5 h-3.5 w-3.5 accent-sky-600"
                    />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center justify-between gap-2">
                        <span className="truncate font-medium text-slate-900 dark:text-white">{sheet.name}</span>
                        <span className="shrink-0 font-mono text-[10px] text-slate-500">
                          {sheet.rows.length.toLocaleString('en-IN')} rows · {sheet.columns.length} cols
                        </span>
                      </div>
                      {sheet.columns.length > 0 ? (
                        <div className="mt-1 truncate font-mono text-[10px] text-slate-500 dark:text-slate-400">
                          {sheet.columns.slice(0, 5).join(', ')}
                          {sheet.columns.length > 5 ? ` +${sheet.columns.length - 5}` : ''}
                        </div>
                      ) : (
                        <div className="mt-1 text-[10px] text-slate-400">Empty worksheet</div>
                      )}
                    </div>
                  </label>
                );
              })}
            </div>

            <div className="mt-3 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                disabled={importingWorkbook}
                onClick={() => setPendingWorkbook(null)}
                className="h-8 border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={
                  importingWorkbook || pendingWorkbook.sheets.filter((s) => s.selected && s.rows.length > 0).length === 0
                }
                onClick={handleImportSelectedSheets}
                className="h-8 bg-sky-600 px-3.5 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
              >
                {importingWorkbook
                  ? 'Importing Worksheets...'
                  : `Import ${pendingWorkbook.sheets.filter((s) => s.selected && s.rows.length > 0).length} Selected Sheet(s)`}
              </button>
            </div>
          </div>
        )}
      </section>

      {/* Live Excel (.xlsx) Auto-Updating Connections */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
            <div>
              <h2 className="text-base font-semibold text-slate-900 dark:text-white">
                Live Excel (.xlsx) Connections
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Link a local Excel file or cloud spreadsheet URL so saved edits automatically sync across all users
              </p>
            </div>
          </div>

          <div className="flex border border-slate-200 bg-slate-100 p-0.5 text-xs dark:border-slate-700 dark:bg-slate-950">
            <button
              type="button"
              onClick={() => setLiveTab('local')}
              className={`px-3 py-1 font-medium transition-colors ${
                liveTab === 'local'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              Local .xlsx File Watch
            </button>
            <button
              type="button"
              onClick={() => setLiveTab('cloud')}
              className={`px-3 py-1 font-medium transition-colors ${
                liveTab === 'cloud'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              Cloud URL / Google Sheets
            </button>
          </div>
        </div>

        {liveTab === 'local' ? (
          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border border-slate-200 bg-slate-50 p-3.5 text-xs dark:border-slate-800 dark:bg-slate-950">
            <div className="space-y-1 text-slate-600 dark:text-slate-300">
              <div className="font-medium text-slate-900 dark:text-white">
                Automatic Desktop Excel Save Detection
              </div>
              <p className="text-[11px] text-slate-500 dark:text-slate-400">
                Select your <span className="font-mono">.xlsx</span> / <span className="font-mono">.csv</span> file once; every saved edit across all sheets automatically re-ingests updated rows.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              <label className="flex cursor-pointer items-center gap-1.5 border border-slate-200 bg-white px-2.5 py-2 text-[11px] text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200">
                <input
                  type="checkbox"
                  checked={localSyncAllSheets}
                  onChange={(e) => setLocalSyncAllSheets(e.target.checked)}
                  className="h-3.5 w-3.5 accent-emerald-600"
                />
                <span>Watch all sheets</span>
              </label>

              <select
                value={localIntervalSec}
                onChange={(e) => setLocalIntervalSec(Number(e.target.value))}
                aria-label="Local file watch interval"
                className="h-9 border border-slate-200 bg-white px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
              >
                <option value={2}>Check every 2s</option>
                <option value={5}>Check every 5s</option>
                <option value={15}>Check every 15s</option>
                <option value={30}>Check every 30s</option>
              </select>

              <button
                type="button"
                disabled={connectingLocal || user?.role === 'Viewer' || !isLocalFileWatcherSupported()}
                onClick={handleLinkLocalXlsx}
                className="flex h-9 items-center gap-1.5 whitespace-nowrap bg-emerald-600 px-3.5 text-xs font-medium text-white hover:bg-emerald-700 disabled:opacity-50"
              >
                <RefreshCw className={`h-3.5 w-3.5 ${connectingLocal ? 'animate-spin' : ''}`} />
                <span>{connectingLocal ? 'Linking...' : 'Link Local .xlsx (Live Watch)'}</span>
              </button>
            </div>
          </div>
        ) : (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!cloudUrl.trim() || connectCloudMutation.isPending) return;
              connectCloudMutation.mutate();
            }}
            className="mt-4 grid grid-cols-1 gap-2.5 border border-slate-200 bg-slate-50 p-3.5 text-xs md:grid-cols-12 dark:border-slate-800 dark:bg-slate-950"
          >
            <input
              type="text"
              value={cloudConnName}
              onChange={(e) => setCloudConnName(e.target.value)}
              placeholder="Connection name (optional)..."
              className="h-9 border border-slate-200 bg-white px-3 text-xs text-slate-900 md:col-span-3 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
            <input
              type="url"
              required
              value={cloudUrl}
              onChange={(e) => setCloudUrl(e.target.value)}
              placeholder="https://... (.xlsx, OneDrive/SharePoint, or Google Sheets link)"
              className="h-9 border border-slate-200 bg-white px-3 text-xs text-slate-900 md:col-span-4 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
            <input
              type="text"
              value={cloudSheet}
              onChange={(e) => setCloudSheet(e.target.value)}
              placeholder="Sheets (blank = all, or Sales, Returns)"
              className="h-9 border border-slate-200 bg-white px-3 text-xs text-slate-900 md:col-span-2 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
            <select
              value={cloudIntervalSec}
              onChange={(e) => setCloudIntervalSec(Number(e.target.value))}
              aria-label="Cloud refresh interval"
              className="h-9 border border-slate-200 bg-white px-2 text-xs text-slate-900 md:col-span-1 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            >
              <option value={15}>15s</option>
              <option value={30}>30s</option>
              <option value={60}>1m</option>
              <option value={300}>5m</option>
            </select>
            <button
              type="submit"
              disabled={!cloudUrl.trim() || connectCloudMutation.isPending || user?.role === 'Viewer'}
              className="flex h-9 items-center justify-center gap-1.5 whitespace-nowrap bg-emerald-600 px-3 text-xs font-medium text-white hover:bg-emerald-700 disabled:opacity-50 md:col-span-2"
            >
              <Link2 className="h-3.5 w-3.5" />
              <span>{connectCloudMutation.isPending ? 'Connecting...' : 'Connect Live URL'}</span>
            </button>
          </form>
        )}

        {(liveError || showIframeHint) && (
          <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border border-amber-200 bg-amber-50 px-3 py-2.5 text-xs text-amber-900 dark:border-amber-900 dark:bg-amber-950/30 dark:text-amber-200">
            <span>
              {liveError || 'Local file watching requires a top-level browser tab.'}
              {(showIframeHint || isRunningInsideIframe()) && ' Open in a standalone tab for zero-click local .xlsx watch, or switch to Cloud URL.'}
            </span>
            {(showIframeHint || isRunningInsideIframe()) && typeof window !== 'undefined' && (
              <a
                href={window.location.href}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1 bg-amber-600 px-2.5 py-1 text-[11px] font-medium text-white hover:bg-amber-700"
              >
                <ExternalLink className="h-3 w-3" />
                <span>Open Standalone Tab</span>
              </a>
            )}
          </div>
        )}

        {pendingLiveWatch && (
          <div className="mt-4 border border-emerald-200 bg-emerald-50/50 p-4 text-xs dark:border-emerald-900 dark:bg-emerald-950/20">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-emerald-200/80 pb-2.5 dark:border-emerald-900">
              <div>
                <div className="font-semibold text-slate-900 dark:text-white">
                  Select Worksheet(s) to Live-Watch in &ldquo;{pendingLiveWatch.inspected.fileName}&rdquo;
                </div>
                <p className="text-[11px] text-slate-600 dark:text-slate-400">
                  Pick a single sheet, multiple sheets, or all sheets. You can switch to any other sheet later in one click.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <label className="flex cursor-pointer items-center gap-1.5 border border-slate-200 bg-white px-2.5 py-1 text-[11px] text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200">
                  <input
                    type="checkbox"
                    checked={pendingLiveWatch.syncAllSheets}
                    onChange={(e) => {
                      const checked = e.target.checked;
                      const nonEmptyNames = pendingLiveWatch.inspected.sheets
                        .filter((s) => s.rows.length > 0)
                        .map((s) => s.name);
                      setPendingLiveWatch({
                        ...pendingLiveWatch,
                        syncAllSheets: checked,
                        selectedSheets: checked ? nonEmptyNames : pendingLiveWatch.selectedSheets,
                      });
                    }}
                    className="h-3.5 w-3.5 accent-emerald-600"
                  />
                  <span>All Sheets (auto)</span>
                </label>
                <button
                  type="button"
                  onClick={() =>
                    setPendingLiveWatch({
                      ...pendingLiveWatch,
                      syncAllSheets: false,
                      selectedSheets: pendingLiveWatch.inspected.sheets
                        .filter((s) => s.rows.length > 0)
                        .map((s) => s.name),
                    })
                  }
                  className="border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  Select All
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const firstNonEmpty = pendingLiveWatch.inspected.sheets.find((s) => s.rows.length > 0);
                    setPendingLiveWatch({
                      ...pendingLiveWatch,
                      syncAllSheets: false,
                      selectedSheets: firstNonEmpty ? [firstNonEmpty.name] : [],
                    });
                  }}
                  className="border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  First Sheet Only
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setPendingLiveWatch({
                      ...pendingLiveWatch,
                      syncAllSheets: false,
                      selectedSheets: [],
                    })
                  }
                  className="border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  Clear
                </button>
              </div>
            </div>

            <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-3">
              {pendingLiveWatch.inspected.sheets.map((sheet) => {
                const disabled = sheet.rows.length === 0;
                const checked = pendingLiveWatch.syncAllSheets
                  ? !disabled
                  : pendingLiveWatch.selectedSheets.includes(sheet.name);
                return (
                  <label
                    key={sheet.name}
                    className={`flex cursor-pointer items-start gap-2.5 border p-2.5 transition-colors ${
                      disabled
                        ? 'cursor-not-allowed border-slate-200 bg-slate-100/60 opacity-60 dark:border-slate-800 dark:bg-slate-900/40'
                        : checked
                          ? 'border-emerald-500 bg-white dark:border-emerald-500 dark:bg-slate-900'
                          : 'border-slate-200 bg-white/70 dark:border-slate-800 dark:bg-slate-950/60'
                    }`}
                  >
                    <input
                      type="checkbox"
                      disabled={disabled}
                      checked={checked}
                      onChange={() => {
                        const next = checked
                          ? pendingLiveWatch.selectedSheets.filter((s) => s !== sheet.name)
                          : [...pendingLiveWatch.selectedSheets, sheet.name];
                        setPendingLiveWatch({
                          ...pendingLiveWatch,
                          syncAllSheets: false,
                          selectedSheets: next,
                        });
                      }}
                      className="mt-0.5 h-3.5 w-3.5 accent-emerald-600"
                    />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center justify-between gap-2">
                        <span className="truncate font-medium text-slate-900 dark:text-white">{sheet.name}</span>
                        <span className="shrink-0 font-mono text-[10px] text-slate-500">
                          {sheet.rows.length.toLocaleString('en-IN')} rows · {sheet.columns.length} cols
                        </span>
                      </div>
                      {sheet.columns.length > 0 ? (
                        <div className="mt-1 truncate font-mono text-[10px] text-slate-500 dark:text-slate-400">
                          {sheet.columns.slice(0, 5).join(', ')}
                          {sheet.columns.length > 5 ? ` +${sheet.columns.length - 5}` : ''}
                        </div>
                      ) : (
                        <div className="mt-1 text-[10px] text-slate-400">Empty worksheet</div>
                      )}
                    </div>
                  </label>
                );
              })}
            </div>

            <div className="mt-3 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                disabled={startingLiveWatch}
                onClick={() => setPendingLiveWatch(null)}
                className="h-8 border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={
                  startingLiveWatch ||
                  (!pendingLiveWatch.syncAllSheets && pendingLiveWatch.selectedSheets.length === 0)
                }
                onClick={handleConfirmPendingLiveWatch}
                className="h-8 bg-emerald-600 px-3.5 text-xs font-medium text-white hover:bg-emerald-700 disabled:opacity-50"
              >
                {startingLiveWatch
                  ? 'Starting Live Watch...'
                  : `Start Live Watch (${
                      pendingLiveWatch.syncAllSheets
                        ? pendingLiveWatch.inspected.sheets.filter((s) => s.rows.length > 0).length
                        : pendingLiveWatch.selectedSheets.length
                    } Sheet${
                      (pendingLiveWatch.syncAllSheets
                        ? pendingLiveWatch.inspected.sheets.filter((s) => s.rows.length > 0).length
                        : pendingLiveWatch.selectedSheets.length) === 1
                        ? ''
                        : 's'
                    })`}
              </button>
            </div>
          </div>
        )}

        {liveConnections.length > 0 && (
          <div className="mt-4 space-y-2">
            {liveConnections.map((conn) => {
              const isBusy = syncingConnId === conn.id || conn.status === 'syncing';
              return (
                <div
                  key={conn.id}
                  className="flex flex-col justify-between gap-3 border border-slate-200 p-3.5 text-xs md:flex-row md:items-center dark:border-slate-800"
                >
                  <div className="min-w-0 space-y-1">
                    <div className="flex flex-wrap items-center gap-2">
                      <span
                        className={`inline-block h-2 w-2 rounded-full ${
                          !conn.enabled || conn.status === 'paused'
                            ? 'bg-slate-400'
                            : conn.status === 'error'
                              ? 'bg-rose-500'
                              : conn.status === 'needs-permission'
                                ? 'bg-amber-500'
                                : 'bg-emerald-500'
                        }`}
                      />
                      <span className="font-semibold text-slate-900 dark:text-white">{conn.name}</span>
                      <span className="border border-slate-200 bg-slate-50 px-1.5 py-0.5 font-mono text-[10px] text-slate-600 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300">
                        {conn.sourceType === 'local-file' ? 'Local File Watch' : 'Cloud URL'}
                      </span>
                      <span className="font-mono text-[11px] text-slate-500">
                        Every {conn.intervalSeconds}s · {conn.lastRowCount?.toLocaleString('en-IN') ?? 0} rows
                      </span>
                    </div>

                    <div className="space-y-1.5 text-[11px] text-slate-500 dark:text-slate-400">
                      <div className="flex flex-wrap items-center gap-3">
                        {conn.availableSheets && conn.availableSheets.length > 1 ? (
                          <label className="flex items-center gap-1.5">
                            <span>Active Sheet:</span>
                            <select
                              disabled={isBusy || user?.role === 'Viewer'}
                              value={
                                conn.syncAllSheets || (conn.selectedSheets?.length ?? 0) > 1
                                  ? '__ALL__'
                                  : conn.selectedSheets?.[0] || conn.sheetName || conn.availableSheets[0]
                              }
                              onChange={(e) => handleSwitchConnectionSheetMode(conn, e.target.value)}
                              aria-label={`Switch active worksheet for ${conn.name}`}
                              className="h-6 border border-slate-200 bg-slate-50 px-1.5 font-mono text-[11px] text-slate-800 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200"
                            >
                              <option value="__ALL__">
                                All / Multiple ({conn.selectedSheets?.length || 1} of {conn.availableSheets.length})
                              </option>
                              {conn.availableSheets.map((s) => (
                                <option key={s} value={s}>
                                  Switch to: {s}
                                </option>
                              ))}
                            </select>
                          </label>
                        ) : (
                          <span>Sheet: {conn.sheetName || 'Sheet1'}</span>
                        )}
                        {conn.lastSyncedAt && (
                          <span>Last synced: {new Date(conn.lastSyncedAt).toLocaleTimeString()}</span>
                        )}
                        {conn.lastError && <span className="text-rose-600 dark:text-rose-400">{conn.lastError}</span>}
                      </div>

                      {conn.availableSheets && conn.availableSheets.length > 1 && (
                        <div className="flex flex-wrap items-center gap-1.5 pt-0.5">
                          <span className="text-[10px] text-slate-400">Watch multi-sheet:</span>
                          <button
                            type="button"
                            disabled={isBusy || user?.role === 'Viewer'}
                            onClick={() => handleToggleSyncAllSheets(conn)}
                            className={`border px-2 py-0.5 text-[10px] font-medium transition-colors ${
                              conn.syncAllSheets
                                ? 'border-emerald-600 bg-emerald-600 text-white'
                                : 'border-slate-200 bg-white text-slate-600 hover:border-slate-300 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300'
                            }`}
                          >
                            All Sheets
                          </button>
                          {conn.availableSheets.map((s) => {
                            const activeSheets =
                              conn.selectedSheets && conn.selectedSheets.length > 0
                                ? conn.selectedSheets
                                : conn.sheetName
                                  ? [conn.sheetName]
                                  : [];
                            const active = activeSheets.includes(s);
                            const rowCount = conn.sheetRowCounts?.[s];
                            return (
                              <button
                                key={s}
                                type="button"
                                disabled={isBusy || user?.role === 'Viewer'}
                                onClick={() => handleToggleSheetOnConnection(conn, s)}
                                className={`border px-2 py-0.5 font-mono text-[10px] transition-colors ${
                                  active
                                    ? 'border-sky-600 bg-sky-50 text-sky-800 dark:border-sky-500 dark:bg-sky-950/40 dark:text-sky-200'
                                    : 'border-slate-200 bg-slate-50 text-slate-500 hover:border-slate-300 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-400'
                                }`}
                              >
                                {active ? '✓ ' : ''}
                                {s}
                                {typeof rowCount === 'number' ? ` (${rowCount.toLocaleString('en-IN')})` : ''}
                              </button>
                            );
                          })}
                        </div>
                      )}
                    </div>
                  </div>

                  <div className="flex shrink-0 flex-wrap items-center gap-1.5">
                    {conn.sourceType === 'local-file' && conn.status === 'needs-permission' && (
                      <button
                        type="button"
                        onClick={() =>
                          reconnectLocalXlsxFile(conn.id, () => queryClient.invalidateQueries())
                        }
                        className="h-8 bg-amber-600 px-2.5 text-[11px] font-medium text-white hover:bg-amber-700"
                      >
                        Resume File Access
                      </button>
                    )}

                    <button
                      type="button"
                      disabled={isBusy || user?.role === 'Viewer'}
                      onClick={() => handleManualLiveSync(conn)}
                      className="flex h-8 items-center gap-1 border border-slate-200 px-2.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                    >
                      <RefreshCw className={`h-3 w-3 ${isBusy ? 'animate-spin' : ''}`} />
                      <span>Sync Now</span>
                    </button>

                    <button
                      type="button"
                      disabled={user?.role === 'Viewer'}
                      onClick={() => handleToggleConnection(conn.id)}
                      className="flex h-8 items-center gap-1 border border-slate-200 px-2.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                    >
                      {conn.enabled ? <Pause className="h-3 w-3" /> : <Play className="h-3 w-3" />}
                      <span>{conn.enabled ? 'Pause' : 'Resume'}</span>
                    </button>

                    {user?.role !== 'Viewer' && (
                      <button
                        type="button"
                        onClick={() => handleRemoveConnection(conn.id)}
                        aria-label={`Disconnect ${conn.name}`}
                        className="flex h-8 items-center border border-slate-200 px-2 text-slate-400 hover:text-rose-600 dark:border-slate-700"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </section>

      {/* Connected Semantic Models */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div>
            <h2 className="text-base font-semibold text-slate-900 dark:text-white">Connected Semantic Models</h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Select models to inspect columns and project fields, or click Remove to purge a specific dataset
            </p>
          </div>
          <span className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
            {selectedModels.length} of {models.length} models active
          </span>
        </div>

        {models.length === 0 ? (
          <div className="mt-4 border border-dashed border-slate-200 bg-slate-50/70 p-8 text-center text-xs text-slate-500 dark:border-slate-800 dark:bg-slate-950/50 dark:text-slate-400">
            No semantic models loaded. Use <span className="font-medium text-slate-700 dark:text-slate-200">From Power BI Service</span> or <span className="font-medium text-slate-700 dark:text-slate-200">Import CSV / Excel</span> above to connect your data.
          </div>
        ) : (
          <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-4">
            {models.map((model) => {
              const active = selectedModels.includes(model.id);
              return (
                <div
                  key={model.id}
                  onClick={() => toggleModelSelection(model.id, model.hasAccess)}
                  className={`cursor-pointer border p-4 transition-colors ${
                    !model.hasAccess
                      ? 'cursor-not-allowed border-slate-200 bg-slate-50 opacity-60 dark:border-slate-800 dark:bg-slate-950'
                      : active
                        ? 'border-sky-600 bg-sky-50/40 dark:border-sky-500 dark:bg-sky-950/20'
                        : 'border-slate-200 bg-white hover:border-slate-300 dark:border-slate-800 dark:bg-slate-900 dark:hover:border-slate-700'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="flex min-w-0 items-center gap-2">
                      <Database className="h-4 w-4 shrink-0 text-sky-600" />
                      <h3 className="truncate text-sm font-semibold text-slate-900 dark:text-white">{model.name}</h3>
                    </div>
                    <div className="flex shrink-0 items-center gap-1.5">
                      {!model.hasAccess ? (
                        <Lock className="h-4 w-4 text-rose-500" />
                      ) : active ? (
                        <Check className="h-4 w-4 text-sky-600" />
                      ) : null}
                      {user?.role !== 'Viewer' && (
                        <button
                          type="button"
                          title={`Remove ${model.name}`}
                          onClick={(e) => {
                            e.stopPropagation();
                            removeModelMutation.mutate(model.id);
                          }}
                          className="p-1 text-slate-400 hover:text-rose-600"
                          aria-label={`Remove ${model.name}`}
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      )}
                    </div>
                  </div>
                  <p className="mt-2 line-clamp-2 text-xs text-slate-600 dark:text-slate-400">{model.description}</p>
                  <div className="mt-3 text-[11px] text-slate-500 tabular-nums dark:text-slate-400">
                    {model.estimatedRows.toLocaleString('en-IN')} rows · {model.refreshStatus} · {model.tables[0]?.columns.length ?? 0} cols
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </section>

      {/* Drag & Drop Column Selector & Join Builder */}
      <div className="grid grid-cols-1 gap-6 xl:grid-cols-12">
        {/* Left: Schema Explorer */}
        <section className="border border-slate-200 bg-white p-5 xl:col-span-5 dark:border-slate-800 dark:bg-slate-900">
          <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Dynamic Schema & Column Selector</h3>
          <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
            Click columns to include or exclude them from your projected view and DAX query
          </p>

          <div className="mt-4 max-h-[420px] space-y-4 overflow-y-auto pr-1">
            {models.filter((m) => selectedModels.includes(m.id) && m.hasAccess).length === 0 ? (
              <div className="border border-dashed border-slate-200 p-6 text-center text-xs text-slate-500 dark:border-slate-800 dark:text-slate-400">
                Select or import a dataset above to explore its columns.
              </div>
            ) : (
              models
                .filter((m) => selectedModels.includes(m.id) && m.hasAccess)
                .map((model) => (
                  <div key={model.id} className="border border-slate-200 p-3 dark:border-slate-800">
                    <div className="flex items-center justify-between text-xs font-semibold text-slate-800 dark:text-slate-200">
                      <span>{model.name}</span>
                      <span className="font-mono text-[11px] font-normal text-slate-500">
                        {model.tables[0]?.measures.length ?? 0} measures
                      </span>
                    </div>
                    <div className="mt-2 flex flex-wrap gap-1.5">
                      {model.tables.flatMap((tbl) =>
                        tbl.columns.map((col) => {
                          const isPicked = selectedColumns.some(
                            (sc) => sc.modelId === model.id && sc.columnName === col.name
                          );
                          return (
                            <button
                              key={`${model.id}-${col.name}`}
                              type="button"
                              onClick={() =>
                                toggleColumn({
                                  modelId: model.id,
                                  tableName: tbl.name,
                                  columnName: col.name,
                                  dataType: col.dataType,
                                  format: col.format,
                                })
                              }
                              className={`whitespace-nowrap border px-2 py-1 text-xs transition-colors ${
                                isPicked
                                  ? 'border-sky-600 bg-sky-600 text-white'
                                  : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300'
                              }`}
                            >
                              {col.name}
                            </button>
                          );
                        })
                      )}
                    </div>
                  </div>
                ))
            )}
          </div>
        </section>

        {/* Right: Projected Columns & Joins */}
        <section className="space-y-6 xl:col-span-7">
          <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Projected Dataset View & Aliases</h3>
                <p className="text-xs text-slate-500 dark:text-slate-400">Drag rows to reorder output columns or rename aliases inline</p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {selectedColumns.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedColumns([]);
                      pushWorkspaceConfig({ selectedColumns: [] });
                    }}
                    className="h-8 border border-slate-200 px-2.5 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                  >
                    Clear Columns
                  </button>
                )}
                <input
                  type="text"
                  value={viewName}
                  onChange={(e) => setViewName(e.target.value)}
                  placeholder="View name..."
                  className="h-8 w-44 border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                />
                <button
                  type="button"
                  onClick={() => saveViewMutation.mutate()}
                  disabled={saveViewMutation.isPending || selectedColumns.length === 0}
                  className="flex h-8 items-center gap-1 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
                >
                  <Save className="h-3.5 w-3.5" />
                  <span>{saveViewMutation.isPending ? 'Saving...' : 'Save View'}</span>
                </button>
              </div>
            </div>

            {viewsData?.views && viewsData.views.length > 0 && (
              <div className="mt-3 flex flex-wrap items-center gap-2 text-xs text-slate-600 dark:text-slate-400">
                <span>Saved Views:</span>
                {viewsData.views.map((v) => (
                  <div
                    key={v.id}
                    className="inline-flex items-center border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-950"
                  >
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedModels(v.selectedModels);
                        setSelectedColumns(v.columns);
                        setJoins(v.joins);
                        setViewName(v.name);
                        pushWorkspaceConfig({
                          selectedModels: v.selectedModels,
                          selectedColumns: v.columns,
                          joins: v.joins,
                        });
                      }}
                      className="px-2.5 py-1 text-xs font-medium text-slate-700 hover:text-sky-600 dark:text-slate-200"
                    >
                      {v.name}
                    </button>
                    <button
                      type="button"
                      onClick={() => deleteViewMutation.mutate(v.id)}
                      className="border-l border-slate-200 px-1.5 py-1 text-slate-400 hover:text-rose-600 dark:border-slate-700"
                      aria-label={`Delete view ${v.name}`}
                    >
                      <X className="h-3 w-3" />
                    </button>
                  </div>
                ))}
              </div>
            )}

            <div className="mt-3 max-h-56 overflow-y-auto border border-slate-200 dark:border-slate-800">
              {selectedColumns.length === 0 ? (
                <div className="p-6 text-center text-xs text-slate-500">No projected columns selected yet.</div>
              ) : (
                <table className="w-full text-left text-xs">
                  <thead className="border-b border-slate-200 bg-slate-50 text-slate-500 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-400">
                    <tr>
                      <th className="px-3 py-2 font-medium">Source Table</th>
                      <th className="px-3 py-2 font-medium">Column</th>
                      <th className="px-3 py-2 font-medium">Output Alias</th>
                      <th className="px-3 py-2 font-medium">Type</th>
                      <th className="px-3 py-2 text-right font-medium">Remove</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {selectedColumns.map((col) => (
                      <tr
                        key={col.id}
                        draggable
                        onDragStart={() => setDragColId(col.id)}
                        onDragOver={(e) => e.preventDefault()}
                        onDrop={() => handleDropReorder(col.id)}
                        className="cursor-move hover:bg-slate-50 dark:hover:bg-slate-800/50"
                      >
                        <td className="px-3 py-1.5 text-slate-500 dark:text-slate-400">{col.tableName}</td>
                        <td className="px-3 py-1.5 font-mono text-slate-800 dark:text-slate-200">{col.columnName}</td>
                        <td className="px-3 py-1.5">
                          <input
                            type="text"
                            value={col.alias}
                            onChange={(e) => updateAlias(col.id, e.target.value)}
                            className="h-7 w-full border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                          />
                        </td>
                        <td className="px-3 py-1.5 font-mono text-slate-500">{col.dataType}</td>
                        <td className="px-3 py-1.5 text-right">
                          <button
                            type="button"
                            onClick={() => {
                              const next = selectedColumns.filter((c) => c.id !== col.id);
                              setSelectedColumns(next);
                              pushWorkspaceConfig({ selectedColumns: next });
                            }}
                            className="text-slate-400 hover:text-rose-600"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>

          {/* Cross-Model Join Builder */}
          <div className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <GitMerge className="h-4 w-4 text-sky-600" />
                <div>
                  <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Dataset Join Topology</h3>
                  <p className="text-[11px] text-slate-500 dark:text-slate-400">
                    Executed live across uploaded models in Formula & Grid and DAX preview
                  </p>
                </div>
              </div>
              {joins.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setJoins([]);
                    pushWorkspaceConfig({ joins: [] });
                  }}
                  className="h-8 border border-slate-200 px-2.5 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                >
                  Clear Joins
                </button>
              )}
            </div>

            <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-6">
              <select
                value={newJoinLeftModel}
                onChange={(e) => setNewJoinLeftModel(e.target.value)}
                disabled={models.length === 0}
                aria-label="Left model"
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                {models.map((m) => (
                  <option key={m.id} value={m.id}>{m.name}</option>
                ))}
              </select>
              <select
                value={newJoinLeftKey}
                onChange={(e) => setNewJoinLeftKey(e.target.value)}
                disabled={models.length === 0}
                aria-label="Left join key"
                className="h-8 border border-slate-200 bg-slate-50 px-2 font-mono text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                {leftModelCols.map((c) => (
                  <option key={c} value={c}>{c}</option>
                ))}
              </select>
              <select
                value={newJoinType}
                onChange={(e) => setNewJoinType(e.target.value as JoinType)}
                aria-label="Join type"
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                <option value="INNER">INNER JOIN</option>
                <option value="LEFT">LEFT JOIN</option>
                <option value="RIGHT">RIGHT JOIN</option>
                <option value="FULL">FULL OUTER</option>
              </select>
              <select
                value={newJoinRightModel}
                onChange={(e) => setNewJoinRightModel(e.target.value)}
                disabled={models.length === 0}
                aria-label="Right model"
                className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                {models.map((m) => (
                  <option key={m.id} value={m.id}>{m.name}</option>
                ))}
              </select>
              <select
                value={newJoinRightKey}
                onChange={(e) => setNewJoinRightKey(e.target.value)}
                disabled={models.length === 0}
                aria-label="Right join key"
                className="h-8 border border-slate-200 bg-slate-50 px-2 font-mono text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              >
                {rightModelCols.map((c) => (
                  <option key={c} value={c}>{c}</option>
                ))}
              </select>
              <button
                type="button"
                disabled={models.length === 0}
                onClick={addJoin}
                className="flex h-8 items-center justify-center gap-1 whitespace-nowrap bg-sky-600 px-2.5 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Add Join</span>
              </button>
            </div>

            <div className="mt-2 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <select
                  value={newJoinCombineMode}
                  onChange={(e) => setNewJoinCombineMode(e.target.value as 'aggregate' | 'row')}
                  aria-label="Combine aggregation mode"
                  className="h-7 border border-slate-200 bg-slate-50 px-2 text-[11px] text-slate-800 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200"
                >
                  <option value="aggregate">Aggregate Sums by Keys (No Duplicates)</option>
                  <option value="row">Row-by-Row Match</option>
                </select>
                <button
                  type="button"
                  disabled={models.length === 0 || leftModelCols.length === 0 || rightModelCols.length === 0}
                  onClick={() =>
                    setExtraJoinPairs((prev) => [
                      ...prev,
                      { leftKey: leftModelCols[0] || 'brand', rightKey: rightModelCols[0] || 'brand' },
                    ])
                  }
                  className="flex h-7 items-center gap-1 border border-slate-200 px-2 text-[11px] font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                >
                  <Plus className="h-3 w-3" />
                  <span>Add Key Pair</span>
                </button>
              </div>
              <span className="text-[11px] text-slate-400">
                Use multiple keys (e.g. analytic_vertical + brand) to combine Loss &amp; Sales accurately
              </span>
            </div>

            {extraJoinPairs.length > 0 && (
              <div className="mt-2 space-y-1.5">
                {extraJoinPairs.map((pair, idx) => (
                  <div key={idx} className="flex items-center gap-2">
                    <span className="font-mono text-[11px] text-slate-500">AND</span>
                    <select
                      value={pair.leftKey}
                      onChange={(e) =>
                        setExtraJoinPairs((prev) =>
                          prev.map((p, i) => (i === idx ? { ...p, leftKey: e.target.value } : p))
                        )
                      }
                      className="h-7 flex-1 border border-slate-200 bg-slate-50 px-2 font-mono text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                    >
                      {leftModelCols.map((c) => (
                        <option key={c} value={c}>{c}</option>
                      ))}
                    </select>
                    <span className="font-mono text-xs text-slate-400">=</span>
                    <select
                      value={pair.rightKey}
                      onChange={(e) =>
                        setExtraJoinPairs((prev) =>
                          prev.map((p, i) => (i === idx ? { ...p, rightKey: e.target.value } : p))
                        )
                      }
                      className="h-7 flex-1 border border-slate-200 bg-slate-50 px-2 font-mono text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                    >
                      {rightModelCols.map((c) => (
                        <option key={c} value={c}>{c}</option>
                      ))}
                    </select>
                    <button
                      type="button"
                      onClick={() => setExtraJoinPairs((prev) => prev.filter((_, i) => i !== idx))}
                      className="text-slate-400 hover:text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            )}

            <div className="mt-3 space-y-2">
              {joins.length === 0 ? (
                <div className="border border-dashed border-slate-200 p-4 text-center text-xs text-slate-500 dark:border-slate-800">
                  No joins configured. Append a second dataset and join on one or more shared keys (e.g. analytic_vertical + brand).
                </div>
              ) : (
                joins.map((j) => {
                  const lk = j.leftKeys?.length ? j.leftKeys : [j.leftKey];
                  const rk = j.rightKeys?.length ? j.rightKeys : [j.rightKey];
                  const pairText = lk.map((k, idx) => `${k} = ${rk[idx] ?? rk[0] ?? k}`).join(' AND ');
                  return (
                    <div
                      key={j.id}
                      className="flex items-center justify-between border border-slate-200 bg-slate-50 px-3 py-2 text-xs dark:border-slate-800 dark:bg-slate-950"
                    >
                      <div className="font-mono text-slate-700 dark:text-slate-300">
                        <span>{j.leftTable}</span>
                        <span className="mx-2 font-semibold text-sky-600">{j.joinType} JOIN</span>
                        <span>{j.rightTable}</span>
                        <span className="ml-2 text-slate-500">ON ({pairText})</span>
                        {j.combineMode === 'aggregate' && (
                          <span className="ml-2 text-[10px] font-semibold text-teal-600 dark:text-teal-400">[AGGREGATE]</span>
                        )}
                      </div>
                      <button
                        type="button"
                        onClick={() => {
                          const next = joins.filter((item) => item.id !== j.id);
                          setJoins(next);
                          pushWorkspaceConfig({ joins: next });
                        }}
                        className="text-slate-400 hover:text-rose-600"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  );
                })
              )}
            </div>
          </div>
        </section>
      </div>

      {/* Automatic DAX Generator */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Auto-Generated Power BI DAX Query</h3>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Synchronized with projected columns and active filters
            </p>
          </div>
          <button
            type="button"
            onClick={() => executeMutation.mutate()}
            disabled={executeMutation.isPending || models.length === 0}
            className="flex h-9 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-4 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-60"
          >
            <Play className="h-3.5 w-3.5" />
            <span>{executeMutation.isPending ? 'Executing...' : 'Execute DAX Query'}</span>
          </button>
        </div>

        <textarea
          value={daxQuery}
          onChange={(e) => setDaxQuery(e.target.value)}
          rows={7}
          spellCheck={false}
          className="mt-3 w-full border border-slate-200 bg-slate-950 p-3.5 font-mono text-xs leading-relaxed text-sky-200 outline-none focus:border-sky-500 dark:border-slate-700"
        />

        {executeMutation.error && (
          <div className="mt-3 border border-rose-300 bg-rose-50 px-3 py-2 text-xs text-rose-800 dark:border-rose-800 dark:bg-rose-950/40 dark:text-rose-200">
            {executeMutation.error instanceof Error ? executeMutation.error.message : 'Execution failed'}
          </div>
        )}

        {executeMutation.data && (
          <div className="mt-4 space-y-2">
            <div className="flex flex-wrap items-center justify-between text-xs text-slate-600 dark:text-slate-400">
              <span>{executeMutation.data.message}</span>
              <span className="font-mono tabular-nums">
                {executeMutation.data.totalRows.toLocaleString()} matching rows · {executeMutation.data.queryTimeMs} ms
              </span>
            </div>
            <div className="max-h-56 overflow-auto border border-slate-200 dark:border-slate-800">
              <table className="w-full text-left text-xs tabular-nums">
                <thead className="border-b border-slate-200 bg-slate-50 dark:border-slate-800 dark:bg-slate-950">
                  <tr>
                    {Object.keys(executeMutation.data.previewRows[0] || {}).map((k) => (
                      <th key={k} className="whitespace-nowrap px-3 py-2 font-medium text-slate-600 dark:text-slate-300">{k}</th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {executeMutation.data.previewRows.slice(0, 8).map((row, idx) => (
                    <tr key={idx}>
                      {Object.values(row).map((val, cIdx) => (
                        <td key={cIdx} className="whitespace-nowrap px-3 py-1.5 font-mono text-slate-700 dark:text-slate-300">
                          {typeof val === 'number' ? val.toLocaleString('en-IN') : String(val)}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </section>

      {/* Data Quality & Column Profiler */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <Activity className="h-4 w-4 text-teal-600" />
            <div>
              <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Data Quality & Schema Profiler</h3>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Completeness, cardinality, duplicate key detection, and numeric distribution across loaded rows
              </p>
            </div>
          </div>
          {profileData && profileData.totalRows > 0 && (
            <div className="flex flex-wrap items-center gap-4 text-xs tabular-nums">
              <span className="text-slate-600 dark:text-slate-300">
                Completeness: <strong className="text-emerald-600 dark:text-emerald-400">{profileData.overallCompletenessPct}%</strong>
              </span>
              <span className="text-slate-600 dark:text-slate-300">
                Duplicate Keys: <strong className={profileData.duplicateRowKeys > 0 ? 'text-amber-600 dark:text-amber-400' : 'text-slate-900 dark:text-white'}>{profileData.duplicateRowKeys.toLocaleString('en-IN')}</strong>
              </span>
              <span className="font-mono text-[11px] text-slate-400">{profileData.queryTimeMs} ms</span>
            </div>
          )}
        </div>

        {!hasAnyData ? (
          <div className="mt-4 border border-dashed border-slate-200 p-6 text-center text-xs text-slate-500 dark:border-slate-800">
            Load a dataset to inspect column completeness, distinct counts, and numeric summaries.
          </div>
        ) : profiling && !profileData ? (
          <div className="mt-4 p-6 text-center text-xs text-slate-500">Profiling dataset columns...</div>
        ) : profileData && profileData.columns.length > 0 ? (
          <div className="mt-4 max-h-80 overflow-auto border border-slate-200 dark:border-slate-800">
            <table className="w-full text-left text-xs tabular-nums">
              <thead className="border-b border-slate-200 bg-slate-50 text-slate-500 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-400">
                <tr>
                  <th className="px-3 py-2 font-medium">Column</th>
                  <th className="px-3 py-2 font-medium">Type</th>
                  <th className="px-3 py-2 text-right font-medium">Completeness</th>
                  <th className="px-3 py-2 text-right font-medium">Nulls</th>
                  <th className="px-3 py-2 text-right font-medium">Distinct</th>
                  <th className="px-3 py-2 text-right font-medium">Min / Max (or Top Values)</th>
                  <th className="px-3 py-2 text-right font-medium">Average / Sum</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {profileData.columns.map((col) => (
                  <tr key={col.name} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                    <td className="whitespace-nowrap px-3 py-2 font-medium text-slate-900 dark:text-white">{col.name}</td>
                    <td className="whitespace-nowrap px-3 py-2 font-mono text-slate-500">{col.dataType}</td>
                    <td className="whitespace-nowrap px-3 py-2 text-right font-mono">
                      <span className={col.completenessPct >= 95 ? 'text-emerald-600 dark:text-emerald-400' : 'text-amber-600 dark:text-amber-400'}>
                        {col.completenessPct}%
                      </span>
                    </td>
                    <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-slate-500">{col.nullCount.toLocaleString('en-IN')}</td>
                    <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-slate-700 dark:text-slate-300">{col.distinctCount.toLocaleString('en-IN')}</td>
                    <td className="max-w-xs truncate px-3 py-2 text-right font-mono text-slate-600 dark:text-slate-300">
                      {col.dataType === 'number' && col.min !== undefined
                        ? `${col.min.toLocaleString('en-IN')} – ${col.max?.toLocaleString('en-IN')}`
                        : col.topValues.slice(0, 2).map((t) => `${t.value} (${t.count})`).join(', ') || '—'}
                    </td>
                    <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-slate-600 dark:text-slate-300">
                      {col.dataType === 'number' && col.avg !== undefined
                        ? `Avg ${col.avg.toLocaleString('en-IN')} · Σ ${col.sum?.toLocaleString('en-IN')}`
                        : '—'}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        ) : null}
      </section>
    </div>
  );
}
