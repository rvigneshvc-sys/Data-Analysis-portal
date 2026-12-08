import { useEffect, useRef, useState } from 'react';
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query';
import { Check, Database, GitMerge, Lock, Play, Plus, Save, Trash2, Upload, X } from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  deleteSavedViewApi,
  deleteSemanticModel,
  executeDaxQuery,
  fetchSavedViews,
  fetchSemanticModels,
  generateDaxPreview,
  saveDatasetView,
  uploadDatasetFile,
} from '../lib/apiClient';
import { duckDbEngine } from '../lib/duckdbEngine';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import { ClearDataButton } from './ClearDataButton';
import type { DatasetJoinSpec, JoinType, SelectedColumnSpec } from '../types/analytics';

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
  const setPowerBiModalOpen = useAnalyticsStore((s) => s.setPowerBiModalOpen);

  const [viewName, setViewName] = useState('');
  const [daxQuery, setDaxQuery] = useState('');
  const [dragColId, setDragColId] = useState<string | null>(null);
  const [newJoinLeftModel, setNewJoinLeftModel] = useState('');
  const [newJoinRightModel, setNewJoinRightModel] = useState('');
  const [newJoinType, setNewJoinType] = useState<JoinType>('LEFT');
  const [newJoinKey, setNewJoinKey] = useState('FSN');
  const [uploadMode, setUploadMode] = useState<'replace' | 'append'>('replace');
  const [uploadStatus, setUploadStatus] = useState<string | null>(null);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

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
      setUploadStatus(res.rowCount === 0 ? 'All datasets cleared.' : `Removed model · ${res.rowCount.toLocaleString()} rows remaining.`);
      queryClient.invalidateQueries();
    },
  });

  const handleFileChange = async (file: File | undefined) => {
    if (!file) return;
    setUploadError(null);
    try {
      let rows: Array<Record<string, unknown>> = [];
      if (file.name.toLowerCase().endsWith('.json')) {
        const text = await file.text();
        const parsed = JSON.parse(text);
        rows = Array.isArray(parsed) ? parsed : [];
      } else {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const firstSheet = wb.SheetNames[0];
        if (firstSheet) {
          rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(wb.Sheets[firstSheet]);
        }
      }
      if (!rows.length) {
        setUploadError('No rows detected in the selected file.');
        return;
      }
      uploadMutation.mutate({
        datasetName: file.name.replace(/\.[^.]+$/, ''),
        rows,
        mode: uploadMode,
      });
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Unable to parse file');
    }
  };

  const models = modelsData?.models || [];
  const datasetStatus = modelsData?.datasetStatus;
  const hasAnyData = models.length > 0 || (datasetStatus?.rowCount ?? 0) > 0;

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

  const toggleModelSelection = (id: string, hasAccess: boolean) => {
    if (!hasAccess) return;
    setSelectedModels(
      selectedModels.includes(id) ? selectedModels.filter((m) => m !== id) : [...selectedModels, id]
    );
  };

  const toggleColumn = (spec: Omit<SelectedColumnSpec, 'id' | 'alias'>) => {
    const exists = selectedColumns.find(
      (c) => c.modelId === spec.modelId && c.columnName === spec.columnName
    );
    if (exists) {
      setSelectedColumns(selectedColumns.filter((c) => c.id !== exists.id));
    } else {
      setSelectedColumns([
        ...selectedColumns,
        {
          id: `col-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          alias: spec.columnName,
          ...spec,
        },
      ]);
    }
  };

  const updateAlias = (id: string, alias: string) => {
    setSelectedColumns(selectedColumns.map((c) => (c.id === id ? { ...c, alias } : c)));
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
    setDragColId(null);
  };

  const addJoin = () => {
    const leftModel = models.find((m) => m.id === newJoinLeftModel) || models[0];
    const rightModel = models.find((m) => m.id === newJoinRightModel) || models[1] || models[0];
    if (!leftModel || !rightModel) return;
    const leftTable = leftModel.tables[0]?.name || leftModel.name;
    const rightTable = rightModel.tables[0]?.name || rightModel.name;
    const newJoin: DatasetJoinSpec = {
      id: `join-${Date.now()}`,
      leftModelId: leftModel.id,
      leftTable,
      leftKey: newJoinKey,
      rightModelId: rightModel.id,
      rightTable,
      rightKey: newJoinKey,
      joinType: newJoinType,
    };
    setJoins([...joins, newJoin]);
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
                    onClick={() => setSelectedColumns([])}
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
                            onClick={() => setSelectedColumns(selectedColumns.filter((c) => c.id !== col.id))}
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
                <h3 className="text-sm font-semibold text-slate-900 dark:text-white">Dataset Join Topology</h3>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {joins.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setJoins([])}
                    className="h-8 border border-slate-200 px-2.5 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                  >
                    Clear Joins
                  </button>
                )}
                <select
                  value={newJoinType}
                  onChange={(e) => setNewJoinType(e.target.value as JoinType)}
                  className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                >
                  <option value="INNER">INNER JOIN</option>
                  <option value="LEFT">LEFT JOIN</option>
                  <option value="RIGHT">RIGHT JOIN</option>
                  <option value="FULL">FULL OUTER JOIN</option>
                </select>
                <select
                  value={newJoinRightModel}
                  onChange={(e) => setNewJoinRightModel(e.target.value)}
                  disabled={models.length === 0}
                  className="h-8 border border-slate-200 bg-slate-50 px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                >
                  {models.map((m) => (
                    <option key={m.id} value={m.id}>{m.name}</option>
                  ))}
                </select>
                <input
                  type="text"
                  value={newJoinKey}
                  onChange={(e) => setNewJoinKey(e.target.value)}
                  className="h-8 w-20 border border-slate-200 bg-slate-50 px-2 font-mono text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  placeholder="Key"
                />
                <button
                  type="button"
                  disabled={models.length === 0}
                  onClick={addJoin}
                  className="flex h-8 items-center gap-1 whitespace-nowrap border border-slate-200 px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Add Join</span>
                </button>
              </div>
            </div>

            <div className="mt-3 space-y-2">
              {joins.length === 0 ? (
                <div className="border border-dashed border-slate-200 p-4 text-center text-xs text-slate-500 dark:border-slate-800">
                  No joins configured.
                </div>
              ) : (
                joins.map((j) => (
                  <div
                    key={j.id}
                    className="flex items-center justify-between border border-slate-200 bg-slate-50 px-3 py-2 text-xs dark:border-slate-800 dark:bg-slate-950"
                  >
                    <div className="font-mono text-slate-700 dark:text-slate-300">
                      <span>{j.leftTable}</span>
                      <span className="mx-2 font-semibold text-sky-600">{j.joinType} JOIN</span>
                      <span>{j.rightTable}</span>
                      <span className="ml-2 text-slate-500">ON {j.leftKey} = {j.rightKey}</span>
                    </div>
                    <button
                      type="button"
                      onClick={() => setJoins(joins.filter((item) => item.id !== j.id))}
                      className="text-slate-400 hover:text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))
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
    </div>
  );
}
