import { useEffect, useMemo, useState } from 'react';
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query';
import { CalendarClock, Cloud, Mail, Play, Plus, ShieldCheck, Trash2, UserCheck, UserPlus } from 'lucide-react';
import {
  clearAuditLogsApi,
  createDirectoryUserApi,
  createMailScheduleApi,
  deleteDirectoryUserApi,
  deleteMailScheduleApi,
  fetchAuditLogs,
  fetchDirectory,
  fetchGridPage,
  fetchMailSchedules,
  fetchSemanticModels,
  loginSession,
  runMailScheduleNowApi,
  toggleMailScheduleApi,
  updateDirectoryUserRoleApi,
} from '../lib/apiClient';
import { useAnalyticsStore } from '../store/useAnalyticsStore';
import type { UserRole } from '../types/analytics';

export function GovernanceAndMailer() {
  const queryClient = useQueryClient();
  const user = useAnalyticsStore((s) => s.user);
  const setUser = useAnalyticsStore((s) => s.setUser);
  const workspaceMeta = useAnalyticsStore((s) => s.workspaceMeta);
  const selectedColumns = useAnalyticsStore((s) => s.selectedColumns);
  const formulas = useAnalyticsStore((s) => s.formulas);
  const joins = useAnalyticsStore((s) => s.joins);
  const filters = useAnalyticsStore((s) => s.filters);

  const [newUserName, setNewUserName] = useState('');
  const [newUserEmail, setNewUserEmail] = useState('');
  const [newUserRole, setNewUserRole] = useState<UserRole>('Admin');
  const [userActionError, setUserActionError] = useState<string | null>(null);

  const [schedName, setSchedName] = useState('');
  const [frequency, setFrequency] = useState<'Daily' | 'Weekly' | 'Monthly'>('Daily');
  const [format, setFormat] = useState<'HTML' | 'CSV' | 'Excel'>('Excel');
  const [provider, setProvider] = useState<'Gmail' | 'SMTP' | 'Outlook'>('Outlook');
  const [recipientsText, setRecipientsText] = useState('rvignesh.vc@flipkart.com');
  const [previewDigest, setPreviewDigest] = useState<{ message: string; html?: string } | null>(null);

  const { data: gridData } = useQuery({
    queryKey: ['grid-page-mailer', filters, selectedColumns, formulas, joins],
    queryFn: () =>
      fetchGridPage({
        filters,
        page: 1,
        pageSize: 5,
        selectedColumns,
        formulas,
        joins,
      }),
  });

  const { data: modelsData } = useQuery({
    queryKey: ['semantic-models-mailer', user?.id],
    queryFn: fetchSemanticModels,
    enabled: Boolean(user),
  });

  const gridColumns = useMemo(() => {
    const formulaNameSet = new Set(formulas.map((f) => f.name));
    const sampleRow = gridData?.rows?.[0];

    const rawBaseFields: Array<{ field: string; headerName: string; isCalculated?: boolean }> = [];

    if (selectedColumns.length > 0) {
      for (const c of selectedColumns) {
        if (!rawBaseFields.some((b) => b.field === c.alias)) {
          rawBaseFields.push({ field: c.alias, headerName: c.alias, isCalculated: false });
        }
      }
    } else if (sampleRow) {
      for (const k of Object.keys(sampleRow)) {
        if (!formulaNameSet.has(k) && !k.startsWith('_')) {
          rawBaseFields.push({ field: k, headerName: k, isCalculated: false });
        }
      }
    } else if (modelsData?.datasetStatus?.sourceColumns && modelsData.datasetStatus.sourceColumns.length > 0) {
      for (const sc of modelsData.datasetStatus.sourceColumns) {
        rawBaseFields.push({ field: sc.name, headerName: sc.name, isCalculated: false });
      }
    } else {
      const defaultCols = ['City', 'Vertical', 'Brand', 'Month', 'Units', 'Loss Value', 'Recovery Value', 'Net Impact'];
      for (const k of defaultCols) {
        rawBaseFields.push({ field: k, headerName: k, isCalculated: false });
      }
    }

    const seenBase = new Set(rawBaseFields.map((b) => b.field));
    const formulaFields: Array<{ field: string; headerName: string; isCalculated: boolean }> = [];
    for (const f of formulas) {
      if (f.valid && !seenBase.has(f.name)) {
        formulaFields.push({
          field: f.name,
          headerName: `${f.name} (fx)`,
          isCalculated: true,
        });
      }
    }

    return [...rawBaseFields, ...formulaFields];
  }, [selectedColumns, formulas, gridData?.rows, modelsData?.datasetStatus?.sourceColumns]);

  const [mailerColumns, setMailerColumns] = useState<string[]>([]);

  useEffect(() => {
    if (gridColumns.length > 0 && mailerColumns.length === 0) {
      setMailerColumns(gridColumns.map((c) => c.headerName));
    }
  }, [gridColumns, mailerColumns.length]);

  const { data: dirData, error: dirError } = useQuery({
    queryKey: ['auth-directory'],
    queryFn: fetchDirectory,
  });

  const { data: schedData, error: schedError } = useQuery({
    queryKey: ['mail-schedules', user?.id],
    queryFn: fetchMailSchedules,
    enabled: Boolean(user),
  });

  const { data: auditData, error: auditError } = useQuery({
    queryKey: ['audit-logs', user?.id],
    queryFn: fetchAuditLogs,
    enabled: Boolean(user),
    retry: false,
  });

  const switchRoleMutation = useMutation({
    mutationFn: (userId: string) => loginSession(userId),
    onSuccess: (res) => {
      setUserActionError(null);
      setUser(res.user);
      queryClient.invalidateQueries();
    },
  });

  const addUserMutation = useMutation({
    mutationFn: () =>
      createDirectoryUserApi({
        name: newUserName.trim(),
        email: newUserEmail.trim(),
        role: newUserRole,
      }),
    onSuccess: () => {
      setUserActionError(null);
      setNewUserName('');
      setNewUserEmail('');
      setNewUserRole('Admin');
      queryClient.invalidateQueries({ queryKey: ['auth-directory'] });
      queryClient.invalidateQueries({ queryKey: ['audit-logs'] });
    },
    onError: (err) => {
      setUserActionError(err instanceof Error ? err.message : 'Unable to add user.');
    },
  });

  const updateUserRoleMutation = useMutation({
    mutationFn: ({ userId, role }: { userId: string; role: UserRole }) =>
      updateDirectoryUserRoleApi(userId, role),
    onSuccess: (res) => {
      setUserActionError(null);
      if (user && res.user.id === user.id) {
        loginSession(res.user.id).then((sessionRes) => setUser(sessionRes.user));
      }
      queryClient.invalidateQueries({ queryKey: ['auth-directory'] });
      queryClient.invalidateQueries({ queryKey: ['audit-logs'] });
    },
    onError: (err) => {
      setUserActionError(err instanceof Error ? err.message : 'Unable to update role.');
    },
  });

  const deleteUserMutation = useMutation({
    mutationFn: (userId: string) => deleteDirectoryUserApi(userId),
    onSuccess: () => {
      setUserActionError(null);
      queryClient.invalidateQueries({ queryKey: ['auth-directory'] });
      queryClient.invalidateQueries({ queryKey: ['audit-logs'] });
    },
    onError: (err) => {
      setUserActionError(err instanceof Error ? err.message : 'Unable to remove user.');
    },
  });

  const createSchedMutation = useMutation({
    mutationFn: () =>
      createMailScheduleApi({
        name: schedName.trim(),
        frequency,
        format,
        provider,
        recipients: recipientsText
          .split(',')
          .map((s) => s.trim())
          .filter(Boolean),
        viewId: 'active-workspace',
        columns: mailerColumns,
      }),
    onSuccess: () => {
      setSchedName('');
      queryClient.invalidateQueries({ queryKey: ['mail-schedules'] });
      queryClient.invalidateQueries({ queryKey: ['audit-logs'] });
    },
  });

  const toggleSchedMutation = useMutation({
    mutationFn: (id: string) => toggleMailScheduleApi(id),
    onSuccess: () => queryClient.invalidateQueries({ queryKey: ['mail-schedules'] }),
  });

  const deleteSchedMutation = useMutation({
    mutationFn: (id: string) => deleteMailScheduleApi(id),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ['mail-schedules'] });
      queryClient.invalidateQueries({ queryKey: ['audit-logs'] });
    },
  });

  const runNowMutation = useMutation({
    mutationFn: (id: string) => runMailScheduleNowApi(id),
    onSuccess: (res) => {
      setPreviewDigest({ message: res.message, html: res.previewHtml });
      queryClient.invalidateQueries({ queryKey: ['mail-schedules'] });
      queryClient.invalidateQueries({ queryKey: ['audit-logs'] });
    },
  });

  const clearLogsMutation = useMutation({
    mutationFn: clearAuditLogsApi,
    onSuccess: () => queryClient.invalidateQueries({ queryKey: ['audit-logs'] }),
  });

  const canManageMailer = user?.role !== 'Viewer';
  const isAdmin = user?.role === 'Admin';
  const directoryUsers = dirData?.users || [];
  const adminCount = directoryUsers.filter((u) => u.role === 'Admin').length;

  return (
    <div className="space-y-6">
      {/* Centralized Multi-User Storage Banner */}
      <section className="flex flex-wrap items-center justify-between gap-3 border border-slate-200 bg-white px-5 py-3.5 text-xs dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-center gap-2.5">
          <Cloud className="h-4 w-4 text-sky-600" />
          <div>
            <span className="font-semibold text-slate-900 dark:text-white">
              Centralized Workspace Sync:{' '}
              {workspaceMeta.storageMode === 'cloud-kv'
                ? 'Cloud KV Connected (Cross-Instance Persistent)'
                : 'Server Snapshot Active (Live SSE Broadcast)'}
            </span>
            <p className="text-[11px] text-slate-500 dark:text-slate-400">
              {workspaceMeta.storageMode === 'cloud-kv'
                ? 'All datasets, joins, calculated formulas, directory users, and report schedules are persisted in shared Cloud KV.'
                : 'Live updates sync across connected users automatically. On serverless Vercel, add free Upstash Redis / Vercel KV env vars (UPSTASH_REDIS_REST_URL & UPSTASH_REDIS_REST_TOKEN) to persist across cold starts.'}
            </p>
          </div>
        </div>
        <div className="font-mono text-[11px] text-slate-600 dark:text-slate-300">
          Rev #{workspaceMeta.revision} · {workspaceMeta.updatedBy || 'system'}
        </div>
      </section>

      {/* Entra ID / RBAC Identity Switcher & User Directory Management */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <ShieldCheck className="h-4 w-4 text-sky-600" />
            <div>
              <h2 className="text-base font-semibold text-slate-900 dark:text-white">Role-Based Security & Identity Directory</h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                {dirData?.entraConfigured ? 'Microsoft Entra ID OAuth2 connected' : 'Enterprise SSO & HMAC-SHA256 Bearer sessions'} ·{' '}
                <span className="font-medium text-slate-700 dark:text-slate-300">
                  {adminCount} {adminCount === 1 ? 'Admin' : 'Admins'} configured
                </span>
              </p>
            </div>
          </div>
          {user && (
            <div className="text-xs text-slate-600 dark:text-slate-300">
              Active Principal: <span className="font-semibold">{user.email}</span> · Role:{' '}
              <span className="font-semibold text-sky-600">{user.role}</span>
            </div>
          )}
        </div>

        {/* Add User / Assign Backup 2nd Admin (Admin-only) */}
        {isAdmin ? (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!newUserName.trim() || !newUserEmail.trim() || addUserMutation.isPending) return;
              addUserMutation.mutate();
            }}
            className="mt-4 grid grid-cols-1 gap-3 border border-slate-200 bg-slate-50 p-4 md:grid-cols-6 dark:border-slate-800 dark:bg-slate-950"
          >
            <input
              type="text"
              value={newUserName}
              onChange={(e) => setNewUserName(e.target.value)}
              placeholder="Full name (e.g. Backup Admin)..."
              className="h-9 border border-slate-200 bg-white px-3 text-xs text-slate-900 md:col-span-2 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
            <input
              type="email"
              value={newUserEmail}
              onChange={(e) => setNewUserEmail(e.target.value)}
              placeholder="Work email address..."
              className="h-9 border border-slate-200 bg-white px-3 text-xs text-slate-900 md:col-span-2 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
            <select
              value={newUserRole}
              onChange={(e) => setNewUserRole(e.target.value as UserRole)}
              aria-label="New user role"
              className="h-9 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            >
              <option value="Admin">Admin (Backup / Co-Admin)</option>
              <option value="Executive">Executive</option>
              <option value="Analyst">Analyst</option>
              <option value="Viewer">Viewer</option>
            </select>
            <button
              type="submit"
              disabled={!newUserName.trim() || !newUserEmail.trim() || addUserMutation.isPending}
              className="flex h-9 items-center justify-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
            >
              <UserPlus className="h-3.5 w-3.5" />
              <span>{addUserMutation.isPending ? 'Adding...' : 'Add User'}</span>
            </button>
          </form>
        ) : (
          <div className="mt-4 border border-amber-200 bg-amber-50 p-3 text-xs text-amber-800 dark:border-amber-900 dark:bg-amber-950/30 dark:text-amber-200">
            Only an Admin principal can add users, assign a backup Admin, or remove directory accounts. Switch to an Admin session below to manage users.
          </div>
        )}

        {(userActionError || dirError) && (
          <div className="mt-3 border border-rose-200 bg-rose-50 p-3 text-xs text-rose-800 dark:border-rose-900 dark:bg-rose-950/30 dark:text-rose-200">
            {userActionError || (dirError instanceof Error ? dirError.message : 'Unable to load directory.')}
          </div>
        )}

        <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-4">
          {directoryUsers.map((u) => {
            const isCurrent = u.id === user?.id;
            const canRemove = isAdmin && !u.isPrimary && !isCurrent && !(u.role === 'Admin' && adminCount <= 1);
            const isOnlyAdmin = u.role === 'Admin' && adminCount <= 1;

            return (
              <div
                key={u.id}
                className={`flex flex-col justify-between border p-4 ${
                  isCurrent
                    ? 'border-sky-600 bg-sky-50/40 dark:border-sky-500 dark:bg-sky-950/20'
                    : 'border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-950'
                }`}
              >
                <div>
                  <div className="flex items-start justify-between gap-2">
                    <span className="text-sm font-semibold text-slate-900 dark:text-white">{u.name}</span>
                    <div className="flex items-center gap-1.5">
                      {isAdmin ? (
                        <select
                          value={u.role}
                          disabled={updateUserRoleMutation.isPending || isOnlyAdmin}
                          title={isOnlyAdmin ? 'At least one Admin is required' : `Change role for ${u.name}`}
                          aria-label={`Role for ${u.name}`}
                          onChange={(e) =>
                            updateUserRoleMutation.mutate({
                              userId: u.id,
                              role: e.target.value as UserRole,
                            })
                          }
                          className="h-6 border border-slate-200 bg-white px-1.5 font-mono text-[11px] font-medium text-sky-700 disabled:opacity-60 dark:border-slate-700 dark:bg-slate-900 dark:text-sky-400"
                        >
                          <option value="Admin">Admin</option>
                          <option value="Executive">Executive</option>
                          <option value="Analyst">Analyst</option>
                          <option value="Viewer">Viewer</option>
                        </select>
                      ) : (
                        <span className="font-mono text-xs font-medium text-sky-700 dark:text-sky-400">{u.role}</span>
                      )}
                      {canRemove && (
                        <button
                          type="button"
                          disabled={deleteUserMutation.isPending}
                          onClick={() => deleteUserMutation.mutate(u.id)}
                          aria-label={`Remove ${u.name}`}
                          title={`Remove ${u.name}`}
                          className="p-1 text-slate-400 hover:text-rose-600 disabled:opacity-50"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      )}
                    </div>
                  </div>
                  <div className="mt-0.5 truncate text-xs text-slate-500 dark:text-slate-400">{u.email}</div>
                  <div className="mt-3 text-[11px] text-slate-600 dark:text-slate-300">
                    {u.role === 'Admin'
                      ? u.isPrimary
                        ? 'Primary Admin · Full system & user control'
                        : 'Co-Admin (Backup) · Full system & user control'
                      : u.allowedModels.includes('*')
                        ? 'Full dataset & Power BI access'
                        : 'Read-only dataset access'}
                  </div>
                </div>
                <button
                  type="button"
                  disabled={isCurrent || switchRoleMutation.isPending}
                  onClick={() => switchRoleMutation.mutate(u.id)}
                  className={`mt-4 flex h-8 items-center justify-center gap-1.5 text-xs font-medium ${
                    isCurrent
                      ? 'bg-sky-600 text-white'
                      : 'border border-slate-200 text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800'
                  }`}
                >
                  <UserCheck className="h-3.5 w-3.5" />
                  <span>{isCurrent ? 'Active Session' : `Assume ${u.role} Role`}</span>
                </button>
              </div>
            );
          })}
        </div>
      </section>

      {/* Auto-Mailer Report Scheduler */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <Mail className="h-4 w-4 text-sky-600" />
            <div>
              <h2 className="text-base font-semibold text-slate-900 dark:text-white">Automated Report Mailer</h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Schedule Daily, Weekly, or Monthly HTML, CSV, and Excel exports via Outlook, Gmail, or corporate SMTP
              </p>
            </div>
          </div>
        </div>

        {canManageMailer ? (
          <div className="mt-4 grid grid-cols-1 gap-3 border border-slate-200 bg-slate-50 p-4 md:grid-cols-6 dark:border-slate-800 dark:bg-slate-950">
            <input
              type="text"
              value={schedName}
              onChange={(e) => setSchedName(e.target.value)}
              placeholder="Report schedule title..."
              className="h-9 border border-slate-200 bg-white px-3 text-xs text-slate-900 md:col-span-2 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
            <select
              value={frequency}
              onChange={(e) => setFrequency(e.target.value as 'Daily' | 'Weekly' | 'Monthly')}
              className="h-9 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            >
              <option value="Daily">Daily</option>
              <option value="Weekly">Weekly</option>
              <option value="Monthly">Monthly</option>
            </select>
            <select
              value={format}
              onChange={(e) => setFormat(e.target.value as 'HTML' | 'CSV' | 'Excel')}
              className="h-9 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            >
              <option value="HTML">HTML Report</option>
              <option value="CSV">CSV</option>
              <option value="Excel">Excel (.xlsx)</option>
            </select>
            <select
              value={provider}
              onChange={(e) => setProvider(e.target.value as 'Gmail' | 'SMTP' | 'Outlook')}
              className="h-9 border border-slate-200 bg-white px-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            >
              <option value="Outlook">Outlook</option>
              <option value="Gmail">Gmail</option>
              <option value="SMTP">SMTP Relay</option>
            </select>
            <button
              type="button"
              disabled={!schedName.trim() || createSchedMutation.isPending}
              onClick={() => createSchedMutation.mutate()}
              className="flex h-9 items-center justify-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Add Schedule</span>
            </button>
            <input
              type="text"
              value={recipientsText}
              onChange={(e) => setRecipientsText(e.target.value)}
              placeholder="Comma-separated recipient emails..."
              className="h-9 border border-slate-200 bg-white px-3 text-xs text-slate-900 md:col-span-6 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
            <div className="md:col-span-6 border-t border-slate-200 pt-3 dark:border-slate-800">
              <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                <div>
                  <label className="block text-xs font-semibold text-slate-900 dark:text-white">
                    Mailer Report Columns (Click to Add / Remove required columns from Data Grid)
                  </label>
                  <p className="text-[11px] text-slate-500 tabular-nums dark:text-slate-400">
                    Data Grid (Virtualized Pagination) · {gridData?.totalRows !== undefined ? `${gridData.totalRows.toLocaleString()} rows` : 'Active dataset'} · {mailerColumns.length} of {gridColumns.length} columns selected
                  </p>
                </div>
                <div className="flex items-center gap-1.5 text-xs">
                  <button
                    type="button"
                    onClick={() => setMailerColumns(gridColumns.map((c) => c.headerName))}
                    className="h-7 border border-slate-200 bg-white px-2.5 text-[11px] font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                  >
                    Select All ({gridColumns.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setMailerColumns([])}
                    className="h-7 border border-slate-200 bg-white px-2.5 text-[11px] font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                  >
                    Clear All
                  </button>
                </div>
              </div>

              <div className="flex flex-wrap gap-1.5">
                {gridColumns.map((col) => {
                  const active = mailerColumns.includes(col.headerName) || mailerColumns.includes(col.field);
                  return (
                    <button
                      key={col.headerName}
                      type="button"
                      onClick={() => {
                        if (active) {
                          setMailerColumns(mailerColumns.filter((c) => c !== col.headerName && c !== col.field));
                        } else {
                          setMailerColumns([...mailerColumns, col.headerName]);
                        }
                      }}
                      className={`inline-flex items-center gap-1.5 border px-2.5 py-1 text-xs font-medium transition-colors ${
                        active
                          ? 'border-sky-600 bg-sky-600 text-white'
                          : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                      }`}
                    >
                      <span className="font-semibold">{active ? '✓' : '+'}</span>
                      <span>{col.headerName}</span>
                      {col.isCalculated && (
                        <span className={`rounded px-1 py-0.2 text-[10px] font-mono ${active ? 'bg-sky-700 text-white' : 'bg-slate-100 text-slate-500 dark:bg-slate-800 dark:text-slate-400'}`}>
                          fx
                        </span>
                      )}
                    </button>
                  );
                })}
              </div>
            </div>
          </div>
        ) : (
          <div className="mt-4 border border-amber-200 bg-amber-50 p-3 text-xs text-amber-800 dark:border-amber-900 dark:bg-amber-950/30 dark:text-amber-200">
            Viewer role has read-only access to schedules. Switch to Analyst, Executive, or Admin to create or trigger reports.
          </div>
        )}

        {schedError && (
          <div className="mt-4 border border-rose-200 bg-rose-50 p-3 text-xs text-rose-800 dark:border-rose-900 dark:bg-rose-950/30 dark:text-rose-200">
            {schedError instanceof Error ? schedError.message : 'Unable to load report schedules.'}
          </div>
        )}

        <div className="mt-4 space-y-2.5">
          {(schedData?.schedules || []).length === 0 ? (
            <div className="border border-dashed border-slate-200 p-6 text-center text-xs text-slate-500 dark:border-slate-800">
              No report schedules created yet. Add one above to automate exports.
            </div>
          ) : (
            (schedData?.schedules || []).map((sched) => (
              <div
                key={sched.id}
                className="flex flex-col justify-between gap-3 border border-slate-200 p-4 md:flex-row md:items-center dark:border-slate-800"
              >
                <div>
                  <div className="flex items-center gap-2 text-sm font-semibold text-slate-900 dark:text-white">
                    <CalendarClock className="h-4 w-4 text-sky-600" />
                    <span>{sched.name}</span>
                  </div>
                  <div className="mt-1 text-xs text-slate-500 dark:text-slate-400">
                    {sched.frequency} · {sched.format} · {sched.provider} · Recipients: {sched.recipients.join(', ')}
                  </div>
                  {sched.columns && sched.columns.length > 0 && (
                    <div className="mt-1.5 flex flex-wrap items-center gap-1">
                      <span className="text-[11px] font-semibold text-slate-600 dark:text-slate-400">Columns ({sched.columns.length}):</span>
                      {sched.columns.map((col) => (
                        <span key={col} className="inline-flex items-center rounded border border-slate-200 bg-slate-100 px-1.5 py-0.5 text-[10px] font-mono text-slate-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300">
                          {col}
                        </span>
                      ))}
                    </div>
                  )}
                  {sched.lastStatus && (
                    <div className="mt-1 text-[11px] text-emerald-700 dark:text-emerald-400">{sched.lastStatus}</div>
                  )}
                </div>

                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={!canManageMailer || toggleSchedMutation.isPending}
                    onClick={() => toggleSchedMutation.mutate(sched.id)}
                    className={`h-8 whitespace-nowrap border px-3 text-xs font-medium disabled:opacity-50 ${
                      sched.enabled
                        ? 'border-emerald-600 text-emerald-700 dark:text-emerald-400'
                        : 'border-slate-300 text-slate-500 dark:border-slate-700'
                    }`}
                  >
                    {sched.enabled ? 'Enabled' : 'Paused'}
                  </button>
                  <button
                    type="button"
                    disabled={!canManageMailer || runNowMutation.isPending}
                    onClick={() => runNowMutation.mutate(sched.id)}
                    className="flex h-8 items-center gap-1.5 whitespace-nowrap bg-sky-600 px-3 text-xs font-medium text-white hover:bg-sky-700 disabled:opacity-50"
                  >
                    <Play className="h-3 w-3" />
                    <span>Run Now</span>
                  </button>
                  {canManageMailer && (
                    <button
                      type="button"
                      disabled={deleteSchedMutation.isPending}
                      onClick={() => deleteSchedMutation.mutate(sched.id)}
                      className="flex h-8 items-center border border-slate-200 px-2.5 text-slate-400 hover:border-rose-300 hover:text-rose-600 dark:border-slate-700"
                      aria-label={`Delete ${sched.name}`}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>
              </div>
            ))
          )}
        </div>

        {previewDigest && (
          <div className="mt-4 border border-slate-200 bg-slate-50 p-4 dark:border-slate-800 dark:bg-slate-950">
            <div className="mb-2 text-xs font-semibold text-slate-800 dark:text-slate-200">
              Dispatch Result: {previewDigest.message}
            </div>
            {previewDigest.html && (
              <div className="border border-slate-200 bg-white p-4 text-slate-900 dark:border-slate-700">
                <iframe
                  title="Email Digest Preview"
                  sandbox=""
                  srcDoc={previewDigest.html}
                  className="h-44 w-full border-0"
                />
              </div>
            )}
          </div>
        )}
      </section>

      {/* Live Security & Query Audit Logs */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-base font-semibold text-slate-900 dark:text-white">Security & Query Audit Logs</h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Live activity stream covering logins, dataset imports, Power BI pulls, deletions, and access checks
            </p>
          </div>
          {canManageMailer && (auditData?.logs?.length ?? 0) > 0 && (
            <button
              type="button"
              disabled={clearLogsMutation.isPending}
              onClick={() => clearLogsMutation.mutate()}
              className="flex h-8 items-center gap-1.5 border border-slate-200 px-3 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              <Trash2 className="h-3.5 w-3.5" />
              <span>Clear Logs</span>
            </button>
          )}
        </div>

        {auditError ? (
          <div className="mt-4 border border-amber-200 bg-amber-50 p-3 text-xs text-amber-800 dark:border-amber-900 dark:bg-amber-950/30 dark:text-amber-200">
            {auditError instanceof Error ? auditError.message : 'Insufficient permissions to read audit logs.'}
          </div>
        ) : (auditData?.logs || []).length === 0 ? (
          <div className="mt-4 border border-dashed border-slate-200 p-6 text-center text-xs text-slate-500 dark:border-slate-800">
            No audit log entries recorded.
          </div>
        ) : (
          <div className="mt-4 max-h-72 overflow-auto border border-slate-200 dark:border-slate-800">
            <table className="w-full text-left text-xs tabular-nums">
              <thead className="border-b border-slate-200 bg-slate-50 text-slate-500 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-400">
                <tr>
                  <th className="px-3 py-2 font-medium">Timestamp</th>
                  <th className="px-3 py-2 font-medium">Actor</th>
                  <th className="px-3 py-2 font-medium">Role</th>
                  <th className="px-3 py-2 font-medium">Action</th>
                  <th className="px-3 py-2 font-medium">Resource</th>
                  <th className="px-3 py-2 font-medium">Details</th>
                  <th className="px-3 py-2 font-medium">Outcome</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {(auditData?.logs || []).map((log) => (
                  <tr key={log.id}>
                    <td className="whitespace-nowrap px-3 py-2 font-mono text-slate-500">{new Date(log.timestamp).toLocaleString()}</td>
                    <td className="whitespace-nowrap px-3 py-2 text-slate-800 dark:text-slate-200">{log.actorEmail}</td>
                    <td className="whitespace-nowrap px-3 py-2 font-mono">{log.actorRole}</td>
                    <td className="whitespace-nowrap px-3 py-2 font-mono font-medium">{log.action}</td>
                    <td className="whitespace-nowrap px-3 py-2 text-slate-700 dark:text-slate-300">{log.resource}</td>
                    <td className="px-3 py-2 text-slate-600 dark:text-slate-400">{log.details}</td>
                    <td className={`whitespace-nowrap px-3 py-2 font-mono font-semibold ${log.status === 'DENIED' ? 'text-rose-600' : 'text-emerald-600'}`}>
                      {log.status}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
