import { useState } from 'react';
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query';
import { CalendarClock, Mail, Play, Plus, ShieldCheck, UserCheck } from 'lucide-react';
import {
  createMailScheduleApi,
  fetchAuditLogs,
  fetchDirectory,
  fetchMailSchedules,
  loginSession,
  runMailScheduleNowApi,
  toggleMailScheduleApi,
} from '../lib/apiClient';
import { useAnalyticsStore } from '../store/useAnalyticsStore';

export function GovernanceAndMailer() {
  const queryClient = useQueryClient();
  const user = useAnalyticsStore((s) => s.user);
  const setUser = useAnalyticsStore((s) => s.setUser);

  const [schedName, setSchedName] = useState('');
  const [frequency, setFrequency] = useState<'Daily' | 'Weekly' | 'Monthly'>('Daily');
  const [format, setFormat] = useState<'HTML' | 'CSV' | 'Excel'>('Excel');
  const [provider, setProvider] = useState<'Gmail' | 'SMTP' | 'Outlook'>('Outlook');
  const [recipientsText, setRecipientsText] = useState('rvignesh.vc@flipkart.com');
  const [previewDigest, setPreviewDigest] = useState<{ message: string; html?: string } | null>(null);

  const { data: dirData } = useQuery({
    queryKey: ['auth-directory'],
    queryFn: fetchDirectory,
  });

  const { data: schedData } = useQuery({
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
      setUser(res.user);
      queryClient.invalidateQueries();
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
        viewId: 'view-exec-loss-recovery',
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

  const runNowMutation = useMutation({
    mutationFn: (id: string) => runMailScheduleNowApi(id),
    onSuccess: (res) => {
      setPreviewDigest({ message: res.message, html: res.previewHtml });
      queryClient.invalidateQueries({ queryKey: ['mail-schedules'] });
      queryClient.invalidateQueries({ queryKey: ['audit-logs'] });
    },
  });

  const canManageMailer = user?.role !== 'Viewer';

  return (
    <div className="space-y-6">
      {/* Entra ID / RBAC Identity Switcher & Dataset Permissions */}
      <section className="border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="flex items-center gap-2">
            <ShieldCheck className="h-4 w-4 text-sky-600" />
            <div>
              <h2 className="text-base font-semibold text-slate-900 dark:text-white">Role-Based Security & Identity Directory</h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                {dirData?.entraConfigured ? 'Microsoft Entra ID OAuth2 connected' : 'Built-in Enterprise SSO & HMAC-SHA256 Bearer sessions (no Azure account required)'}
              </p>
            </div>
          </div>
          {user && (
            <div className="text-xs text-slate-600 dark:text-slate-300">
              Active Principal: <span className="font-semibold">{user.email}</span> · Role: <span className="font-semibold text-sky-600">{user.role}</span>
            </div>
          )}
        </div>

        <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-4">
          {(dirData?.users || []).map((u) => {
            const isCurrent = u.id === user?.id;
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
                  <div className="flex items-center justify-between">
                    <span className="text-sm font-semibold text-slate-900 dark:text-white">{u.name}</span>
                    <span className="font-mono text-xs font-medium text-sky-700 dark:text-sky-400">{u.role}</span>
                  </div>
                  <div className="mt-0.5 truncate text-xs text-slate-500 dark:text-slate-400">{u.email}</div>
                  <div className="mt-3 text-[11px] text-slate-600 dark:text-slate-300">
                    Allowed Models ({u.allowedModels.length}/5): {u.allowedModels.map((m) => m.replace('-model', '')).join(' · ')}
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
          </div>
        ) : (
          <div className="mt-4 border border-amber-200 bg-amber-50 p-3 text-xs text-amber-800 dark:border-amber-900 dark:bg-amber-950/30 dark:text-amber-200">
            Viewer role has read-only access to schedules. Switch to Analyst, Executive, or Admin to create or trigger reports.
          </div>
        )}

        <div className="mt-4 space-y-2.5">
          {(schedData?.schedules || []).map((sched) => (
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
              </div>
            </div>
          ))}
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
        <h2 className="text-base font-semibold text-slate-900 dark:text-white">Security & Query Audit Logs</h2>
        <p className="text-xs text-slate-500 dark:text-slate-400">
          Immutable governance stream covering model access, DAX execution, view mutations, and RBAC rejections
        </p>

        {auditError ? (
          <div className="mt-4 border border-amber-200 bg-amber-50 p-3 text-xs text-amber-800 dark:border-amber-900 dark:bg-amber-950/30 dark:text-amber-200">
            {auditError instanceof Error ? auditError.message : 'Insufficient permissions to read audit logs.'}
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
