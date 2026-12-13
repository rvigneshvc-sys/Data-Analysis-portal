import nodemailer from 'nodemailer';
import * as XLSX from 'xlsx';
import { computeKpis, queryGridPage } from './dataEngine.ts';
import { getWorkspaceConfig } from './workspaceStore.ts';
import type { MailSchedule } from '../src/types/analytics.ts';

const mailSchedules: MailSchedule[] = [];

export function getMailSchedules(): MailSchedule[] {
  return mailSchedules;
}

export function hydrateMailSchedules(schedules: MailSchedule[]): void {
  mailSchedules.length = 0;
  for (const s of schedules) {
    mailSchedules.push({ ...s });
  }
}

export function createMailSchedule(input: Omit<MailSchedule, 'id' | 'nextRunAt'>): MailSchedule {
  const daysAhead = input.frequency === 'Daily' ? 1 : input.frequency === 'Weekly' ? 7 : 30;
  const created: MailSchedule = {
    id: `sched-${Date.now()}`,
    nextRunAt: new Date(Date.now() + daysAhead * 86400_000).toISOString(),
    ...input,
  };
  mailSchedules.unshift(created);
  return created;
}

export function toggleMailSchedule(id: string): MailSchedule | null {
  const found = mailSchedules.find((s) => s.id === id);
  if (!found) return null;
  found.enabled = !found.enabled;
  return found;
}

export function deleteMailSchedule(id: string): boolean {
  const idx = mailSchedules.findIndex((s) => s.id === id);
  if (idx < 0) return false;
  mailSchedules.splice(idx, 1);
  return true;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export async function dispatchScheduleNow(id: string): Promise<{ delivered: boolean; mode: string; message: string; previewHtml?: string }> {
  const schedule = mailSchedules.find((s) => s.id === id);
  if (!schedule) {
    throw new Error('Schedule not found');
  }

  const cfg = getWorkspaceConfig();
  const kpis = computeKpis({});
  const grid = queryGridPage({
    filters: {},
    page: 1,
    pageSize: 200,
    selectedColumns: cfg.selectedColumns,
    formulas: cfg.formulas,
    joins: cfg.joins,
  });

  const formulaNameSet = new Set((cfg.formulas || []).map((f) => f.name));
  const colHeaderMap = new Map<string, string>();
  if (grid.rows.length > 0) {
    for (const k of Object.keys(grid.rows[0])) {
      if (!k.startsWith('_')) {
        const isCalc = formulaNameSet.has(k);
        colHeaderMap.set(k, isCalc ? `${k} (fx)` : k);
      }
    }
  }

  const exportRows = schedule.columns && schedule.columns.length > 0
    ? grid.rows.map((r) => {
        const filtered: Record<string, string | number> = {};
        for (const col of schedule.columns!) {
          const baseCol = col.replace(/\s*\(fx\)\s*$/i, '').trim();
          if (r[col] !== undefined) {
            filtered[col] = r[col];
          } else if (r[baseCol] !== undefined) {
            filtered[col] = r[baseCol];
          }
        }
        return filtered;
      })
    : grid.rows.map((r) => {
        const mapped: Record<string, string | number> = {};
        for (const [k, v] of Object.entries(r)) {
          if (!k.startsWith('_')) {
            const h = colHeaderMap.get(k) || k;
            mapped[h] = v;
          }
        }
        return mapped;
      });

  const tableHeaders = exportRows.length > 0 ? Object.keys(exportRows[0]) : [];
  const previewRows = exportRows.slice(0, 30);

  const dataTableHtml = tableHeaders.length > 0 ? `
    <div style="margin-top: 20px; overflow-x: auto;">
      <div style="display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 8px;">
        <h3 style="font-size: 14px; font-weight: 600; color: #0f172a; margin: 0;">Data Grid (Virtualized Pagination) Report</h3>
        <span style="font-size: 11px; color: #64748b;">Showing ${previewRows.length} of ${grid.totalRows.toLocaleString()} rows</span>
      </div>
      <table style="width: 100%; border-collapse: collapse; font-size: 11px; border: 1px solid #cbd5e1;">
        <thead>
          <tr style="background-color: #f8fafc; border-bottom: 2px solid #cbd5e1;">
            ${tableHeaders.map((h) => `<th style="padding: 6px 10px; text-align: left; border: 1px solid #e2e8f0; font-weight: 600; color: #334155; font-size: 11px;">${escapeHtml(h)}</th>`).join('')}
          </tr>
        </thead>
        <tbody>
          ${previewRows.map((r) => `
            <tr style="border-bottom: 1px solid #f1f5f9;">
              ${tableHeaders.map((h) => {
                const val = r[h] ?? '';
                const isNum = typeof val === 'number';
                return `<td style="padding: 5px 10px; border: 1px solid #e2e8f0; ${isNum ? 'text-align: right; font-family: monospace;' : ''}">${escapeHtml(String(val))}</td>`;
              }).join('')}
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>
  ` : '';

  const htmlDigest = `
    <div style="font-family: 'Segoe UI', Arial, sans-serif; max-width: 860px; margin: 0 auto; color: #0f172a;">
      <h2 style="margin-bottom: 4px;">${escapeHtml(schedule.name)}</h2>
      <p style="color: #64748b; font-size: 13px; margin-top: 0;">Frequency: ${escapeHtml(schedule.frequency)} · Format: ${escapeHtml(schedule.format)} · Provider: ${escapeHtml(schedule.provider)}${schedule.columns && schedule.columns.length > 0 ? ` · Columns: ${escapeHtml(schedule.columns.join(', '))}` : ''}</p>
      <table style="width: 100%; border-collapse: collapse; margin: 16px 0;">
        <tr>
          <td style="padding: 12px; border: 1px solid #e2e8f0;"><strong>Total Loss</strong><br/>₹${(kpis.totalLoss / 1e7).toFixed(2)} Cr</td>
          <td style="padding: 12px; border: 1px solid #e2e8f0;"><strong>Total Recovery</strong><br/>₹${(kpis.totalRecovery / 1e7).toFixed(2)} Cr</td>
          <td style="padding: 12px; border: 1px solid #e2e8f0;"><strong>Loss %</strong><br/>${kpis.lossPct}%</td>
          <td style="padding: 12px; border: 1px solid #e2e8f0;"><strong>Recovery %</strong><br/>${kpis.recoveryPct}%</td>
        </tr>
      </table>
      <p style="font-size: 12px; color: #64748b;">Generated across ${kpis.totalRecords.toLocaleString()} active rows.</p>
      ${dataTableHtml}
    </div>
  `;

  const attachments: Array<{ filename: string; content: Buffer | string; contentType?: string }> = [];
  if (schedule.format === 'CSV') {
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const csv = XLSX.utils.sheet_to_csv(ws);
    attachments.push({ filename: 'enterprise-analytics-export.csv', content: csv, contentType: 'text/csv' });
  } else if (schedule.format === 'Excel') {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(exportRows);
    XLSX.utils.book_append_sheet(wb, ws, 'Analytics Report');
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
    attachments.push({
      filename: 'enterprise-analytics-report.xlsx',
      content: buf,
      contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }

  const smtpHost = process.env.SMTP_HOST;
  const smtpUser = process.env.SMTP_USER;
  const smtpPass = process.env.SMTP_PASS;

  schedule.lastRunAt = new Date().toISOString();

  if (smtpHost && smtpUser && smtpPass) {
    const transporter = nodemailer.createTransport({
      host: smtpHost,
      port: Number(process.env.SMTP_PORT || 587),
      secure: process.env.SMTP_SECURE === 'true',
      auth: { user: smtpUser, pass: smtpPass },
    });

    await transporter.sendMail({
      from: process.env.MAIL_FROM || smtpUser,
      to: schedule.recipients.join(', '),
      subject: `[Analytics Portal] ${schedule.name}`,
      html: htmlDigest,
      attachments,
    });

    schedule.lastStatus = `Delivered via ${schedule.provider} SMTP to ${schedule.recipients.length} recipient(s)`;
    return {
      delivered: true,
      mode: 'smtp-live',
      message: schedule.lastStatus,
      previewHtml: htmlDigest,
    };
  }

  schedule.lastStatus = `Rendered ${schedule.format} payload (${schedule.provider} relay ready; configure SMTP_* env vars for live dispatch)`;
  return {
    delivered: true,
    mode: 'preview-rendered',
    message: schedule.lastStatus,
    previewHtml: htmlDigest,
  };
}
