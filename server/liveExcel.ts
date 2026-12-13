import crypto from 'node:crypto';
import dns from 'node:dns/promises';
import net from 'node:net';
import * as XLSX from 'xlsx';

const MAX_BYTES = 15 * 1024 * 1024; // 15 MB download cap

function isPrivateOrReservedIp(ip: string): boolean {
  const normalized = ip.trim().toLowerCase();
  if (!normalized) return true;

  if (normalized.startsWith('::ffff:')) {
    const v4 = normalized.slice(7);
    if (net.isIPv4(v4)) return isPrivateOrReservedIp(v4);
  }

  if (net.isIPv4(normalized)) {
    const parts = normalized.split('.').map(Number);
    if (parts.length !== 4 || parts.some((n) => Number.isNaN(n) || n < 0 || n > 255)) return true;
    const [a, b] = parts;
    if (a === 0 || a === 10 || a === 127) return true; // 0.0.0.0/8, 10.0.0.0/8, 127.0.0.0/8
    if (a === 169 && b === 254) return true; // link-local / cloud metadata 169.254.0.0/16
    if (a === 172 && b >= 16 && b <= 31) return true; // 172.16.0.0/12
    if (a === 192 && b === 168) return true; // 192.168.0.0/16
    if (a === 100 && b >= 64 && b <= 127) return true; // CGNAT 100.64.0.0/10
    if (a >= 224) return true; // multicast / reserved
    return false;
  }

  if (net.isIPv6(normalized)) {
    if (normalized === '::' || normalized === '::1') return true;
    if (normalized.startsWith('fe80:') || normalized.startsWith('fc') || normalized.startsWith('fd')) {
      return true;
    }
    return false;
  }

  return true;
}

export async function validateSafeExternalUrl(rawUrl: string): Promise<URL> {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    throw new Error('Please enter a valid URL starting with https:// or http://.');
  }

  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    throw new Error('Only http:// and https:// URLs are supported for live file sync.');
  }

  const host = parsed.hostname.toLowerCase();
  if (!host || host === 'localhost' || host.endsWith('.localhost') || host.endsWith('.local') || host.endsWith('.internal')) {
    throw new Error('Private or localhost network URLs are blocked for security.');
  }

  if (net.isIP(host)) {
    if (isPrivateOrReservedIp(host)) {
      throw new Error('Private or internal IP addresses cannot be polled.');
    }
    return parsed;
  }

  const resolved = await dns.lookup(host, { all: true }).catch(() => []);
  if (!resolved.length) {
    throw new Error(`Unable to resolve hostname "${host}".`);
  }
  for (const addr of resolved) {
    if (isPrivateOrReservedIp(addr.address)) {
      throw new Error('Target hostname resolves to a restricted private or metadata IP address.');
    }
  }

  return parsed;
}

export function normalizeCloudSpreadsheetUrl(rawUrl: string): string {
  const trimmed = rawUrl.trim();
  // Google Sheets share link -> direct XLSX export URL
  const gSheetMatch = trimmed.match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (gSheetMatch && !trimmed.includes('/export')) {
    const gidMatch = trimmed.match(/[?&#]gid=([0-9]+)/);
    const gidParam = gidMatch ? `&gid=${gidMatch[1]}` : '';
    return `https://docs.google.com/spreadsheets/d/${gSheetMatch[1]}/export?format=xlsx${gidParam}`;
  }

  // OneDrive / SharePoint direct download hint
  try {
    const u = new URL(trimmed);
    const host = u.hostname.toLowerCase();
    if ((host.includes('sharepoint.com') || host.includes('onedrive.live.com') || host === '1drv.ms') && !u.searchParams.has('download')) {
      u.searchParams.set('download', '1');
      return u.toString();
    }
  } catch {
    // ignore URL normalization error; validator will report
  }

  return trimmed;
}

async function fetchWithValidatedRedirects(initialUrl: string): Promise<Buffer> {
  let currentUrl = initialUrl;

  for (let hop = 0; hop < 4; hop++) {
    const safeUrl = await validateSafeExternalUrl(currentUrl);
    const resp = await fetch(safeUrl.toString(), {
      method: 'GET',
      redirect: 'manual',
      signal: AbortSignal.timeout(15_000),
      headers: {
        Accept: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel, text/csv, */*',
        'User-Agent': 'EnterpriseAnalyticsPortal/1.0',
      },
    });

    if (resp.status >= 300 && resp.status < 400) {
      const location = resp.headers.get('location');
      if (!location) {
        throw new Error(`Remote server returned redirect (${resp.status}) with no target URL.`);
      }
      currentUrl = new URL(location, safeUrl).toString();
      continue;
    }

    if (!resp.ok) {
      throw new Error(`Remote file download failed with HTTP ${resp.status}. Make sure the file link is publicly accessible or shared.`);
    }

    const contentLength = Number(resp.headers.get('content-length') || 0);
    if (contentLength > MAX_BYTES) {
      throw new Error('Remote workbook exceeds the 15 MB live-sync limit.');
    }

    const arrayBuf = await resp.arrayBuffer();
    if (arrayBuf.byteLength > MAX_BYTES) {
      throw new Error('Remote workbook exceeds the 15 MB live-sync limit.');
    }
    if (arrayBuf.byteLength === 0) {
      throw new Error('Remote file returned empty content.');
    }

    const contentType = (resp.headers.get('content-type') || '').toLowerCase();
    if (contentType.includes('text/html')) {
      throw new Error('The link returned an HTML sign-in or preview page instead of an .xlsx/.csv file. Use a direct download or export link.');
    }

    return Buffer.from(arrayBuf);
  }

  throw new Error('Too many redirects while downloading live spreadsheet.');
}

export async function fetchAndParseRemoteWorkbook(params: {
  url: string;
  sheetName?: string;
  sheetNames?: string[];
  syncAllSheets?: boolean;
}): Promise<{
  normalizedUrl: string;
  contentHash: string;
  availableSheets: string[];
  activeSheet: string;
  rows: Array<Record<string, unknown>>;
  sheets: Array<{ name: string; rows: Array<Record<string, unknown>> }>;
}> {
  const normalizedUrl = normalizeCloudSpreadsheetUrl(params.url);
  const buffer = await fetchWithValidatedRedirects(normalizedUrl);
  const contentHash = crypto.createHash('sha256').update(buffer).digest('hex');

  const wb = XLSX.read(buffer, { type: 'buffer' });
  const availableSheets = wb.SheetNames || [];
  if (availableSheets.length === 0) {
    throw new Error('No worksheets found inside the remote file.');
  }

  const requestedList =
    params.sheetNames && params.sheetNames.length > 0
      ? params.sheetNames.filter((s) => availableSheets.includes(s))
      : params.sheetName && availableSheets.includes(params.sheetName) && !params.syncAllSheets
        ? [params.sheetName]
        : params.syncAllSheets === false
          ? [availableSheets[0]]
          : availableSheets;

  const parsedSheets: Array<{ name: string; rows: Array<Record<string, unknown>> }> = [];
  for (const name of requestedList) {
    const sheet = wb.Sheets[name];
    if (!sheet) continue;
    const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet);
    const rows = rawRows.filter((r) =>
      Object.values(r).some((v) => v !== null && v !== undefined && String(v).trim() !== '')
    );
    if (rows.length > 0) {
      parsedSheets.push({ name, rows });
    }
  }

  if (parsedSheets.length === 0) {
    const targetDesc = requestedList.length === 1 ? `"${requestedList[0]}"` : 'any worksheet';
    throw new Error(`No data rows detected in ${targetDesc}.`);
  }

  return {
    normalizedUrl,
    contentHash,
    availableSheets,
    activeSheet: parsedSheets[0].name,
    rows: parsedSheets[0].rows,
    sheets: parsedSheets,
  };
}
