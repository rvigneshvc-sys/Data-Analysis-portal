import crypto from 'node:crypto';
import type { Request, Response, NextFunction } from 'express';
import type { AuditLogEntry, AuthUser, UserRole } from '../src/types/analytics.ts';

function resolveSessionSigningSecret(): string {
  if (process.env.SESSION_SECRET && process.env.SESSION_SECRET.trim().length > 0) {
    return process.env.SESSION_SECRET.trim();
  }
  const kvToken = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;
  if (kvToken && kvToken.trim().length > 0) {
    return crypto.createHmac('sha256', kvToken.trim()).update('enterprise-analytics-session-v1').digest('hex');
  }
  return crypto.randomBytes(32).toString('hex');
}

const SESSION_SIGNING_SECRET = resolveSessionSigningSecret();

const VALID_ROLES: UserRole[] = ['Admin', 'Executive', 'Analyst', 'Viewer'];
const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

const ENTERPRISE_DIRECTORY: AuthUser[] = [
  {
    id: 'usr-admin-01',
    name: 'Vignesh R.',
    email: 'rvignesh.vc@flipkart.com',
    role: 'Admin',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: ['*'],
    authMethod: process.env.AZURE_CLIENT_ID ? 'entra-id' : 'enterprise-sso',
    isPrimary: true,
  },
  {
    id: 'usr-exec-02',
    name: 'Ananya Sharma',
    email: 'ananya.sharma@enterprise.com',
    role: 'Executive',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: ['*'],
    authMethod: 'enterprise-sso',
  },
  {
    id: 'usr-analyst-03',
    name: 'Karthik Nair',
    email: 'karthik.nair@enterprise.com',
    role: 'Analyst',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: ['*'],
    authMethod: 'enterprise-sso',
  },
  {
    id: 'usr-viewer-04',
    name: 'Meera Iyer',
    email: 'meera.iyer@enterprise.com',
    role: 'Viewer',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: [],
    authMethod: 'enterprise-sso',
  },
];

const auditLogs: AuditLogEntry[] = [];

export function recordAuditLog(entry: Omit<AuditLogEntry, 'id' | 'timestamp'>): AuditLogEntry {
  const created: AuditLogEntry = {
    id: `aud-${Date.now()}-${Math.floor(Math.random() * 1000)}`,
    timestamp: new Date().toISOString(),
    ...entry,
  };
  auditLogs.unshift(created);
  if (auditLogs.length > 200) auditLogs.pop();
  return created;
}

export function getAuditLogs(): AuditLogEntry[] {
  return auditLogs;
}

export function clearAuditLogs(): void {
  auditLogs.length = 0;
}

export function getDirectoryUsers(): AuthUser[] {
  return ENTERPRISE_DIRECTORY;
}

export function exportAuthState(): { directoryUsers: AuthUser[]; auditLogs: AuditLogEntry[] } {
  return {
    directoryUsers: ENTERPRISE_DIRECTORY.map((u) => ({ ...u })),
    auditLogs: auditLogs.map((l) => ({ ...l })),
  };
}

export function hydrateAuthState(state: {
  directoryUsers?: AuthUser[];
  auditLogs?: AuditLogEntry[];
}): void {
  if (Array.isArray(state.directoryUsers) && state.directoryUsers.length > 0) {
    const primary = ENTERPRISE_DIRECTORY.find((u) => u.id === 'usr-admin-01');
    const incoming = state.directoryUsers.filter((u) => u && u.id && u.email && u.role);
    const hasPrimary = incoming.some((u) => u.id === 'usr-admin-01');
    ENTERPRISE_DIRECTORY.length = 0;
    if (!hasPrimary && primary) {
      ENTERPRISE_DIRECTORY.push({ ...primary });
    }
    for (const u of incoming) {
      ENTERPRISE_DIRECTORY.push({
        ...u,
        isPrimary: u.id === 'usr-admin-01' ? true : u.isPrimary,
      });
    }
  }
  if (Array.isArray(state.auditLogs)) {
    auditLogs.length = 0;
    for (const entry of state.auditLogs.slice(0, 200)) {
      auditLogs.push({ ...entry });
    }
  }
}

export function addDirectoryUser(input: { name: string; email: string; role: UserRole }): AuthUser {
  const cleanName = input.name.trim().slice(0, 80);
  const cleanEmail = input.email.trim().toLowerCase().slice(0, 120);

  if (!cleanName) {
    throw new Error('Full name is required.');
  }
  if (!EMAIL_PATTERN.test(cleanEmail)) {
    throw new Error('Please enter a valid email address.');
  }
  if (!VALID_ROLES.includes(input.role)) {
    throw new Error('Invalid role specified.');
  }
  if (ENTERPRISE_DIRECTORY.some((u) => u.email.toLowerCase() === cleanEmail)) {
    throw new Error(`A user with email ${cleanEmail} already exists in the directory.`);
  }

  const created: AuthUser = {
    id: `usr-${Date.now()}-${Math.floor(Math.random() * 1000)}`,
    name: cleanName,
    email: cleanEmail,
    role: input.role,
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: input.role === 'Viewer' ? [] : ['*'],
    authMethod: process.env.AZURE_CLIENT_ID ? 'entra-id' : 'enterprise-sso',
  };

  ENTERPRISE_DIRECTORY.push(created);
  return created;
}

export function updateDirectoryUserRole(userId: string, newRole: UserRole): AuthUser {
  if (!VALID_ROLES.includes(newRole)) {
    throw new Error('Invalid role specified.');
  }
  const target = ENTERPRISE_DIRECTORY.find((u) => u.id === userId);
  if (!target) {
    throw new Error('User not found in directory.');
  }

  if (target.role === 'Admin' && newRole !== 'Admin') {
    const adminCount = ENTERPRISE_DIRECTORY.filter((u) => u.role === 'Admin').length;
    if (adminCount <= 1) {
      throw new Error('At least one Admin must remain in the directory.');
    }
  }

  target.role = newRole;
  target.allowedModels = newRole === 'Viewer' ? [] : ['*'];
  return target;
}

export function removeDirectoryUser(userId: string, actorId?: string): boolean {
  const idx = ENTERPRISE_DIRECTORY.findIndex((u) => u.id === userId);
  if (idx === -1) return false;

  const target = ENTERPRISE_DIRECTORY[idx];
  if (target.isPrimary) {
    throw new Error('The primary Admin account cannot be removed.');
  }
  if (actorId && target.id === actorId) {
    throw new Error('You cannot remove your currently active session user.');
  }
  if (target.role === 'Admin') {
    const adminCount = ENTERPRISE_DIRECTORY.filter((u) => u.role === 'Admin').length;
    if (adminCount <= 1) {
      throw new Error('At least one Admin must remain in the directory.');
    }
  }

  ENTERPRISE_DIRECTORY.splice(idx, 1);
  return true;
}

export function signSessionToken(user: AuthUser): string {
  const payload = Buffer.from(
    JSON.stringify({
      sub: user.id,
      email: user.email,
      role: user.role,
      exp: Date.now() + 1000 * 60 * 60 * 12,
    })
  ).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SIGNING_SECRET).update(payload).digest('base64url');
  return `${payload}.${sig}`;
}

export function verifySessionToken(token: string): AuthUser | null {
  try {
    const [payload, sig] = token.split('.');
    if (!payload || !sig) return null;
    const expectedSig = crypto.createHmac('sha256', SESSION_SIGNING_SECRET).update(payload).digest('base64url');
    const a = Buffer.from(sig);
    const b = Buffer.from(expectedSig);
    if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
    const parsed = JSON.parse(Buffer.from(payload, 'base64url').toString('utf8')) as { sub: string; exp: number };
    if (Date.now() > parsed.exp) return null;
    return ENTERPRISE_DIRECTORY.find((u) => u.id === parsed.sub) ?? null;
  } catch {
    return null;
  }
}

export interface AuthedRequest extends Request {
  user?: AuthUser;
}

export function attachAuthUser(req: AuthedRequest, _res: Response, next: NextFunction): void {
  const authHeader = req.headers.authorization;
  let token = authHeader?.startsWith('Bearer ') ? authHeader.slice(7).trim() : '';
  // EventSource cannot attach custom Authorization headers; allow token query solely on SSE events stream
  if (!token && req.path === '/api/workspace/events' && typeof req.query?.token === 'string') {
    token = req.query.token.trim();
  }
  if (token) {
    const verified = verifySessionToken(token);
    if (verified) {
      req.user = verified;
    }
  }
  next();
}

export function requireAuth(req: AuthedRequest, res: Response, next: NextFunction): void {
  if (!req.user) {
    res.status(401).json({ error: 'Authentication required. Sign in via Entra ID / Enterprise SSO.' });
    return;
  }
  next();
}

export function requireRole(roles: UserRole[]) {
  return (req: AuthedRequest, res: Response, next: NextFunction): void => {
    if (!req.user) {
      res.status(401).json({ error: 'Authentication required.' });
      return;
    }
    if (!roles.includes(req.user.role)) {
      recordAuditLog({
        actorEmail: req.user.email,
        actorRole: req.user.role,
        action: 'RBAC_DENIED',
        resource: req.path,
        details: `Role ${req.user.role} lacks required permission (${roles.join(', ')})`,
        status: 'DENIED',
      });
      res.status(403).json({ error: `Access denied for role ${req.user.role}.` });
      return;
    }
    next();
  };
}
