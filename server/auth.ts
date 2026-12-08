import crypto from 'node:crypto';
import type { Request, Response, NextFunction } from 'express';
import type { AuditLogEntry, AuthUser, UserRole } from '../src/types/analytics.ts';

const SESSION_SIGNING_SECRET = process.env.SESSION_SECRET || crypto.randomBytes(32).toString('hex');

const ENTERPRISE_DIRECTORY: AuthUser[] = [
  {
    id: 'usr-admin-01',
    name: 'Vignesh R.',
    email: 'rvignesh.vc@flipkart.com',
    role: 'Admin',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: ['loss-summary-model', 'inventory-model', 'disposal-model', 'recovery-model', 'sr-model'],
    authMethod: process.env.AZURE_CLIENT_ID ? 'entra-id' : 'enterprise-sso',
  },
  {
    id: 'usr-exec-02',
    name: 'Ananya Sharma',
    email: 'ananya.sharma@enterprise.com',
    role: 'Executive',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: ['loss-summary-model', 'recovery-model', 'sr-model'],
    authMethod: 'enterprise-sso',
  },
  {
    id: 'usr-analyst-03',
    name: 'Karthik Nair',
    email: 'karthik.nair@enterprise.com',
    role: 'Analyst',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: ['loss-summary-model', 'inventory-model', 'disposal-model', 'recovery-model'],
    authMethod: 'enterprise-sso',
  },
  {
    id: 'usr-viewer-04',
    name: 'Meera Iyer',
    email: 'meera.iyer@enterprise.com',
    role: 'Viewer',
    tenantId: process.env.AZURE_TENANT_ID || 'ent-tenant-84a2-99c1',
    allowedModels: ['loss-summary-model'],
    authMethod: 'enterprise-sso',
  },
];

const auditLogs: AuditLogEntry[] = [
  {
    id: 'aud-1001',
    timestamp: new Date(Date.now() - 1000 * 60 * 18).toISOString(),
    actorEmail: 'rvignesh.vc@flipkart.com',
    actorRole: 'Admin',
    action: 'MODEL_SYNC',
    resource: 'Loss Summary Model + Recovery Model',
    details: 'Refreshed columnar Arrow partition cache (18.4M rows indexed)',
    status: 'SUCCESS',
  },
  {
    id: 'aud-1002',
    timestamp: new Date(Date.now() - 1000 * 60 * 11).toISOString(),
    actorEmail: 'karthik.nair@enterprise.com',
    actorRole: 'Analyst',
    action: 'DAX_EXECUTE',
    resource: 'SELECTCOLUMNS Cross-Model Join',
    details: 'Joined Loss Summary x SR Model on FSN (INNER JOIN)',
    status: 'SUCCESS',
  },
  {
    id: 'aud-1003',
    timestamp: new Date(Date.now() - 1000 * 60 * 4).toISOString(),
    actorEmail: 'meera.iyer@enterprise.com',
    actorRole: 'Viewer',
    action: 'MODEL_ACCESS',
    resource: 'Disposal Model',
    details: 'Blocked access to Disposal Model (Viewer role restricted to Loss Summary)',
    status: 'DENIED',
  },
];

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

export function getDirectoryUsers(): AuthUser[] {
  return ENTERPRISE_DIRECTORY;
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
  if (authHeader?.startsWith('Bearer ')) {
    const token = authHeader.slice(7).trim();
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
