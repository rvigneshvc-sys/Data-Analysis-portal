import type { IncomingMessage, ServerResponse } from 'node:http';
import { createApp } from '../server/app.ts';

const app = createApp();

export default function handler(req: IncomingMessage, res: ServerResponse) {
  const rawUrl = req.url || '/';
  const parsed = new URL(rawUrl, 'http://localhost');
  const pathValues = parsed.searchParams.getAll('__path');

  if (parsed.searchParams.has('__path')) {
    parsed.searchParams.delete('__path');
  }

  const remainingQs = parsed.searchParams.toString();

  if (parsed.pathname === '/api/index' || parsed.pathname === '/api/index.ts') {
    const headerUri =
      (req.headers['x-vercel-original-uri'] as string | undefined) ||
      (req.headers['x-forwarded-uri'] as string | undefined);

    if (headerUri && headerUri.startsWith('/api/') && !headerUri.startsWith('/api/index')) {
      req.url = headerUri;
    } else if (pathValues.length > 0) {
      const joined = pathValues
        .join('/')
        .replace(/^\/+/, '');
      req.url = `/api/${joined}${remainingQs ? `?${remainingQs}` : ''}`;
    } else {
      req.url = `/api${remainingQs ? `?${remainingQs}` : ''}`;
    }
  } else {
    req.url = `${parsed.pathname}${remainingQs ? `?${remainingQs}` : ''}`;
  }

  if (req.readableEnded && 'body' in req && (req as IncomingMessage & { body?: unknown }).body !== undefined) {
    (req as IncomingMessage & { _body?: boolean })._body = true;
  }

  return app(req, res);
}
