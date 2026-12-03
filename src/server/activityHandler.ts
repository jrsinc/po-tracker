/**
 * Shared activity database: the /api/activity endpoint (Cloudflare Pages Function + D1).
 * Pure logic with injected dependencies, so it can be unit tested. The Pages wrapper is functions/api/activity.ts.
 *
 * Who is calling is never taken from the request body: the caller sends their Microsoft Graph sign-in token,
 * the server asks Microsoft who it belongs to (GET /me), and only people in the company's tenant are accepted.
 */

/** The small part of Cloudflare D1 that is used. */
export interface D1Like {
  prepare(sql: string): { bind(...values: unknown[]): D1StatementLike };
  batch(statements: D1StatementLike[]): Promise<{ meta?: { changes?: number } }[]>;
  exec(sql: string): Promise<unknown>;
}
export interface D1StatementLike {
  all<T>(): Promise<{ results: T[] }>;
  run(): Promise<unknown>;
}

export interface ActivityEnv {
  DB?: D1Like;
  /** Tenant GUID; only tokens from this tenant are accepted. */
  TENANT_ID?: string;
  /** Optional comma-separated emails allowed to read the log. Empty = everyone in the tenant. */
  READERS?: string;
}

export interface Caller {
  person: string;
  email: string;
}

export interface HandlerDeps {
  /** Returns who owns the token (Graph GET /me), or null if Microsoft rejects it. */
  whoAmI(token: string): Promise<{ displayName?: string; mail?: string | null; userPrincipalName?: string } | null>;
  now(): number;
}

export interface ApiRequest {
  method: string;
  authorization: string | null;
  /** Query parameters. */
  query: URLSearchParams;
  /** Parsed JSON body for POST. */
  body?: unknown;
}

export interface ApiResponse {
  status: number;
  body: unknown;
}

export interface IncomingEvent {
  id: number;
  at: number;
  action: string;
  po?: string | null;
  details?: string | null;
  level?: string;
}

export interface ServerActivityRow {
  id: string;
  at: string;
  person: string;
  action: string;
  po: string;
  details: string;
  device: string;
  level: 'info' | 'warn' | 'error';
}

/** Most events accepted in one upload. */
export const MAX_EVENTS_PER_POST = 200;
/** Most events returned in one read. */
export const MAX_EVENTS_PER_READ = 5000;

export const SCHEMA_SQL = `CREATE TABLE IF NOT EXISTS events (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  device_key TEXT NOT NULL,
  local_id INTEGER NOT NULL,
  at INTEGER NOT NULL,
  received INTEGER NOT NULL,
  person TEXT NOT NULL,
  email TEXT NOT NULL,
  action TEXT NOT NULL,
  po TEXT NOT NULL DEFAULT '',
  details TEXT NOT NULL DEFAULT '',
  device TEXT NOT NULL DEFAULT '',
  level TEXT NOT NULL DEFAULT 'info',
  UNIQUE (device_key, local_id, at)
);
CREATE INDEX IF NOT EXISTS events_at ON events (at);`;

const json = (status: number, body: unknown): ApiResponse => ({ status, body });
const str = (v: unknown, max: number) => (typeof v === 'string' ? v.slice(0, max) : '');
const level = (v: unknown): 'info' | 'warn' | 'error' => (v === 'warn' || v === 'error' ? v : 'info');

/** Reads the tenant id ("tid") from a JWT, without checking it: only used after Microsoft has accepted the token. */
export function tokenTenant(token: string): string | null {
  const part = token.split('.')[1];
  if (!part) return null;
  try {
    const b64 = part.replace(/-/g, '+').replace(/_/g, '/');
    const claims = JSON.parse(atob(b64 + '='.repeat((4 - (b64.length % 4)) % 4))) as { tid?: unknown };
    return typeof claims.tid === 'string' ? claims.tid : null;
  } catch {
    return null;
  }
}

/** Remembers checked tokens for a few minutes, so Microsoft is not asked on every call. */
const CALLER_CACHE = new Map<string, { caller: Caller; until: number }>();
const CACHE_MS = 5 * 60_000;

export async function authenticate(req: ApiRequest, env: ActivityEnv, deps: HandlerDeps): Promise<Caller | ApiResponse> {
  const token = /^Bearer\s+(.+)$/i.exec(req.authorization ?? '')?.[1]?.trim();
  if (!token) return json(401, { error: 'Sign in first.' });
  const cached = CALLER_CACHE.get(token);
  if (cached && cached.until > deps.now()) return cached.caller;

  const me = await deps.whoAmI(token);
  if (!me) return json(401, { error: 'Your sign-in has expired. Sign in again.' });
  const tenant = (env.TENANT_ID ?? '').trim().toLowerCase();
  if (!tenant) return json(503, { error: 'not-configured', message: 'TENANT_ID is not set on the server.' });
  if ((tokenTenant(token) ?? '').toLowerCase() !== tenant) return json(403, { error: 'This account is not in the company tenant.' });

  const email = (me.mail ?? me.userPrincipalName ?? '').toLowerCase();
  const caller = { email, person: `${me.displayName ?? email}${email && me.displayName ? ` <${email}>` : ''}` || 'Unknown' };
  if (CALLER_CACHE.size > 500) CALLER_CACHE.clear();
  CALLER_CACHE.set(token, { caller, until: deps.now() + CACHE_MS });
  return caller;
}

let schemaReady = false;
async function ensureSchema(db: D1Like): Promise<void> {
  if (schemaReady) return;
  // D1 exec runs one statement per line.
  await db.exec(SCHEMA_SQL.replace(/\n\s*/g, ' ').replace(/; /g, ';\n'));
  schemaReady = true;
}

export async function handleActivity(req: ApiRequest, env: ActivityEnv, deps: HandlerDeps): Promise<ApiResponse> {
  if (!env.DB) return json(503, { error: 'not-configured', message: 'The activity database is not connected (DB binding).' });
  const auth = await authenticate(req, env, deps);
  if ('status' in auth) return auth;
  const db = env.DB;
  await ensureSchema(db);

  if (req.method === 'POST') {
    const body = (req.body ?? {}) as { deviceKey?: unknown; device?: unknown; events?: unknown };
    const deviceKey = str(body.deviceKey, 100);
    if (!deviceKey) return json(400, { error: 'deviceKey is required.' });
    const events = Array.isArray(body.events) ? (body.events as IncomingEvent[]).slice(0, MAX_EVENTS_PER_POST) : [];
    const device = str(body.device, 255);
    const valid = events.filter((e) => Number.isInteger(e?.id) && Number.isFinite(e?.at) && typeof e?.action === 'string' && e.action);
    if (valid.length) {
      const received = deps.now();
      await db.batch(
        valid.map((e) =>
          db
            .prepare(
              'INSERT OR IGNORE INTO events (device_key, local_id, at, received, person, email, action, po, details, device, level) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
            )
            .bind(deviceKey, e.id, Math.round(e.at), received, auth.person, auth.email, str(e.action, 255), str(e.po, 255), str(e.details, 4000), device, level(e.level)),
        ),
      );
    }
    // Already-saved events (a retry) are ignored by the database and still count as saved.
    return json(200, { saved: valid.map((e) => e.id) });
  }

  if (req.method === 'GET') {
    const readers = (env.READERS ?? '')
      .split(',')
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean);
    if (readers.length && !readers.includes(auth.email)) return json(403, { error: 'You are not allowed to read the activity log.' });
    const from = Date.parse(req.query.get('from') ?? '');
    const max = Math.min(Number(req.query.get('max')) || MAX_EVENTS_PER_READ, MAX_EVENTS_PER_READ);
    const { results } = await db
      .prepare('SELECT id, at, person, action, po, details, device, level FROM events WHERE at >= ? ORDER BY at DESC, id DESC LIMIT ?')
      .bind(Number.isFinite(from) ? from : 0, max)
      .all<{ id: number; at: number; person: string; action: string; po: string; details: string; device: string; level: string }>();
    const rows: ServerActivityRow[] = results.map((r) => ({
      id: `s${r.id}`,
      at: new Date(r.at).toISOString(),
      person: r.person,
      action: r.action,
      po: r.po,
      details: r.details,
      device: r.device,
      level: level(r.level),
    }));
    return json(200, { rows });
  }

  return json(405, { error: 'Method not allowed.' });
}

/** For tests. */
export function resetActivityServerState(): void {
  CALLER_CACHE.clear();
  schemaReady = false;
}
