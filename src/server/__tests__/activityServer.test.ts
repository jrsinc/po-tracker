import { DatabaseSync } from 'node:sqlite';
import { ActivityServer, ActivityServerUnavailableError, activityServerUrl } from '../../audit/activityServer';
import type { QueuedAuditEvent } from '../../db/repositories/audit';
import { handleActivity, resetActivityServerState, tokenTenant, type ActivityEnv, type D1Like, type HandlerDeps } from '../activityHandler';

const TENANT = '11111111-2222-3333-4444-555555555555';

/** A Cloudflare D1 stand-in over Node's SQLite. */
function fakeD1(): D1Like {
  const db = new DatabaseSync(':memory:');
  const stmt = (sql: string, values: unknown[]) => ({
    async all<T>() {
      return { results: db.prepare(sql).all(...(values as never[])) as T[] };
    },
    async run() {
      return db.prepare(sql).run(...(values as never[]));
    },
  });
  return {
    prepare: (sql) => ({ bind: (...values) => stmt(sql, values) }),
    async batch(statements) {
      for (const s of statements) await s.run();
      return [];
    },
    async exec(sql) {
      for (const line of sql.split('\n')) if (line.trim()) db.exec(line);
    },
  };
}

const jwt = (claims: object) => `x.${Buffer.from(JSON.stringify(claims)).toString('base64url')}.y`;
const PAT = jwt({ tid: TENANT, n: 'pat' });
const VED = jwt({ tid: TENANT, n: 'ved' });
const OUTSIDER = jwt({ tid: '99999999-2222-3333-4444-555555555555' });

const people: Record<string, { displayName: string; mail: string }> = {
  [PAT]: { displayName: 'Pat Shah', mail: 'Pat@jrs.com' },
  [VED]: { displayName: 'Ved', mail: 'ved@jrs.com' },
  [OUTSIDER]: { displayName: 'Eve', mail: 'eve@other.com' },
};

let env: ActivityEnv;
let deps: HandlerDeps;
let whoAmICalls = 0;

beforeEach(() => {
  resetActivityServerState();
  env = { DB: fakeD1(), TENANT_ID: TENANT };
  whoAmICalls = 0;
  deps = {
    whoAmI: async (t) => {
      whoAmICalls++;
      return people[t] ?? null;
    },
    now: () => 1_000_000,
  };
});

const post = (token: string, body: unknown) => handleActivity({ method: 'POST', authorization: `Bearer ${token}`, query: new URLSearchParams(), body }, env, deps);
const get = (token: string, from = '1970-01-01T00:00:00Z') =>
  handleActivity({ method: 'GET', authorization: `Bearer ${token}`, query: new URLSearchParams({ from }) }, env, deps);
const ev = (id: number, at: number, action = 'Edited', extra: object = {}) => ({ id, at, action, po: '901', details: 'Status: A → B', level: 'info', ...extra });

describe('shared activity database (server)', () => {
  it('saves events with the person Microsoft says signed in, and returns everyone’s events newest first', async () => {
    expect(await post(PAT, { deviceKey: 'd1', device: 'Web · Edge', events: [ev(1, 1000), ev(2, 3000, 'Saved to SharePoint')] })).toEqual({ status: 200, body: { saved: [1, 2] } });
    // A body cannot pretend to be someone else: the person comes from the token.
    await post(VED, { deviceKey: 'd2', device: 'Android', events: [ev(1, 2000, 'Deleted PO', { level: 'warn', person: 'Pat Shah' })] });
    const res = await get(VED);
    const rows = (res.body as { rows: { action: string; person: string; device: string; level: string }[] }).rows;
    expect(rows.map((r) => [r.action, r.person, r.device, r.level])).toEqual([
      ['Saved to SharePoint', 'Pat Shah <pat@jrs.com>', 'Web · Edge', 'info'],
      ['Deleted PO', 'Ved <ved@jrs.com>', 'Android', 'warn'],
      ['Edited', 'Pat Shah <pat@jrs.com>', 'Web · Edge', 'info'],
    ]);
    expect(whoAmICalls).toBe(2); // each token checked once, then remembered
  });

  it('does not save a retried upload twice, and filters by date', async () => {
    await post(PAT, { deviceKey: 'd1', events: [ev(1, 1000), ev(2, 5000)] });
    expect((await post(PAT, { deviceKey: 'd1', events: [ev(1, 1000), ev(2, 5000)] })).body).toEqual({ saved: [1, 2] });
    // Same local id after the device log was cleared, but a different time: a new event.
    await post(PAT, { deviceKey: 'd1', events: [ev(1, 9000)] });
    expect(((await get(PAT)).body as { rows: unknown[] }).rows).toHaveLength(3);
    expect(((await get(PAT, new Date(4000).toISOString())).body as { rows: unknown[] }).rows).toHaveLength(2);
  });

  it('refuses missing or rejected sign-ins, other tenants and readers not on the list', async () => {
    expect((await handleActivity({ method: 'GET', authorization: null, query: new URLSearchParams() }, env, deps)).status).toBe(401);
    expect((await get(jwt({ tid: TENANT, n: 'unknown' }))).status).toBe(401);
    expect((await get(OUTSIDER)).status).toBe(403);
    env.READERS = 'ved@jrs.com';
    expect((await get(PAT)).status).toBe(403);
    expect((await get(VED)).status).toBe(200);
    expect((await post(PAT, { deviceKey: 'd1', events: [ev(1, 1)] })).status).toBe(200); // anyone in the company can still write
  });

  it('says when the database is not connected', async () => {
    expect(await handleActivity({ method: 'GET', authorization: `Bearer ${PAT}`, query: new URLSearchParams() }, { TENANT_ID: TENANT }, deps)).toMatchObject({
      status: 503,
      body: { error: 'not-configured' },
    });
    expect(tokenTenant(PAT)).toBe(TENANT);
    expect(tokenTenant('garbage')).toBeNull();
  });
});

describe('shared activity database (app client)', () => {
  const event = (id: number): QueuedAuditEvent => ({ id, at: id * 1000, who: null, action: 'Edited', po: '901', details: null, level: 'info' });

  /** Routes the client's fetch calls to the handler, like the website would. */
  const viaHandler = (token: string): typeof fetch =>
    (async (url: string, init: { method: string; headers: Record<string, string>; body?: string }) => {
      const u = new URL(url, 'https://po.example.com');
      const res = await handleActivity(
        { method: init.method, authorization: init.headers.Authorization ?? null, query: u.searchParams, body: init.body ? JSON.parse(init.body) : undefined },
        env,
        deps,
      );
      expect(init.headers.Authorization).toBe(`Bearer ${token}`);
      return new Response(JSON.stringify(res.body), { status: res.status, headers: { 'content-type': 'application/json' } });
    }) as unknown as typeof fetch;

  it('uploads and reads back', async () => {
    const api = new ActivityServer({ url: '/api/activity', getToken: async () => PAT, fetch: viaHandler(PAT) });
    expect(await api.add([event(1), event(2)], 'Web · Edge', 'd1')).toEqual([1, 2]);
    expect((await api.since(new Date(0).toISOString())).map((r) => r.person)).toEqual(['Pat Shah <pat@jrs.com>', 'Pat Shah <pat@jrs.com>']);
  });

  it('treats the website page (no function deployed) or a missing database as "not set up"', async () => {
    const html = (async () => new Response('<html></html>', { status: 200, headers: { 'content-type': 'text/html' } })) as unknown as typeof fetch;
    await expect(new ActivityServer({ url: '/api/activity', getToken: async () => PAT, fetch: html }).add([event(1)], 'x', 'd')).rejects.toBeInstanceOf(
      ActivityServerUnavailableError,
    );
    env = { TENANT_ID: TENANT };
    await expect(new ActivityServer({ url: '/api/activity', getToken: async () => PAT, fetch: viaHandler(PAT) }).since('2026-01-01')).rejects.toBeInstanceOf(
      ActivityServerUnavailableError,
    );
  });

  it('finds the endpoint', () => {
    expect(activityServerUrl(true, '')).toBe('/api/activity');
    expect(activityServerUrl(false, '')).toBeNull();
    expect(activityServerUrl(false, 'https://po.example.com/')).toBe('https://po.example.com/api/activity');
  });
});
