import { DatabaseSync } from 'node:sqlite';
import { parseEmails, SharedReportsClient, sharedReportsUrl } from '../../reports/sharedReports';
import type { Report } from '../../reports/reports';
import { resetActivityServerState, type ActivityEnv, type D1Like, type HandlerDeps } from '../activityHandler';
import { handleReports, resetReportsServerState } from '../reportsHandler';

const TENANT = '11111111-2222-3333-4444-555555555555';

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
const SAM = jwt({ tid: TENANT, n: 'sam' });
const people: Record<string, { displayName: string; mail: string }> = {
  [PAT]: { displayName: 'Pat Shah', mail: 'Pat@jrs.com' },
  [VED]: { displayName: 'Ved', mail: 'ved@jrs.com' },
  [SAM]: { displayName: 'Sam', mail: 'sam@jrs.com' },
};

let env: ActivityEnv;
let deps: HandlerDeps;
beforeEach(() => {
  resetActivityServerState();
  resetReportsServerState();
  env = { DB: fakeD1(), TENANT_ID: TENANT };
  deps = { whoAmI: async (t) => people[t] ?? null, now: () => 1_000_000 };
});

const report = (id: string, name = 'Ready, no dispatch'): Report => ({
  id,
  name,
  conditions: { match: 'all', conditions: [{ id: 'c1', field: 'Status', op: 'eq', value: 'Ready to Ship' }] },
  columns: ['DispatchDate'],
});

/** Routes the client's fetch calls to the handler, like the website would. */
const client = (token: string) =>
  new SharedReportsClient({
    url: '/api/reports',
    getToken: async () => token,
    fetch: (async (url: string, init: { method: string; headers: Record<string, string>; body?: string }) => {
      const u = new URL(url, 'https://po.example.com');
      const res = await handleReports(
        { method: init.method, authorization: init.headers.Authorization ?? null, query: u.searchParams, body: init.body ? JSON.parse(init.body) : undefined },
        env,
        deps,
      );
      return new Response(JSON.stringify(res.body), { status: res.status, headers: { 'content-type': 'application/json' } });
    }) as unknown as typeof fetch,
  });

describe('shared reports', () => {
  it('shows a report to everyone, or only to the chosen people', async () => {
    await client(PAT).share({ ...report('r1', 'For everyone'), shareWith: 'everyone' }, 'everyone');
    await client(PAT).share(report('r2', 'For Ved'), ['VED@jrs.com']);

    const ved = await client(VED).list();
    expect(ved.map((r) => [r.report.name, r.owner, r.mine])).toEqual([
      ['For everyone', 'Pat Shah', false],
      ['For Ved', 'Pat Shah', false],
    ]);
    // Local-only fields are not stored on the server.
    expect(ved[0]!.report.shareWith).toBeUndefined();
    expect((await client(SAM).list()).map((r) => r.report.name)).toEqual(['For everyone']);
    expect((await client(PAT).list()).every((r) => r.mine)).toBe(true);
  });

  it('lets only the owner change or stop sharing', async () => {
    await client(PAT).share(report('r1'), 'everyone');
    await expect(client(VED).share(report('r1', 'Taken over'), 'everyone')).rejects.toThrow('Only the person who shared');
    await expect(client(VED).unshare('r1')).rejects.toThrow('Only the person who shared');
    await client(PAT).share(report('r1', 'Renamed'), ['sam@jrs.com']);
    expect(await client(VED).list()).toEqual([]);
    expect((await client(SAM).list())[0]!.report.name).toBe('Renamed');
    await client(PAT).unshare('r1');
    expect(await client(SAM).list()).toEqual([]);
  });

  it('refuses bad input', async () => {
    const post = (body: unknown) => handleReports({ method: 'POST', authorization: `Bearer ${PAT}`, query: new URLSearchParams(), body }, env, deps);
    expect((await post({ report: { id: 'bad id!' }, shareWith: 'everyone' })).status).toBe(400);
    expect((await post({ report: report('r1'), shareWith: ['not-an-email'] })).status).toBe(400);
    expect((await post({ report: report('r1'), shareWith: [] })).status).toBe(400);
    expect((await handleReports({ method: 'GET', authorization: null, query: new URLSearchParams() }, env, deps)).status).toBe(401);
  });

  it('parses addresses and finds the endpoint', () => {
    expect(parseEmails('a@x.com, B@x.com; a@x.com  nope')).toEqual({ emails: ['a@x.com', 'b@x.com'], invalid: ['nope'] });
    expect(sharedReportsUrl('/api/activity')).toBe('/api/reports');
    expect(sharedReportsUrl('https://po.example.com/api/activity')).toBe('https://po.example.com/api/reports');
  });
});
