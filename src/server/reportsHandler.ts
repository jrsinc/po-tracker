/**
 * Shared reports: the /api/reports endpoint (Cloudflare Pages Function + the same D1 database as the activity log).
 * A person shares a report they made with everyone in the company or with chosen people; they see it under
 * "Shared with me". Only the person who shared a report can change or unshare it.
 * The Pages wrapper is functions/api/reports.ts.
 */
import { authenticate, type ActivityEnv, type ApiRequest, type ApiResponse, type D1Like, type HandlerDeps } from './activityHandler';

export const REPORTS_SCHEMA_SQL = `CREATE TABLE IF NOT EXISTS shared_reports (
  id TEXT PRIMARY KEY,
  owner_email TEXT NOT NULL,
  owner_name TEXT NOT NULL,
  share_with TEXT NOT NULL,
  definition TEXT NOT NULL,
  updated INTEGER NOT NULL
);`;

/** Who can see a shared report: everyone in the company, or these email addresses. */
export type ShareWith = 'everyone' | string[];

export interface SharedReportRow {
  /** The report definition (src/reports/reports.ts Report), as the owner saved it. */
  report: unknown;
  owner: string;
  ownerEmail: string;
  shareWith: ShareWith;
  /** The caller is the owner. */
  mine: boolean;
  updated: string;
}

/** Largest report definition accepted. */
const MAX_DEFINITION = 50_000;
const ID = /^[A-Za-z0-9_-]{1,80}$/;
const EMAIL = /^[^\s@,]+@[^\s@,]+$/;

const json = (status: number, body: unknown): ApiResponse => ({ status, body });

export function encodeShareWith(v: unknown): string | null {
  if (v === 'everyone') return '*';
  if (!Array.isArray(v)) return null;
  const emails = [...new Set(v.map((e) => (typeof e === 'string' ? e.trim().toLowerCase() : '')).filter((e) => EMAIL.test(e)))].slice(0, 200);
  return emails.length ? `,${emails.join(',')},` : null;
}

function decodeShareWith(v: string): ShareWith {
  return v === '*' ? 'everyone' : v.split(',').filter(Boolean);
}

let schemaReady = false;
async function ensureSchema(db: D1Like): Promise<void> {
  if (schemaReady) return;
  await db.exec(REPORTS_SCHEMA_SQL.replace(/\n\s*/g, ' '));
  schemaReady = true;
}

interface Row {
  id: string;
  owner_email: string;
  owner_name: string;
  share_with: string;
  definition: string;
  updated: number;
}

export async function handleReports(req: ApiRequest, env: ActivityEnv, deps: HandlerDeps): Promise<ApiResponse> {
  if (!env.DB) return json(503, { error: 'not-configured', message: 'The shared database is not connected (DB binding).' });
  const auth = await authenticate(req, env, deps);
  if ('status' in auth) return auth;
  if (!auth.email) return json(403, { error: 'Your account has no email address.' });
  const db = env.DB;
  await ensureSchema(db);

  const owned = async (id: string) =>
    (await db.prepare('SELECT owner_email FROM shared_reports WHERE id = ?').bind(id).all<{ owner_email: string }>()).results[0]?.owner_email;

  if (req.method === 'GET') {
    const { results } = await db
      .prepare("SELECT * FROM shared_reports WHERE owner_email = ? OR share_with = '*' OR instr(share_with, ?) > 0 ORDER BY updated DESC LIMIT 500")
      .bind(auth.email, `,${auth.email},`)
      .all<Row>();
    const rows: SharedReportRow[] = [];
    for (const r of results) {
      let report: unknown;
      try {
        report = JSON.parse(r.definition);
      } catch {
        continue;
      }
      rows.push({
        report,
        owner: r.owner_name,
        ownerEmail: r.owner_email,
        shareWith: decodeShareWith(r.share_with),
        mine: r.owner_email === auth.email,
        updated: new Date(r.updated).toISOString(),
      });
    }
    return json(200, { rows });
  }

  if (req.method === 'POST') {
    const body = (req.body ?? {}) as { report?: { id?: unknown }; shareWith?: unknown };
    const id = typeof body.report?.id === 'string' ? body.report.id : '';
    if (!ID.test(id)) return json(400, { error: 'The report has no valid id.' });
    const shareWith = encodeShareWith(body.shareWith);
    if (!shareWith) return json(400, { error: 'Choose everyone, or at least one email address.' });
    const definition = JSON.stringify({ ...body.report, builtIn: false });
    if (definition.length > MAX_DEFINITION) return json(400, { error: 'The report is too large to share.' });
    const owner = await owned(id);
    if (owner && owner !== auth.email) return json(403, { error: 'Only the person who shared this report can change it.' });
    await db
      .prepare(
        'INSERT INTO shared_reports (id, owner_email, owner_name, share_with, definition, updated) VALUES (?, ?, ?, ?, ?, ?) ' +
          'ON CONFLICT(id) DO UPDATE SET owner_name = excluded.owner_name, share_with = excluded.share_with, definition = excluded.definition, updated = excluded.updated',
      )
      .bind(id, auth.email, auth.person.replace(/ <.*>$/, ''), shareWith, definition, deps.now())
      .run();
    return json(200, { ok: true });
  }

  if (req.method === 'DELETE') {
    const id = req.query.get('id') ?? '';
    const owner = await owned(id);
    if (!owner) return json(200, { ok: true });
    if (owner !== auth.email) return json(403, { error: 'Only the person who shared this report can stop sharing it.' });
    await db.prepare('DELETE FROM shared_reports WHERE id = ?').bind(id).run();
    return json(200, { ok: true });
  }

  return json(405, { error: 'Method not allowed.' });
}

/** For tests. */
export function resetReportsServerState(): void {
  schemaReady = false;
}
