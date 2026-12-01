/**
 * PO Tracker email alert sender (Cloudflare Worker).
 *
 * Every hour it reads the alert rules from the "PO Tracker Alerts" SharePoint list and sends the
 * ones that are due with Microsoft Graph, from the mailbox in SENDER. It signs in app-only
 * (client secret), so it works with nobody signed in to the app. Setup: docs/EMAIL_ALERTS.md
 */
import { AlertsApi } from '../../src/alerts/alertsList';
import { sendDueAlerts, type GraphMailMessage } from '../../src/alerts/sender';
import type { LocalItem } from '../../src/db/repositories/items';
import { GraphHttp } from '../../src/graph/http';
import { ListsApi } from '../../src/graph/lists';
import { findListByName, getSiteByPath } from '../../src/graph/sites';
import { buildSchema } from '../../src/schema/columnMapper';
import { cleanFields } from '../../src/sync/types';

export interface Env {
  TENANT_ID: string;
  CLIENT_ID: string;
  CLIENT_SECRET: string;
  SP_HOST: string;
  SP_SITE_PATH: string;
  SP_LIST_NAME: string;
  SITE_TIME_ZONE: string;
  /** Mailbox the emails are sent from, e.g. potracker@company.com */
  SENDER: string;
  APP_URL?: string;
  /** Secret for the manual /run endpoint (optional). */
  RUN_KEY?: string;
  /** Shown with each result (set by local.mjs to the PC name). */
  RUNNER_NAME?: string;
}

let cachedToken: { value: string; expires: number } | null = null;

async function appToken(env: Env, force = false): Promise<string> {
  if (!force && cachedToken && cachedToken.expires > Date.now() + 60_000) return cachedToken.value;
  const res = await fetch(`https://login.microsoftonline.com/${env.TENANT_ID}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: env.CLIENT_ID,
      client_secret: env.CLIENT_SECRET,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials',
    }).toString(),
  });
  const json = (await res.json()) as { access_token?: string; expires_in?: number; error_description?: string };
  if (!res.ok || !json.access_token) throw new Error(`Sign-in for the alert sender failed: ${json.error_description ?? res.status}`);
  cachedToken = { value: json.access_token, expires: Date.now() + (json.expires_in ?? 3600) * 1000 };
  return cachedToken.value;
}

export async function run(env: Env, forceId?: string): Promise<string[]> {
  const http = new GraphHttp({ getToken: (o) => appToken(env, o?.forceRefresh) });
  const site = await getSiteByPath(http, env.SP_HOST, env.SP_SITE_PATH);
  const alerts = new AlertsApi(http, site.id);
  if (!(await alerts.connect())) return ['The "PO Tracker Alerts" list does not exist yet. Open the Alerts tab in the app to create it.'];
  return sendDueAlerts({
    alerts,
    now: Date.now(),
    timeZone: env.SITE_TIME_ZONE || 'America/Los_Angeles',
    appUrl: env.APP_URL,
    forceId,
    runner: env.RUNNER_NAME || 'Cloudflare',
    log: (s) => console.log(s),
    async loadData() {
      const list = new ListsApi(http, site.id, (await findListByName(http, site.id, env.SP_LIST_NAME)).id);
      const schema = buildSchema(await list.getColumns());
      const items: LocalItem[] = [];
      let url: string | undefined = list.firstItemsUrl(500);
      while (url) {
        const page = await list.getPage(url);
        for (const gi of page.value) {
          items.push({ localId: gi.id, spId: gi.id, fields: cleanFields(gi.fields), etag: null, modifiedAt: null, modifiedBy: null, createdAt: null, dirty: false });
        }
        url = page['@odata.nextLink'];
      }
      return { schema, items, people: await list.getSiteUsers() };
    },
    async sendMail(message: GraphMailMessage) {
      await http.request(`/users/${encodeURIComponent(env.SENDER)}/sendMail`, { method: 'POST', body: message });
    },
  });
}

interface ScheduledEvent {
  cron: string;
}
interface ExecutionContext {
  waitUntil(p: Promise<unknown>): void;
}

export default {
  async scheduled(_event: ScheduledEvent, env: Env, ctx: ExecutionContext): Promise<void> {
    ctx.waitUntil(run(env).catch((e: unknown) => console.error(e instanceof Error ? e.message : String(e))));
  },

  /** GET /run?key=RUN_KEY runs now; add &alert=<id> to send that alert regardless of its schedule. */
  async fetch(request: Request, env: Env): Promise<Response> {
    const url = new URL(request.url);
    if (url.pathname !== '/run') return new Response('PO Tracker alert sender is running. It checks the alerts every hour.\n');
    if (!env.RUN_KEY || url.searchParams.get('key') !== env.RUN_KEY) return new Response('Forbidden\n', { status: 403 });
    try {
      const lines = await run(env, url.searchParams.get('alert') ?? undefined);
      return new Response(lines.join('\n') + '\n', { headers: { 'Content-Type': 'text/plain; charset=utf-8' } });
    } catch (e) {
      return new Response(`Error: ${e instanceof Error ? e.message : String(e)}\n`, { status: 500 });
    }
  },
};
