import type { QueuedAuditEvent } from '../db/repositories/audit';
import type { ActivityRow } from './activityList';

/** The shared activity database is not reachable here (not set up yet, or a local dev server). */
export class ActivityServerUnavailableError extends Error {
  constructor(message = 'The shared activity database is not set up yet.') {
    super(message);
    this.name = 'ActivityServerUnavailableError';
  }
}

export interface ActivityServerDeps {
  /** e.g. "/api/activity" on the website, or "https://po.example.com/api/activity" in the phone app. */
  url: string;
  getToken: (opts?: { forceRefresh?: boolean }) => Promise<string>;
  fetch?: typeof fetch;
}

/** Calls a website /api endpoint with the sign-in token; retries once with a fresh token after a 401. */
export async function callServerApi<T>(deps: ActivityServerDeps & { fetch: typeof fetch }, path: string, init: { method: string; body?: unknown }): Promise<T> {
  let refreshed = false;
  for (;;) {
    const res = await deps.fetch(`${deps.url}${path}`, {
      method: init.method,
      headers: {
        Authorization: `Bearer ${await deps.getToken({ forceRefresh: refreshed })}`,
        ...(init.body ? { 'Content-Type': 'application/json' } : {}),
      },
      body: init.body ? JSON.stringify(init.body) : undefined,
    });
    // Without the function deployed, the website answers with its HTML page (or 404/405).
    const isJson = (res.headers.get('content-type') ?? '').includes('application/json');
    if (!isJson) throw new ActivityServerUnavailableError();
    const body = (await res.json().catch(() => ({}))) as { error?: string; message?: string } & T;
    if (res.status === 401 && !refreshed) {
      refreshed = true;
      continue;
    }
    if (res.status === 503 && body.error === 'not-configured') throw new ActivityServerUnavailableError(body.message);
    if (!res.ok) throw new Error(body.error || body.message || `Shared database error ${res.status}`);
    return body;
  }
}

/** Client for the website's /api/activity endpoint (Cloudflare D1). See src/server/activityHandler.ts. */
export class ActivityServer {
  private readonly fetchImpl: typeof fetch;

  constructor(private readonly deps: ActivityServerDeps) {
    this.fetchImpl = deps.fetch ?? ((...args) => fetch(...args));
  }

  private call<T>(path: string, init: { method: string; body?: unknown }): Promise<T> {
    return callServerApi<T>({ ...this.deps, fetch: this.fetchImpl }, path, init);
  }

  /** Uploads events; returns the ids that were saved. */
  async add(events: QueuedAuditEvent[], device: string, deviceKey: string): Promise<number[]> {
    if (!events.length) return [];
    const res = await this.call<{ saved: number[] }>('', {
      method: 'POST',
      body: {
        deviceKey,
        device,
        events: events.map((e) => ({ id: e.id, at: e.at, action: e.action, po: e.po, details: e.details, level: e.level })),
      },
    });
    return res.saved ?? [];
  }

  /** Everyone's events since `fromIso`, newest first. */
  async since(fromIso: string): Promise<ActivityRow[]> {
    const res = await this.call<{ rows: ActivityRow[] }>(`?from=${encodeURIComponent(fromIso)}`, { method: 'GET' });
    return res.rows ?? [];
  }
}

/** Where the activity endpoint is: the website itself, or EXPO_PUBLIC_ACTIVITY_URL in the phone app. */
export function activityServerUrl(isWeb: boolean, configured: string): string | null {
  const url = configured.trim().replace(/\/+$/, '');
  if (url) return /\/api\/activity$/.test(url) ? url : `${url}/api/activity`;
  return isWeb ? '/api/activity' : null;
}
