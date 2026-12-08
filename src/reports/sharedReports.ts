import { callServerApi, type ActivityServerDeps } from '../audit/activityServer';
import type { SharedReportRow, ShareWith } from '../server/reportsHandler';
import type { Report } from './reports';

export type { ShareWith } from '../server/reportsHandler';

/** A report someone shared, as the app keeps it. */
export interface SharedReport {
  report: Report;
  owner: string;
  mine: boolean;
  shareWith: ShareWith;
}

/** Client for the website's /api/reports endpoint. See src/server/reportsHandler.ts. */
export class SharedReportsClient {
  private readonly deps: ActivityServerDeps & { fetch: typeof fetch };

  constructor(deps: ActivityServerDeps) {
    this.deps = { ...deps, fetch: deps.fetch ?? ((...args) => fetch(...args)) };
  }

  /** Reports I shared and reports shared with me. */
  async list(): Promise<SharedReport[]> {
    const res = await callServerApi<{ rows: SharedReportRow[] }>(this.deps, '', { method: 'GET' });
    return (res.rows ?? [])
      .filter((r) => isReport(r.report))
      .map((r) => ({ report: { ...(r.report as Report), builtIn: false }, owner: r.owner, mine: r.mine, shareWith: r.shareWith }));
  }

  async share(report: Report, shareWith: ShareWith): Promise<void> {
    const { shareWith: _local, sharedBy: _by, ...definition } = report;
    await callServerApi(this.deps, '', { method: 'POST', body: { report: definition, shareWith } });
  }

  async unshare(id: string): Promise<void> {
    await callServerApi(this.deps, `?id=${encodeURIComponent(id)}`, { method: 'DELETE' });
  }
}

function isReport(v: unknown): v is Report {
  const r = v as Report | null;
  return !!r && typeof r.id === 'string' && typeof r.name === 'string' && Array.isArray(r.columns) && Array.isArray(r.conditions?.conditions);
}

/** The reports endpoint sits next to the activity endpoint. */
export function sharedReportsUrl(activityUrl: string): string {
  return activityUrl.replace(/\/api\/activity$/, '/api/reports');
}

/** "Everyone in the company" or the list of addresses, for display. */
export function describeShareWith(v: ShareWith | undefined): string {
  if (!v) return 'Only me';
  if (v === 'everyone') return 'Everyone in the company';
  return v.join(', ');
}

/** Parses "a@x.com, b@x.com; c@x.com" into addresses; returns the invalid parts too. */
export function parseEmails(text: string): { emails: string[]; invalid: string[] } {
  const parts = text
    .split(/[\s,;]+/)
    .map((p) => p.trim().toLowerCase())
    .filter(Boolean);
  const ok = (p: string) => /^[^\s@,]+@[^\s@,]+\.[^\s@,]+$/.test(p);
  return { emails: [...new Set(parts.filter(ok))], invalid: parts.filter((p) => !ok(p)) };
}
