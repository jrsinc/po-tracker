import type { QueuedAuditEvent } from '../db/repositories/audit';
import type { GraphHttp } from '../graph/http';
import type { GraphList, GraphListItem, Paged } from '../graph/types';

/** The separate SharePoint list holding the app's activity log (the PO list is never touched). */
export const ACTIVITY_LIST_NAME = 'PO Tracker Activity';

/** Columns (internal names). Title holds the action. */
export const ACTIVITY_COLUMNS = {
  person: 'Person',
  po: 'PO',
  details: 'Details',
  device: 'Device',
  level: 'Level',
  time: 'EventTime',
} as const;

export interface ActivityRow {
  id: string;
  at: string;
  person: string;
  action: string;
  po: string;
  details: string;
  device: string;
  level: 'info' | 'warn' | 'error';
}

/** Graph $batch takes at most 20 requests. */
const BATCH = 20;

export function toActivityFields(e: QueuedAuditEvent, device: string, fallbackWho: string | null): Record<string, unknown> {
  return {
    Title: e.action.slice(0, 255),
    [ACTIVITY_COLUMNS.person]: (e.who ?? fallbackWho ?? 'Unknown').slice(0, 255),
    [ACTIVITY_COLUMNS.po]: (e.po ?? '').slice(0, 255),
    [ACTIVITY_COLUMNS.details]: e.details ?? '',
    [ACTIVITY_COLUMNS.device]: device.slice(0, 255),
    [ACTIVITY_COLUMNS.level]: e.level,
    [ACTIVITY_COLUMNS.time]: new Date(e.at).toISOString(),
  };
}

function toRow(it: GraphListItem): ActivityRow {
  const f = it.fields ?? {};
  const str = (k: string) => (typeof f[k] === 'string' ? (f[k] as string) : '');
  const level = str(ACTIVITY_COLUMNS.level);
  return {
    id: it.id,
    at: str(ACTIVITY_COLUMNS.time) || it.createdDateTime || '',
    person: str(ACTIVITY_COLUMNS.person),
    action: str('Title'),
    po: str(ACTIVITY_COLUMNS.po),
    details: str(ACTIVITY_COLUMNS.details),
    device: str(ACTIVITY_COLUMNS.device),
    level: level === 'error' || level === 'warn' ? level : 'info',
  };
}

/** Writes and reads the activity list. */
export class ActivityApi {
  private listId: string | null = null;

  constructor(
    private readonly http: GraphHttp,
    private readonly siteId: string,
  ) {}

  private get base(): string {
    return `/sites/${this.siteId}/lists/${this.listId}`;
  }

  /** Finds the activity list; false if it has not been created yet. */
  async connect(): Promise<boolean> {
    if (this.listId) return true;
    let next: string | undefined = `/sites/${this.siteId}/lists?$select=id,name,displayName&$top=200`;
    while (next) {
      const page: Paged<GraphList> = await this.http.request<Paged<GraphList>>(next);
      const hit = page.value.find((l) => l.displayName.toLowerCase() === ACTIVITY_LIST_NAME.toLowerCase());
      if (hit) {
        this.listId = hit.id;
        return true;
      }
      next = page['@odata.nextLink'];
    }
    return false;
  }

  /** Creates the list (needs permission to create lists on the site). EventTime is indexed for date filters. */
  async createList(): Promise<void> {
    if (await this.connect()) return;
    const created = await this.http.request<GraphList>(`/sites/${this.siteId}/lists`, {
      method: 'POST',
      body: {
        displayName: ACTIVITY_LIST_NAME,
        description: 'Activity log of the PO Tracker app: who changed what, and what SharePoint answered. Written by the app.',
        list: { template: 'genericList' },
        columns: [
          { name: ACTIVITY_COLUMNS.person, text: {} },
          { name: ACTIVITY_COLUMNS.po, text: {} },
          { name: ACTIVITY_COLUMNS.details, text: { allowMultipleLines: true, textType: 'plain' } },
          { name: ACTIVITY_COLUMNS.device, text: {} },
          { name: ACTIVITY_COLUMNS.level, text: {} },
          { name: ACTIVITY_COLUMNS.time, dateTime: { format: 'dateTime' }, indexed: true },
        ],
      },
    });
    this.listId = created.id;
  }

  /** Uploads events; returns the ids that were saved (the rest stay queued). */
  async add(events: QueuedAuditEvent[], device: string, fallbackWho: string | null): Promise<number[]> {
    if (!(await this.connect())) return [];
    const saved: number[] = [];
    for (let i = 0; i < events.length; i += BATCH) {
      const chunk = events.slice(i, i + BATCH);
      const res = await this.http.request<{ responses: { id: string; status: number }[] }>('/$batch', {
        method: 'POST',
        body: {
          requests: chunk.map((e) => ({
            id: String(e.id),
            method: 'POST',
            url: `${this.base}/items`,
            headers: { 'Content-Type': 'application/json' },
            body: { fields: toActivityFields(e, device, fallbackWho) },
          })),
        },
      });
      for (const r of res.responses ?? []) if (r.status >= 200 && r.status < 300) saved.push(Number(r.id));
      if (saved.length < i + chunk.length) break; // throttled or refused: try the rest next sync
    }
    return saved;
  }

  /** Events since `fromIso` (newest first), at most `max`. */
  async since(fromIso: string, max = 5000): Promise<ActivityRow[]> {
    if (!(await this.connect())) return [];
    const out: ActivityRow[] = [];
    let next: string | undefined =
      `${this.base}/items?expand=fields&$top=500&$filter=fields/${ACTIVITY_COLUMNS.time} ge '${fromIso}'`;
    while (next && out.length < max) {
      const page: Paged<GraphListItem> = await this.http.request<Paged<GraphListItem>>(next, {
        headers: { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' },
      });
      out.push(...page.value.map(toRow));
      next = page['@odata.nextLink'];
    }
    return out.sort((a, b) => b.at.localeCompare(a.at));
  }
}
