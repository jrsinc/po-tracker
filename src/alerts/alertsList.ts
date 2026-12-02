import { GraphError, type GraphHttp } from '../graph/http';
import type { GraphList, GraphListItem, Paged } from '../graph/types';
import { normalizeRule, type AlertRecord, type AlertRule } from './alerts';

/** The separate SharePoint list that holds the alert rules (the PO list is never touched). */
export const ALERTS_LIST_NAME = 'PO Tracker Alerts';

/** Columns of the alerts list (internal names). Title holds the alert name. */
export const ALERT_COLUMNS = {
  config: 'AlertConfig',
  lastSent: 'LastSent',
  lastResult: 'LastResult',
  sendNow: 'SendNow',
  /** Assignment alerts: who was on each line at the last check. */
  state: 'AlertState',
} as const;

const STATE_COLUMN = { name: ALERT_COLUMNS.state, text: { allowMultipleLines: true, textType: 'plain' } };

/** The alerts list was created before the AlertState column existed. */
export class AlertStateColumnMissingError extends Error {
  constructor() {
    super('The alerts list needs one more column. Open this alert in the app and save it once.');
    this.name = 'AlertStateColumnMissingError';
  }
}

export class AlertsListMissingError extends Error {
  constructor() {
    super(`The SharePoint list "${ALERTS_LIST_NAME}" does not exist yet.`);
    this.name = 'AlertsListMissingError';
  }
}

function toRecord(it: GraphListItem): AlertRecord {
  const f = it.fields ?? {};
  let cfg: Partial<AlertRule> = {};
  try {
    cfg = JSON.parse(String(f[ALERT_COLUMNS.config] ?? '{}')) as Partial<AlertRule>;
  } catch {
    cfg = { enabled: false };
  }
  return {
    rule: normalizeRule({ ...cfg, id: it.id, name: typeof f.Title === 'string' ? f.Title : cfg.name }),
    lastSent: typeof f[ALERT_COLUMNS.lastSent] === 'string' ? (f[ALERT_COLUMNS.lastSent] as string) : null,
    lastResult: typeof f[ALERT_COLUMNS.lastResult] === 'string' ? (f[ALERT_COLUMNS.lastResult] as string) : null,
    sendNow: f[ALERT_COLUMNS.sendNow] === true,
    state: typeof f[ALERT_COLUMNS.state] === 'string' ? (f[ALERT_COLUMNS.state] as string) : null,
  };
}

function configJson(rule: AlertRule): string {
  const { id: _id, name: _name, ...rest } = rule;
  return JSON.stringify(rest);
}

/** Reads and writes alert rules. Used by the app (signed-in user) and by the Worker (app-only). */
export class AlertsApi {
  private listId: string | null = null;

  constructor(
    private readonly http: GraphHttp,
    private readonly siteId: string,
  ) {}

  private get base(): string {
    if (!this.listId) throw new AlertsListMissingError();
    return `/sites/${this.siteId}/lists/${this.listId}`;
  }

  /** Finds the alerts list; false if it has not been created yet. */
  async connect(): Promise<boolean> {
    if (this.listId) return true;
    let next: string | undefined = `/sites/${this.siteId}/lists?$select=id,name,displayName&$top=200`;
    while (next) {
      const page: Paged<GraphList> = await this.http.request<Paged<GraphList>>(next);
      const hit = page.value.find((l) => l.displayName.toLowerCase() === ALERTS_LIST_NAME.toLowerCase());
      if (hit) {
        this.listId = hit.id;
        return true;
      }
      next = page['@odata.nextLink'];
    }
    return false;
  }

  /** Creates the alerts list with its columns (needs permission to create lists on the site). */
  async createList(): Promise<void> {
    if (await this.connect()) return;
    const created = await this.http.request<GraphList>(`/sites/${this.siteId}/lists`, {
      method: 'POST',
      body: {
        displayName: ALERTS_LIST_NAME,
        description: 'Email alert rules for the PO Tracker app. Edit them in the app (Alerts tab).',
        list: { template: 'genericList' },
        columns: [
          { name: ALERT_COLUMNS.config, text: { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 } },
          { name: ALERT_COLUMNS.lastSent, text: {} },
          { name: ALERT_COLUMNS.lastResult, text: { allowMultipleLines: true, textType: 'plain' } },
          { name: ALERT_COLUMNS.sendNow, boolean: {} },
          STATE_COLUMN,
        ],
      },
    });
    this.listId = created.id;
  }

  /** Adds columns added in later versions (AlertState) to an existing alerts list. */
  async ensureColumns(): Promise<void> {
    if (!(await this.connect())) throw new AlertsListMissingError();
    const cols = await this.http.request<{ value: { name: string }[] }>(`${this.base}/columns?$select=name`);
    if (!cols.value.some((c) => c.name === ALERT_COLUMNS.state)) {
      await this.http.request(`${this.base}/columns`, { method: 'POST', body: STATE_COLUMN });
    }
  }

  /** Sender: records who is on each line now (assignment alerts). */
  async saveState(id: string, state: string): Promise<void> {
    try {
      await this.http.request(`${this.base}/items/${id}/fields`, { method: 'PATCH', body: { [ALERT_COLUMNS.state]: state } });
    } catch (e) {
      if (e instanceof GraphError && e.status === 400 && /AlertState/i.test(e.message)) throw new AlertStateColumnMissingError();
      throw e;
    }
  }

  async all(): Promise<AlertRecord[]> {
    if (!(await this.connect())) throw new AlertsListMissingError();
    const out: AlertRecord[] = [];
    let next: string | undefined = `${this.base}/items?expand=fields&$top=200`;
    while (next) {
      const page: Paged<GraphListItem> = await this.http.request<Paged<GraphListItem>>(next);
      out.push(...page.value.map(toRecord));
      next = page['@odata.nextLink'];
    }
    return out.sort((a, b) => a.rule.name.localeCompare(b.rule.name));
  }

  /** Creates or updates a rule; returns its item id. */
  async save(rule: AlertRule): Promise<string> {
    if (!(await this.connect())) throw new AlertsListMissingError();
    const fields = { Title: rule.name.trim(), [ALERT_COLUMNS.config]: configJson(rule) };
    if (rule.id) {
      await this.http.request(`${this.base}/items/${rule.id}/fields`, { method: 'PATCH', body: fields });
      return rule.id;
    }
    const created = await this.http.request<GraphListItem>(`${this.base}/items`, { method: 'POST', body: { fields } });
    return created.id;
  }

  async remove(id: string): Promise<void> {
    if (!(await this.connect())) throw new AlertsListMissingError();
    try {
      await this.http.request(`${this.base}/items/${id}`, { method: 'DELETE' });
    } catch (e) {
      if (!(e instanceof GraphError && e.status === 404)) throw e;
    }
  }

  /** Asks the sender to send this alert at its next run (within the hour). */
  async requestSendNow(id: string): Promise<void> {
    await this.http.request(`${this.base}/items/${id}/fields`, { method: 'PATCH', body: { [ALERT_COLUMNS.sendNow]: true } });
  }

  /** Sender: records a run. */
  async markSent(id: string, at: string, result: string): Promise<void> {
    await this.http.request(`${this.base}/items/${id}/fields`, {
      method: 'PATCH',
      body: { [ALERT_COLUMNS.lastSent]: at, [ALERT_COLUMNS.lastResult]: result.slice(0, 4000), [ALERT_COLUMNS.sendNow]: false },
    });
  }

  /** Sender: records a problem without marking the alert as sent (it is tried again next run). */
  async markResult(id: string, result: string): Promise<void> {
    await this.http.request(`${this.base}/items/${id}/fields`, { method: 'PATCH', body: { [ALERT_COLUMNS.lastResult]: result.slice(0, 4000) } });
  }
}
