/**
 * Sends the alerts that are due. Runs in the Cloudflare Worker (worker/src/index.ts) once an
 * hour; kept free of Worker APIs so it is unit tested like the rest of the app.
 */
import type { LocalItem } from '../db/repositories/items';
import type { Schema } from '../schema/columnMapper';
import type { ValueContext } from '../schema/values';
import { describeConditions, isComplete } from '../schema/conditions';
import { runReport } from '../reports/reports';
import { assignmentChanges, buildAlertMessages, isDue, stamp, toBase64, type AlertMessage, type AlertRecord, type AlertRule, type PersonInfo } from './alerts';

export interface SenderDeps {
  /** Alert rules and their run records. */
  alerts: {
    all(): Promise<AlertRecord[]>;
    markSent(id: string, at: string, result: string): Promise<void>;
    markResult(id: string, result: string): Promise<void>;
    /** Assignment alerts: who is on each line now. */
    saveState(id: string, state: string): Promise<void>;
  };
  /** PO list data, loaded only when something is due. */
  loadData(): Promise<{ schema: Schema; items: LocalItem[]; people: PersonInfo[] }>;
  sendMail(message: GraphMailMessage): Promise<void>;
  now: number;
  timeZone: string;
  appUrl?: string;
  /** Send this alert now regardless of its schedule (manual test run). */
  forceId?: string;
  /** Name of the machine sending (shown with each result, to spot a second sender). */
  runner?: string;
  log?: (line: string) => void;
}

/** Body of Graph POST /users/{sender}/sendMail. */
export interface GraphMailMessage {
  message: {
    subject: string;
    body: { contentType: 'HTML'; content: string };
    toRecipients: { emailAddress: { address: string; name?: string } }[];
    ccRecipients?: { emailAddress: { address: string; name?: string } }[];
    attachments?: { '@odata.type': '#microsoft.graph.fileAttachment'; name: string; contentType: string; contentBytes: string }[];
  };
  saveToSentItems: boolean;
}

/** Graph allows about 3 MB of attachments in one sendMail call. */
const MAX_ATTACHMENT_BYTES = 2_500_000;

export function toGraphMail(m: AlertMessage): GraphMailMessage {
  const attach = m.attachment && m.attachment.bytes.length <= MAX_ATTACHMENT_BYTES ? m.attachment : undefined;
  return {
    message: {
      subject: m.subject,
      body: { contentType: 'HTML', content: m.html },
      toRecipients: m.to.map((r) => ({ emailAddress: { address: r.email, name: r.name } })),
      attachments: attach
        ? [
            {
              '@odata.type': '#microsoft.graph.fileAttachment',
              name: attach.name,
              contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
              contentBytes: toBase64(attach.bytes),
            },
          ]
        : undefined,
    },
    saveToSentItems: true,
  };
}

const errText = (e: unknown) => (e instanceof Error ? e.message : String(e));

export async function sendDueAlerts(deps: SenderDeps): Promise<string[]> {
  const out: string[] = [];
  const log = (s: string) => {
    out.push(s);
    deps.log?.(s);
  };
  const records = await deps.alerts.all();
  const due = records
    .map((r) => ({ r, why: deps.forceId === r.rule.id ? ('now' as const) : isDue(r, deps.now, deps.timeZone) }))
    .filter((x) => x.why);
  const watching = records.filter((r) => r.rule.trigger === 'assigned' && r.rule.enabled && r.rule.personField);
  if (!due.length && !watching.length) {
    log(`${records.length} alert(s), none due.`);
    return out;
  }
  const data = await deps.loadData();
  const ctx: ValueContext = { timeZone: deps.timeZone, people: Object.fromEntries(data.people.map((p) => [p.lookupId, p.name])) };
  const at = stamp(deps.now, deps.timeZone);
  const by = deps.runner ? ` · by ${deps.runner}` : '';

  /** Sends the messages and records the run; returns how many went out. */
  const deliver = async (rule: AlertRule, messages: AlertMessage[], rows: number, noEmail: { name: string; count: number }[], suffix: string) => {
    let sent = 0;
    const failures: string[] = [];
    for (const m of messages) {
      try {
        await deps.sendMail(toGraphMail(m));
        sent++;
      } catch (e) {
        failures.push(`${m.to.map((x) => x.email).join(', ')}: ${errText(e)}`);
      }
    }
    const notes = [
      messages.length ? `${sent} of ${messages.length} email(s) sent, ${rows} line(s)` : `${rows} line(s) matched, no email to send`,
      ...noEmail.map((p) => `${p.count} line(s) for ${p.name} not sent (no email address)`),
      ...failures.map((f) => `error ${f}`),
    ];
    const result = `${sent === 0 && messages.length ? 'Failed: ' : ''}${notes.join('; ')}${suffix}${by}`;
    // Nothing went out: leave Last sent alone so the next hourly run tries again.
    if (sent > 0 || !messages.length) await deps.alerts.markSent(rule.id, at, result);
    else await deps.alerts.markResult(rule.id, result);
    log(`${rule.name}: ${result}`);
    return { sent, total: messages.length };
  };

  for (const { r, why } of due) {
    const rule = r.rule;
    try {
      const { messages, rows, noEmail } = buildAlertMessages({ rule, items: data.items, schema: data.schema, ctx, people: data.people, now: deps.now, appUrl: deps.appUrl });
      await deliver(rule, messages, rows.length, noEmail, why === 'now' ? ' (sent on request)' : '');
    } catch (e) {
      const result = `Failed: ${errText(e)}${by}`;
      await deps.alerts.markResult(rule.id, result).catch(() => undefined);
      log(`${rule.name}: ${result}`);
    }
  }

  for (const r of watching) {
    const rule = r.rule;
    try {
      const personDef = data.schema.byName[rule.personField!];
      if (!personDef) throw new Error(`The column "${rule.personField}" is no longer in the list.`);
      const { state, assigned } = assignmentChanges(data.items, personDef, r.state);
      if (!assigned) {
        await deps.alerts.saveState(rule.id, state);
        await deps.alerts.markResult(rule.id, `Watching ${data.items.length} line(s); emails start with the next assignment${by}`);
        log(`${rule.name}: started watching`);
        continue;
      }
      // Only the newly assigned lines that also match the alert's conditions (if any).
      const lines = assigned.map((a) => a.item);
      const hasConditions = rule.conditions.conditions.some((c) => isComplete(c, data.schema));
      const rows = hasConditions ? runReport(lines, { id: rule.id, name: rule.name, conditions: rule.conditions, columns: rule.columns, missingOnly: rule.missingOnly }, data.schema, ctx) : lines;
      if (!rows.length) {
        if (state !== r.state) await deps.alerts.saveState(rule.id, state);
        continue;
      }
      const { messages, noEmail } = buildAlertMessages({ rule, items: data.items, rows, schema: data.schema, ctx, people: data.people, now: deps.now, appUrl: deps.appUrl });
      const res = await deliver(rule, messages, rows.length, noEmail, hasConditions ? ` (new assignments; ${describeConditions(rule.conditions, data.schema, ctx)})` : ' (new assignments)');
      // Keep the old state when every email failed, so the next run tries them again.
      if (res.sent > 0 || !res.total) await deps.alerts.saveState(rule.id, state);
    } catch (e) {
      const result = `Failed: ${errText(e)}${by}`;
      await deps.alerts.markResult(rule.id, result).catch(() => undefined);
      log(`${rule.name}: ${result}`);
    }
  }
  return out;
}
