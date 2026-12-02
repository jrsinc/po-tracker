/**
 * Email alerts: "every Monday at 7, send each account manager their Active lines".
 *
 * Rules are stored in a separate SharePoint list (see alertsList.ts) and sent by the Cloudflare
 * Worker in worker/ on a timer. This file is shared by the app (editor, preview) and the
 * Worker (sending), so both always agree on who gets which lines.
 */
import type { LocalItem } from '../db/repositories/items';
import type { FieldDef, Schema } from '../schema/columnMapper';
import { describeConditions, isComplete, type ConditionSet } from '../schema/conditions';
import { displayValue, readRaw, type ValueContext } from '../schema/values';
import { reportXlsx, statusKey } from '../reports/reportExport';
import { groupReport, reportDefs, runReport, UNASSIGNED, type Report } from '../reports/reports';

export interface AlertRule {
  /** SharePoint item id of the rule ('' before it is first saved). */
  id: string;
  name: string;
  enabled: boolean;
  conditions: ConditionSet;
  /** Extra columns in the email table (internal names). */
  columns: string[];
  /** Person column (e.g. Account Manager): each person gets an email with only their lines. */
  personField?: string;
  /** Addresses that get the full list (grouped by the person column when set). */
  emails: string[];
  /** Days to send: 0 = Sunday … 6 = Saturday. */
  days: number[];
  /** Hour of day to send (0-23, site time zone). */
  hour: number;
  attachExcel: boolean;
  /** Also send to the full-list addresses when no line matches. */
  sendEmpty: boolean;
  /** Optional message shown above the table. */
  message?: string;
  /**
   * 'schedule' (default): on the chosen days and hour.
   * 'assigned': whenever a line gets a new person in the person column (checked every hour);
   * that person gets an email with the lines newly assigned to them.
   */
  trigger?: 'schedule' | 'assigned';
  /** Only lines where at least one of the columns is empty (as in reports). */
  missingOnly?: boolean;
}

/** A rule as stored in SharePoint, with what the sender records. */
export interface AlertRecord {
  rule: AlertRule;
  /** "YYYY-MM-DD HH:mm" (site time) of the last send, or null. */
  lastSent: string | null;
  /** Set from the app: the sender sends it at its next run (within the hour). */
  sendNow: boolean;
  lastResult: string | null;
  /** 'assigned' alerts: who was on each line at the last check (see assignmentChanges). */
  state?: string | null;
}

export interface Recipient {
  name: string;
  email: string;
}

export interface PersonInfo {
  lookupId: string;
  name: string;
  email: string | null;
}

export interface AlertMessage {
  to: Recipient[];
  subject: string;
  html: string;
  lineCount: number;
  /** What this email is: one person's lines, or the full list. */
  kind: 'person' | 'full';
  /** File name and bytes of the Excel attachment, when enabled. */
  attachment?: { name: string; bytes: Uint8Array };
}

export const DAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

export function newAlertRule(): AlertRule {
  return {
    id: '',
    name: '',
    enabled: true,
    conditions: { match: 'all', conditions: [] },
    columns: [],
    emails: [],
    days: [1],
    hour: 7,
    attachExcel: true,
    sendEmpty: false,
  };
}

/** Ready-made starting points shown in the app. */
export function alertTemplates(schema: Schema): AlertRule[] {
  const status = schema.bySemantic.status;
  const manager = schema.bySemantic.accountManager;
  const remarks = [schema.bySemantic.remarksOnStatus, schema.bySemantic.remarks].filter((d): d is FieldDef => !!d).map((d) => d.name);
  if (!status) return [];
  const eq = (id: string, value: string, join: 'and' | 'or' = 'and') => ({ id, field: status.name, op: 'eq' as const, value, join });
  const out: AlertRule[] = [
    {
      ...newAlertRule(),
      name: 'Monday: my active orders',
      conditions: { match: 'all', conditions: [eq('c1', 'Active')] },
      columns: remarks,
      personField: manager?.name,
      days: [1],
      hour: 7,
      message: 'Good morning. These are your Active orders for this week.',
    },
    {
      ...newAlertRule(),
      name: 'Daily: Active and Ready to Ship',
      conditions: { match: 'all', conditions: [eq('c1', 'Active', 'or'), eq('c2', 'Ready to Ship', 'or')] },
      columns: remarks,
      personField: manager?.name,
      days: [1, 2, 3, 4, 5],
      hour: 7,
    },
    {
      ...newAlertRule(),
      name: 'New assignment: email the account manager',
      trigger: 'assigned',
      columns: remarks,
      personField: manager?.name,
      message: 'These lines were just assigned to you.',
    },
  ];
  return out;
}

/** Tidies a rule read from storage (older or hand-edited JSON). */
export function normalizeRule(raw: Partial<AlertRule> & { id?: string; name?: string }): AlertRule {
  const base = newAlertRule();
  const days = Array.isArray(raw.days) ? raw.days.filter((d) => Number.isInteger(d) && d >= 0 && d <= 6) : base.days;
  const hour = Number.isInteger(raw.hour) && raw.hour! >= 0 && raw.hour! <= 23 ? raw.hour! : base.hour;
  return {
    ...base,
    ...raw,
    id: String(raw.id ?? ''),
    name: String(raw.name ?? '').trim() || 'Alert',
    enabled: raw.enabled !== false,
    conditions: raw.conditions?.conditions ? raw.conditions : base.conditions,
    columns: Array.isArray(raw.columns) ? raw.columns.filter((c) => typeof c === 'string') : [],
    emails: Array.isArray(raw.emails) ? cleanEmails(raw.emails.join(',')) : [],
    days: [...new Set(days)].sort(),
    hour,
    attachExcel: raw.attachExcel !== false,
    sendEmpty: !!raw.sendEmpty,
    personField: raw.personField || undefined,
    trigger: raw.trigger === 'assigned' ? 'assigned' : undefined,
    missingOnly: raw.missingOnly ? true : undefined,
  };
}

const EMAIL = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/;

/** "a@x.com; b@y.com, c@z.com" -> unique valid addresses. */
export function cleanEmails(text: string): string[] {
  const out: string[] = [];
  for (const part of text.split(/[\s,;]+/)) {
    const e = part.trim().toLowerCase();
    if (e && EMAIL.test(e) && !out.includes(e)) out.push(e);
  }
  return out;
}

export function invalidEmails(text: string): string[] {
  return text
    .split(/[\s,;]+/)
    .map((s) => s.trim())
    .filter((s) => s && !EMAIL.test(s));
}

/** Problems that stop a rule from being saved. */
export function validateRule(rule: AlertRule, schema: Schema): string[] {
  const errors: string[] = [];
  if (!rule.name.trim()) errors.push('Give the alert a name.');
  if (rule.trigger === 'assigned') {
    if (!rule.personField) errors.push('Choose the person column (e.g. Account Manager): that person is emailed when a line is assigned to them.');
    return errors;
  }
  if (!rule.conditions.conditions.some((c) => isComplete(c, schema))) errors.push('Add at least one condition.');
  if (!rule.personField && !rule.emails.length) errors.push('Choose who gets it: a person column, email addresses, or both.');
  if (!rule.days.length) errors.push('Pick at least one day.');
  return errors;
}

/** Day of week, hour and date in the site's time zone. */
export function localTime(now: number, timeZone: string): { day: number; hour: number; minute: number; ymd: string } {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone,
    weekday: 'short',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    hourCycle: 'h23',
  }).formatToParts(new Date(now));
  const get = (t: string) => parts.find((p) => p.type === t)?.value ?? '';
  const day = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].indexOf(get('weekday'));
  return {
    day,
    hour: Number(get('hour')) % 24,
    minute: Number(get('minute')),
    ymd: `${get('year')}-${get('month')}-${get('day')}`,
  };
}

/** "YYYY-MM-DD HH:mm" in the site time zone (what is stored as Last sent). */
export function stamp(now: number, timeZone: string): string {
  const t = localTime(now, timeZone);
  return `${t.ymd} ${String(t.hour).padStart(2, '0')}:${String(t.minute).padStart(2, '0')}`;
}

/**
 * Whether the rule should be sent now. Sends once per scheduled day, at the first run at or
 * after the chosen hour (so a missed run still sends later that day).
 */
export function isDue(rec: AlertRecord, now: number, timeZone: string): 'now' | 'scheduled' | null {
  const r = rec.rule;
  // Assignment alerts are checked on every run instead (sendDueAlerts).
  if (r.trigger === 'assigned') return null;
  if (rec.sendNow) return 'now';
  if (!r.enabled) return null;
  const t = localTime(now, timeZone);
  if (!r.days.includes(t.day) || t.hour < r.hour) return null;
  if (rec.lastSent && rec.lastSent.slice(0, 10) >= t.ymd) return null;
  return 'scheduled';
}

/** 7 -> "7:00 AM", 14 -> "2:00 PM". */
export function hourLabel(h: number): string {
  return `${h % 12 || 12}:00 ${h < 12 ? 'AM' : 'PM'}`;
}

/** "Every Monday at 7:00 AM", "Mon–Fri at 7:00 AM", "Mon, Wed at 2:00 PM". */
export function describeSchedule(rule: AlertRule): string {
  if (rule.trigger === 'assigned') return 'When a line is assigned (checked every hour)';
  const at = `at ${hourLabel(rule.hour)}`;
  const d = [...rule.days].sort();
  if (d.length === 7) return `Every day ${at}`;
  if (d.join() === '1,2,3,4,5') return `Mon–Fri ${at}`;
  if (d.length === 1) return `Every ${DAY_NAMES[d[0]!]} ${at}`;
  return `${d.map((x) => DAY_NAMES[x]!.slice(0, 3)).join(', ')} ${at}`;
}

function toReport(rule: AlertRule, grouped: boolean): Report {
  return {
    id: rule.id || 'alert',
    name: rule.name,
    conditions: rule.conditions,
    columns: rule.columns,
    groupBy: grouped ? rule.personField : undefined,
    missingOnly: rule.missingOnly,
  };
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const PILL: Record<string, [string, string]> = {
  active: ['#DBEAFE', '#1D4ED8'],
  ready: ['#EDE9FE', '#6D28D9'],
  stored: ['#FEF3C7', '#B45309'],
  completed: ['#DCFCE7', '#15803D'],
  cancelled: ['#FEE2E2', '#B91C1C'],
};

function cellHtml(item: LocalItem, def: FieldDef, ctx: ValueContext): string {
  const td = 'padding:5px 7px;border:1px solid #D0D7E2;vertical-align:top;font-size:13px;';
  const text = displayValue(item.fields, def, ctx);
  if (!text) return `<td style="${td}color:#AAAAAA;">—</td>`;
  if (def.semantic === 'status') {
    const [bg, fg] = PILL[statusKey(text) ?? ''] ?? ['#EEF0F3', '#333333'];
    return `<td style="${td}"><span style="background:${bg};color:${fg};font-weight:bold;padding:2px 8px;border-radius:10px;white-space:nowrap;">${esc(text)}</span></td>`;
  }
  if (def.kind === 'date' || def.kind === 'datetime') return `<td style="${td}color:#1D4ED8;white-space:nowrap;">${esc(text)}</td>`;
  return `<td style="${td}">${esc(text)}</td>`;
}

/**
 * The lines as an HTML table with inline styles (email clients ignore <style>), grouped when the
 * report has a group-by column. Shared by alert emails and "Email report".
 */
export function emailTableHtml(rows: LocalItem[], report: Report, schema: Schema, ctx: ValueContext): string {
  const groups = report.groupBy ? groupReport(rows, report, schema, ctx) : [];
  const defs = reportDefs(report, schema).filter((d) => !groups.length || d.name !== report.groupBy);
  const th = 'background:#1F4E79;color:#FFFFFF;text-align:left;padding:6px 7px;font-size:12px;border:1px solid #1F4E79;';
  const head = `<tr><th style="${th}">#</th>${defs.map((d) => `<th style="${th}">${esc(d.label)}</th>`).join('')}</tr>`;
  const line = (r: LocalItem, i: number) =>
    `<tr style="background:${i % 2 ? '#F4F7FB' : '#FFFFFF'};"><td style="padding:5px 7px;border:1px solid #D0D7E2;color:#666666;text-align:right;font-size:13px;">${i + 1}</td>${defs
      .map((d) => cellHtml(r, d, ctx))
      .join('')}</tr>`;
  let body: string;
  if (groups.length) {
    body = groups
      .map(
        (g) =>
          `<tr><td colspan="${defs.length + 1}" style="background:#DDEBF7;color:#1F4E79;padding:7px;border:1px solid #B4C7E7;font-size:14px;"><b>${esc(g.title)}</b> &nbsp;<span style="color:#333333;">${g.rows.length} line${
            g.rows.length === 1 ? '' : 's'
          }${g.statusCounts.length ? ' · ' + g.statusCounts.map(([s, n]) => `${esc(s)} ${n}`).join(' · ') : ''}</span></td></tr>` + g.rows.map(line).join(''),
      )
      .join('');
  } else {
    body = rows.map(line).join('');
  }
  return rows.length
    ? `<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%;font-family:Segoe UI,Arial,sans-serif;">${head}${body}</table>`
    : `<p style="font-size:14px;color:#15803D;"><b>Nothing to report:</b> no lines match right now.</p>`;
}

export const escHtml = esc;

/** Email body with inline styles (Outlook, Gmail and phones). */
export function alertEmailHtml(opts: {
  rule: AlertRule;
  greeting: string;
  rows: LocalItem[];
  schema: Schema;
  ctx: ValueContext;
  grouped: boolean;
  appUrl?: string;
  dateText: string;
}): string {
  const { rule, rows, schema, ctx, grouped } = opts;
  const table = emailTableHtml(rows, toReport(rule, grouped), schema, ctx);
  const summary = describeConditions(rule.conditions, schema, ctx);
  return `<!doctype html><html><body style="margin:0;padding:16px;font-family:Segoe UI,Arial,sans-serif;color:#111111;">
<h2 style="margin:0 0 4px;color:#1F4E79;font-size:20px;">${esc(rule.name)}</h2>
<div style="color:#555555;font-size:13px;margin-bottom:12px;">${esc(opts.dateText)} · ${rows.length} line${rows.length === 1 ? '' : 's'}${summary ? ` · ${esc(summary)}` : ''}</div>
<p style="font-size:14px;margin:0 0 6px;">${esc(opts.greeting)}</p>
${rule.message ? `<p style="font-size:14px;margin:0 0 12px;">${esc(rule.message).replace(/\n/g, '<br>')}</p>` : ''}
${table}
${opts.appUrl ? `<p style="margin:16px 0 0;"><a href="${esc(opts.appUrl)}" style="background:#1F4E79;color:#FFFFFF;padding:8px 14px;border-radius:6px;text-decoration:none;font-size:14px;">Open PO Tracker</a></p>` : ''}
<p style="color:#888888;font-size:11px;margin-top:18px;">Sent by the PO Tracker alert “${esc(rule.name)}” (${esc(describeSchedule(rule))}). Change or stop it in the app under Alerts.</p>
</body></html>`;
}

/** Person lookup id in a row ('' when not set). */
function personOf(item: LocalItem, def: FieldDef): string {
  const raw = readRaw(item.fields, def);
  return raw === null || raw === undefined || raw === '' ? '' : String(raw);
}

function fileSafe(s: string): string {
  return s.replace(/[^\w -]+/g, '').trim() || 'alert';
}

/**
 * Who gets what for one run:
 * - with a person column, each person with an email gets only their lines;
 * - the extra addresses get the full list (grouped by the person column).
 */
export function buildAlertMessages(opts: {
  rule: AlertRule;
  items: LocalItem[];
  schema: Schema;
  ctx: ValueContext;
  people: PersonInfo[];
  now: number;
  appUrl?: string;
  /** Skip building Excel files (previews). */
  noAttachments?: boolean;
  /** The lines to send, already chosen (assignment alerts); otherwise the rule's conditions pick them. */
  rows?: LocalItem[];
}): { messages: AlertMessage[]; rows: LocalItem[]; noEmail: { name: string; count: number }[] } {
  const { rule, schema, ctx, now } = opts;
  const rows = opts.rows ?? runReport(opts.items, toReport(rule, !!rule.personField), schema, ctx);
  const date = new Date(now);
  const dateText = date.toLocaleDateString('en-US', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric', timeZone: ctx.timeZone });
  const ymd = localTime(now, ctx.timeZone).ymd;
  const messages: AlertMessage[] = [];
  const noEmail: { name: string; count: number }[] = [];
  const attach = (report: Report, list: LocalItem[], suffix: string) =>
    rule.attachExcel && !opts.noAttachments && list.length
      ? { name: `${fileSafe(rule.name)}${suffix ? ` - ${fileSafe(suffix)}` : ''} ${ymd}.xlsx`, bytes: reportXlsx(list, report, schema, ctx, describeConditions(rule.conditions, schema, ctx), date) }
      : undefined;

  const personDef = rule.personField ? schema.byName[rule.personField] : undefined;
  if (personDef) {
    const byId = new Map<string, LocalItem[]>();
    for (const r of rows) {
      const id = personOf(r, personDef);
      if (!byId.has(id)) byId.set(id, []);
      byId.get(id)!.push(r);
    }
    for (const [id, list] of byId) {
      const p = id ? opts.people.find((x) => x.lookupId === id) : undefined;
      if (!p?.email) {
        noEmail.push({ name: id ? (p?.name ?? ctx.people[id] ?? `User #${id}`) : UNASSIGNED, count: list.length });
        continue;
      }
      const report = toReport(rule, false);
      messages.push({
        kind: 'person',
        to: [{ name: p.name, email: p.email }],
        subject: `${rule.name}: ${list.length} line${list.length === 1 ? '' : 's'}`,
        html: alertEmailHtml({ rule, greeting: `Hi ${p.name.split(' ')[0]},`, rows: list, schema, ctx, grouped: false, appUrl: opts.appUrl, dateText }),
        lineCount: list.length,
        attachment: attach(report, list, p.name),
      });
    }
  }
  if (rule.emails.length && (rows.length || rule.sendEmpty)) {
    const grouped = !!personDef;
    messages.push({
      kind: 'full',
      to: rule.emails.map((e) => ({ name: e, email: e })),
      subject: `${rule.name}: ${rows.length} line${rows.length === 1 ? '' : 's'}`,
      html: alertEmailHtml({ rule, greeting: 'Hello,', rows, schema, ctx, grouped, appUrl: opts.appUrl, dateText }),
      lineCount: rows.length,
      attachment: attach(toReport(rule, grouped), rows, ''),
    });
  }
  return { messages, rows, noEmail };
}

/** Base64 for email attachments (works in Workers, browsers and Hermes). */
export function toBase64(bytes: Uint8Array): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

/** Person lookup ids on a line (a person column can allow several people). */
function personIds(item: LocalItem, def: FieldDef): string[] {
  const raw = readRaw(item.fields, def);
  if (raw === null || raw === undefined || raw === '') return [];
  const list = Array.isArray(raw) ? raw : String(raw).split(/[,;]/);
  return list.map((x) => String(x).trim()).filter(Boolean);
}

/**
 * Assignment alerts: compares who is on each line now with the last check.
 * State format: "v1|<item id>:<person id>[+<person id>],..." (small enough for a text column).
 * Returns the lines newly assigned to someone (a new person on an existing line, or a new line
 * with a person), or null on the first check, which only records the current state.
 */
export function assignmentChanges(
  items: LocalItem[],
  personDef: FieldDef,
  prevState: string | null | undefined,
): { state: string; assigned: { item: LocalItem; people: string[] }[] | null } {
  const now = new Map<string, string[]>();
  for (const it of items) {
    const ids = personIds(it, personDef);
    if (it.spId && ids.length) now.set(it.spId, ids);
  }
  const state = 'v1|' + [...now].map(([id, p]) => `${id}:${p.join('+')}`).join(',');
  if (!prevState?.startsWith('v1|')) return { state, assigned: null };
  const prev = new Map<string, string[]>();
  for (const part of prevState.slice(3).split(',')) {
    const [id, p] = part.split(':');
    if (id && p) prev.set(id, p.split('+'));
  }
  const byId = new Map(items.map((i) => [i.spId, i]));
  const assigned: { item: LocalItem; people: string[] }[] = [];
  for (const [id, ids] of now) {
    const before = prev.get(id) ?? [];
    const added = ids.filter((x) => !before.includes(x));
    if (added.length) assigned.push({ item: byId.get(id)!, people: added });
  }
  return { state, assigned };
}
