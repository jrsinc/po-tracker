import {
  alertTemplates,
  assignmentChanges,
  buildAlertMessages,
  cleanEmails,
  describeSchedule,
  invalidEmails,
  isDue,
  localTime,
  newAlertRule,
  normalizeRule,
  validateRule,
  type AlertRecord,
  type AlertRule,
} from '../../alerts/alerts';
import { sendDueAlerts, type GraphMailMessage } from '../../alerts/sender';
import type { LocalItem } from '../../db/repositories/items';
import { SAMPLE_COLUMNS } from '../../testing/fakeList';
import { buildSchema } from '../columnMapper';

const schema = buildSchema([...SAMPLE_COLUMNS, { name: 'Remarks', displayName: 'Remarks', text: { allowMultipleLines: true } }]);
const TZ = 'America/Los_Angeles';
const ctx = { timeZone: TZ, people: { '7': 'Pat Shah', '9': 'Ved Nasit', '11': 'No Mail' } as Record<string, string> };
const people = [
  { lookupId: '7', name: 'Pat Shah', email: 'pat@example.com' },
  { lookupId: '9', name: 'Ved Nasit', email: 'ved@example.com' },
  { lookupId: '11', name: 'No Mail', email: null },
];
const item = (id: string, fields: LocalItem['fields']): LocalItem => ({
  localId: id,
  spId: id,
  fields,
  etag: null,
  modifiedAt: null,
  modifiedBy: null,
  createdAt: null,
  dirty: false,
});
const items = [
  item('1', { Title: '901', Status: 'Active', AccountManagerLookupId: '7' }),
  item('2', { Title: '902', Status: 'Active', AccountManagerLookupId: '9' }),
  item('3', { Title: '903', Status: 'Active', AccountManagerLookupId: '7', Remarks: 'Waiting <COA>' }),
  item('4', { Title: '904', Status: 'Completed', AccountManagerLookupId: '7' }),
  item('5', { Title: '905', Status: 'Active' }),
  item('6', { Title: '906', Status: 'Active', AccountManagerLookupId: '11' }),
];
const monday = alertTemplates(schema)[0]!;
// Monday 30 Nov 2026, 07:30 in Los Angeles (15:30 UTC).
const MON_0730 = Date.parse('2026-11-30T15:30:00Z');

describe('alert rules', () => {
  it('has a Monday template: Status Active, each account manager, 7 AM', () => {
    expect(monday.personField).toBe('AccountManager');
    expect(monday.days).toEqual([1]);
    expect(describeSchedule(monday)).toBe('Every Monday at 7:00 AM');
    expect(describeSchedule({ ...monday, days: [1, 2, 3, 4, 5], hour: 14 })).toBe('Mon–Fri at 2:00 PM');
    expect(validateRule({ ...monday, id: '' }, schema)).toEqual([]);
  });

  it('validates name, conditions, recipients and days', () => {
    expect(validateRule(newAlertRule(), schema)).toEqual([
      'Give the alert a name.',
      'Add at least one condition.',
      'Choose who gets it: a person column, email addresses, or both.',
    ]);
    expect(validateRule({ ...monday, days: [] }, schema)).toEqual(['Pick at least one day.']);
  });

  it('cleans email lists', () => {
    expect(cleanEmails('A@x.com; b@y.com,  a@x.com\nbad')).toEqual(['a@x.com', 'b@y.com']);
    expect(invalidEmails('a@x.com, bad, c@')).toEqual(['bad', 'c@']);
  });

  it('normalises stored rules', () => {
    const r = normalizeRule({ id: '5', name: ' ', days: [1, 9, 1], hour: 30, emails: ['X@Y.com', 'nope'] } as Partial<AlertRule>);
    expect(r).toMatchObject({ id: '5', name: 'Alert', days: [1], hour: 7, emails: ['x@y.com'], enabled: true, attachExcel: true });
  });
});

describe('schedule', () => {
  const rec = (patch: Partial<AlertRecord> = {}): AlertRecord => ({ rule: { ...monday, id: '1' }, lastSent: null, sendNow: false, lastResult: null, ...patch });

  it('uses the site time zone', () => {
    expect(localTime(MON_0730, TZ)).toMatchObject({ day: 1, hour: 7, minute: 30, ymd: '2026-11-30' });
    // 06:30 Monday in LA is still before 7 AM.
    expect(isDue(rec(), Date.parse('2026-11-30T14:30:00Z'), TZ)).toBeNull();
  });

  it('is due once on the scheduled day at or after the hour', () => {
    expect(isDue(rec(), MON_0730, TZ)).toBe('scheduled');
    expect(isDue(rec({ lastSent: '2026-11-30 07:05' }), MON_0730, TZ)).toBeNull();
    // Missed the 7 o'clock run: still sends later that Monday.
    expect(isDue(rec({ lastSent: '2026-11-23 07:05' }), MON_0730 + 5 * 3600_000, TZ)).toBe('scheduled');
    // Tuesday: not a scheduled day.
    expect(isDue(rec(), MON_0730 + 24 * 3600_000, TZ)).toBeNull();
    expect(isDue(rec({ rule: { ...monday, id: '1', enabled: false } }), MON_0730, TZ)).toBeNull();
  });

  it('sends on request whenever asked, even when paused', () => {
    expect(isDue(rec({ sendNow: true, rule: { ...monday, id: '1', enabled: false } }), MON_0730 + 24 * 3600_000, TZ)).toBe('now');
  });
});

describe('messages', () => {
  it('gives each account manager only their own lines', () => {
    const { messages, rows, noEmail } = buildAlertMessages({ rule: monday, items, schema, ctx, people, now: MON_0730 });
    expect(rows).toHaveLength(5);
    const byTo = Object.fromEntries(messages.map((m) => [m.to[0]!.email, m]));
    expect(Object.keys(byTo).sort()).toEqual(['pat@example.com', 'ved@example.com']);
    expect(byTo['pat@example.com']!.lineCount).toBe(2);
    expect(byTo['pat@example.com']!.html).toContain('Hi Pat,');
    expect(byTo['pat@example.com']!.html).toContain('Waiting &lt;COA&gt;');
    expect(byTo['pat@example.com']!.html).not.toContain('902');
    expect(byTo['pat@example.com']!.attachment?.name).toBe('Monday my active orders - Pat Shah 2026-11-30.xlsx');
    expect(noEmail).toEqual([
      { name: 'No Mail', count: 1 },
      { name: 'Not assigned', count: 1 },
    ]);
  });

  it('sends the full list, grouped, to extra addresses', () => {
    const rule = { ...monday, emails: ['boss@example.com'] };
    const full = buildAlertMessages({ rule, items, schema, ctx, people, now: MON_0730, noAttachments: true }).messages.find((m) => m.kind === 'full')!;
    expect(full.lineCount).toBe(5);
    expect(full.html).toContain('<b>Pat Shah</b>');
    expect(full.html).toContain('<b>Not assigned</b>');
    expect(full.attachment).toBeUndefined();
  });

  it('skips the full list when nothing matches unless asked', () => {
    const rule: AlertRule = { ...monday, personField: undefined, emails: ['boss@example.com'], conditions: { match: 'all', conditions: [{ id: 'c', field: 'Status', op: 'eq', value: 'Stored' }] } };
    expect(buildAlertMessages({ rule, items, schema, ctx, people, now: MON_0730 }).messages).toEqual([]);
    const empty = buildAlertMessages({ rule: { ...rule, sendEmpty: true }, items, schema, ctx, people, now: MON_0730 }).messages;
    expect(empty).toHaveLength(1);
    expect(empty[0]!.html).toContain('Nothing to report');
  });
});

describe('sender', () => {
  function setup(records: AlertRecord[], failFor?: string, data: LocalItem[] = items) {
    const sent: GraphMailMessage[] = [];
    const marks: { id: string; at?: string; result: string }[] = [];
    const states: { id: string; state: string }[] = [];
    let loads = 0;
    const deps = {
      alerts: {
        all: async () => records,
        markSent: async (id: string, at: string, result: string) => void marks.push({ id, at, result }),
        markResult: async (id: string, result: string) => void marks.push({ id, result }),
        saveState: async (id: string, state: string) => void states.push({ id, state }),
      },
      loadData: async () => {
        loads++;
        return { schema, items: data, people };
      },
      sendMail: async (m: GraphMailMessage) => {
        if (m.message.toRecipients[0]!.emailAddress.address === failFor) throw new Error('Mailbox not found');
        sent.push(m);
      },
      now: MON_0730,
      timeZone: TZ,
      appUrl: 'https://po.example.com',
    };
    return { deps, sent, marks, states, loads: () => loads };
  }

  it('sends due alerts with the Excel attached and records the run', async () => {
    const t = setup([{ rule: { ...monday, id: '12' }, lastSent: '2026-11-23 07:05', sendNow: false, lastResult: null }]);
    await sendDueAlerts(t.deps);
    expect(t.sent).toHaveLength(2);
    const pat = t.sent.find((m) => m.message.toRecipients[0]!.emailAddress.address === 'pat@example.com')!;
    expect(pat.message.subject).toBe('Monday: my active orders: 2 lines');
    expect(pat.message.body.content).toContain('https://po.example.com');
    expect(pat.message.attachments![0]!.contentBytes.length).toBeGreaterThan(100);
    expect(t.marks).toEqual([
      { id: '12', at: '2026-11-30 07:30', result: '2 of 2 email(s) sent, 5 line(s); 1 line(s) for No Mail not sent (no email address); 1 line(s) for Not assigned not sent (no email address)' },
    ]);
  });

  it('does not load the PO list when nothing is due', async () => {
    const t = setup([{ rule: { ...monday, id: '12' }, lastSent: '2026-11-30 07:05', sendNow: false, lastResult: null }]);
    expect(await sendDueAlerts(t.deps)).toEqual(['1 alert(s), none due.']);
    expect(t.loads()).toBe(0);
  });

  it('keeps going when one email fails, and retries next run when none went out', async () => {
    const one = setup([{ rule: { ...monday, id: '12' }, lastSent: null, sendNow: false, lastResult: null }], 'ved@example.com');
    await sendDueAlerts(one.deps);
    expect(one.sent).toHaveLength(1);
    expect(one.marks[0]!.at).toBe('2026-11-30 07:30');
    expect(one.marks[0]!.result).toContain('error ved@example.com: Mailbox not found');

    const rule: AlertRule = { ...monday, id: '13', personField: undefined, emails: ['ved@example.com'] };
    const none = setup([{ rule, lastSent: null, sendNow: true, lastResult: null }], 'ved@example.com');
    await sendDueAlerts(none.deps);
    expect(none.marks).toEqual([{ id: '13', result: expect.stringMatching(/^Failed: 0 of 1 email\(s\) sent/) }]);
  });

  const assignedRule: AlertRule = { ...alertTemplates(schema)[2]!, id: '20' };

  it('assignment alert: first run only records who is on each line', async () => {
    const t = setup([{ rule: assignedRule, lastSent: null, sendNow: false, lastResult: null, state: null }]);
    await sendDueAlerts(t.deps);
    expect(t.sent).toHaveLength(0);
    expect(t.states).toEqual([{ id: '20', state: 'v1|1:7,2:9,3:7,4:7,6:11' }]);
    expect(t.marks[0]!.result).toContain('Watching 6 line(s)');
  });

  it('assignment alert: emails the new person their newly assigned lines', async () => {
    const changed = items.map((i) =>
      i.spId === '2' ? { ...i, fields: { ...i.fields, AccountManagerLookupId: '7' } } : i.spId === '5' ? { ...i, fields: { ...i.fields, AccountManagerLookupId: '9' } } : i,
    );
    const added = [...changed, item('7', { Title: '907', Status: 'Active', AccountManagerLookupId: '7' })];
    const t = setup([{ rule: assignedRule, lastSent: null, sendNow: false, lastResult: null, state: 'v1|1:7,2:9,3:7,4:7,6:11' }], undefined, added);
    await sendDueAlerts(t.deps);
    const to = (m: GraphMailMessage) => m.message.toRecipients[0]!.emailAddress.address;
    expect(t.sent.map(to).sort()).toEqual(['pat@example.com', 'ved@example.com']);
    const pat = t.sent.find((m) => to(m) === 'pat@example.com')!;
    expect(pat.message.subject).toBe('New assignment: email the account manager: 2 lines');
    expect(pat.message.body.content).toContain('902');
    expect(pat.message.body.content).toContain('907');
    expect(pat.message.body.content).not.toContain('901');
    expect(pat.message.body.content).toContain('When a line is assigned');
    expect(t.marks[0]!.result).toContain('2 of 2 email(s) sent, 3 line(s) (new assignments)');
    expect(t.states[0]!.state).toBe('v1|1:7,2:7,3:7,4:7,5:9,6:11,7:7');

    // Next run with nothing changed: no email, nothing written.
    const again = setup([{ rule: assignedRule, lastSent: null, sendNow: false, lastResult: null, state: t.states[0]!.state }], undefined, added);
    await sendDueAlerts(again.deps);
    expect(again.sent).toHaveLength(0);
    expect(again.states).toHaveLength(0);
  });

  it('assignment alert: conditions narrow which assignments are emailed', async () => {
    const rule: AlertRule = { ...assignedRule, conditions: monday.conditions };
    const prev = assignmentChanges(items, schema.byName.AccountManager!, null).state;
    const changed = items.map((i) => (i.spId === '4' || i.spId === '2' ? { ...i, fields: { ...i.fields, AccountManagerLookupId: '9' } } : i));
    const t = setup([{ rule, lastSent: null, sendNow: false, lastResult: null, state: prev }], undefined, changed);
    await sendDueAlerts(t.deps);
    // Line 4 is Completed, so only line 2... which was already Ved's: nothing new to send.
    expect(t.sent).toHaveLength(0);
    expect(t.states).toHaveLength(1);
  });

  it('assignment alerts need only a person column', () => {
    expect(validateRule(assignedRule, schema)).toEqual([]);
    expect(validateRule({ ...assignedRule, personField: undefined }, schema)).toHaveLength(1);
    expect(isDue({ rule: assignedRule, lastSent: null, sendNow: true, lastResult: null }, MON_0730, TZ)).toBeNull();
  });
});
