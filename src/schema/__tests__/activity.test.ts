import { ActivityApi, toActivityFields, type ActivityRow } from '../../audit/activityList';
import { activityPeople, activityXlsx, filterActivity } from '../../audit/activityView';
import { GraphHttp } from '../../graph/http';

const row = (id: string, person: string, action: string, po: string, level: ActivityRow['level'] = 'info'): ActivityRow => ({
  id,
  at: `2026-12-03T1${id}:00:00Z`,
  person,
  action,
  po,
  details: 'Status: Active → Completed',
  device: 'Web · Edge on Windows · app 1.0.0',
  level,
});
const rows = [
  row('1', 'Pat <p@x.com>', 'Edited', '922 / line 1'),
  row('2', 'Pat <p@x.com>', 'SharePoint refused the change', '922 / line 1', 'error'),
  row('3', 'Ved <v@x.com>', 'Edited', '930 / line 2'),
];

describe('activity log view', () => {
  it('filters by person, problems and search words', () => {
    expect(filterActivity(rows, { person: 'Pat <p@x.com>', search: '', problemsOnly: false })).toHaveLength(2);
    expect(filterActivity(rows, { person: '', search: '', problemsOnly: true }).map((r) => r.id)).toEqual(['2']);
    expect(filterActivity(rows, { person: '', search: '930 completed', problemsOnly: false }).map((r) => r.id)).toEqual(['3']);
    expect(activityPeople(rows)).toEqual([
      { person: 'Pat <p@x.com>', count: 2, problems: 1 },
      { person: 'Ved <v@x.com>', count: 1, problems: 0 },
    ]);
  });

  it('exports an Excel file', () => {
    const bytes = activityXlsx(rows, '7 days');
    expect(Buffer.from(bytes.subarray(0, 2)).toString()).toBe('PK');
  });

  it('uploads queued events in batches and reports which were saved', async () => {
    const bodies: { url: string; body: { requests?: { id: string; body: { fields: Record<string, unknown> } }[] } }[] = [];
    const http = new GraphHttp({
      getToken: async () => 't',
      sleep: async () => undefined,
      fetch: (async (url: string, init: RequestInit) => {
        const body = init.body ? JSON.parse(String(init.body)) : {};
        bodies.push({ url, body });
        if (url.includes('/lists?')) return new Response(JSON.stringify({ value: [{ id: 'L1', name: 'x', displayName: 'PO Tracker Activity' }] }));
        const reqs = body.requests as { id: string }[];
        // The second event is refused (e.g. throttled): it stays queued.
        return new Response(JSON.stringify({ responses: reqs.map((r) => ({ id: r.id, status: r.id === '2' ? 429 : 201 })) }));
      }) as unknown as typeof fetch,
    });
    const api = new ActivityApi(http, 'S1');
    const ev = (id: number) => ({ id, at: Date.parse('2026-12-03T10:00:00Z'), who: id === 1 ? 'Pat <p@x.com>' : null, action: 'Edited', po: '922', details: 'x', level: 'info' as const });
    const saved = await api.add([ev(1), ev(2), ev(3)], 'Android · app 1.0.0', 'Ved <v@x.com>');
    expect(saved).toEqual([1, 3]);
    const batch = bodies.find((b) => b.url.endsWith('/$batch'))!.body.requests!;
    expect(batch).toHaveLength(3);
    expect(batch[0]!.body.fields).toEqual(toActivityFields(ev(1), 'Android · app 1.0.0', null));
    // Events recorded before the person was known get the signed-in user at upload.
    expect(batch[1]!.body.fields.Person).toBe('Ved <v@x.com>');
    expect(batch[0]!.body.fields.EventTime).toBe('2026-12-03T10:00:00.000Z');
  });
});
