import type { LocalItem } from '../../db/repositories/items';
import { canSendMail, MailPermissionError, sendMyMail, tokenScopes } from '../../graph/mail';
import { GraphHttp } from '../../graph/http';
import { EMAIL_TABLE_MAX_LINES, emailProblems, reportEmail } from '../../reports/reportEmail';
import { builtInReports, runReport } from '../../reports/reports';
import { SAMPLE_COLUMNS } from '../../testing/fakeList';
import { buildSchema } from '../columnMapper';

const schema = buildSchema([...SAMPLE_COLUMNS, { name: 'Remarks', displayName: 'Remarks', text: { allowMultipleLines: true } }]);
const ctx = { timeZone: 'America/Los_Angeles', people: { '7': 'Pat Shah', '9': 'Ved Nasit' } as Record<string, string> };
const item = (localId: string, fields: LocalItem['fields']): LocalItem => ({
  localId,
  spId: localId,
  fields,
  etag: null,
  modifiedAt: null,
  modifiedBy: null,
  createdAt: null,
  dirty: false,
});
const report = builtInReports(schema).find((r) => r.id === 'daily-meeting')!;
const rows = runReport(
  [
    item('1', { Title: '10', Status: 'Active', AccountManagerLookupId: '9', Remarks: 'Waiting on <COA> & docs' }),
    item('2', { Title: '11', Status: 'Ready to Ship', AccountManagerLookupId: '7' }),
  ],
  report,
  schema,
  ctx,
);
const base = { to: ['a@x.com'], cc: ['b@x.com'], subject: 'Daily', message: 'Hi team,\nsee below', includeTable: true, attachExcel: true };

/** Unsigned JWT with the given claims (only the payload is read). */
const jwt = (claims: object) => `h.${Buffer.from(JSON.stringify(claims)).toString('base64url')}.s`;

describe('email report', () => {
  it('builds the message with table, message, CC and the Excel attachment', () => {
    const { mail, html } = reportEmail({ rows, report, schema, ctx, summary: 'Status is Active', email: base, senderName: 'Pat' });
    expect(rows).toHaveLength(2);
    expect(mail.message.subject).toBe('Daily');
    expect(mail.message.toRecipients).toEqual([{ emailAddress: { address: 'a@x.com' } }]);
    expect(mail.message.ccRecipients).toEqual([{ emailAddress: { address: 'b@x.com' } }]);
    expect(mail.saveToSentItems).toBe(true);
    const att = mail.message.attachments![0]!;
    expect(att.name).toMatch(/\.xlsx$/);
    expect(Buffer.from(att.contentBytes, 'base64').subarray(0, 2).toString()).toBe('PK');
    expect(html).toContain('Hi team,<br>see below');
    expect(html).toContain('Waiting on &lt;COA&gt; &amp; docs');
    expect(html).toContain('Ved Nasit');
    expect(html).toContain(`Attached: <b>${att.name}</b>`);
  });

  it('leaves out what was not chosen, and very long tables', () => {
    const noTable = reportEmail({ rows, report, schema, ctx, summary: '', email: { ...base, cc: [], includeTable: false } });
    expect(noTable.html).not.toContain('<table');
    expect(noTable.mail.message.ccRecipients).toBeUndefined();
    const noFile = reportEmail({ rows, report, schema, ctx, summary: '', email: { ...base, attachExcel: false } });
    expect(noFile.mail.message.attachments).toBeUndefined();
    const many = Array.from({ length: EMAIL_TABLE_MAX_LINES + 1 }, (_, i) => item(String(i), { Title: String(i), Status: 'Active' }));
    const big = reportEmail({ rows: many, report: { ...report, groupBy: undefined }, schema, ctx, summary: '', email: base });
    expect(big.html).not.toContain('<table');
    expect(big.html).toContain('too many to show');
  });

  it('checks the addresses and options', () => {
    expect(emailProblems('', '', { includeTable: true, attachExcel: false })).toEqual(['Add at least one address in To.']);
    expect(emailProblems('a@x.com, nope', 'bad@', { includeTable: true, attachExcel: true })).toEqual(['Not valid email addresses: nope, bad@']);
    expect(emailProblems('a@x.com', '', { includeTable: false, attachExcel: false })).toHaveLength(1);
    expect(emailProblems('a@x.com; b@x.com', '', { includeTable: false, attachExcel: true })).toEqual([]);
  });

  it('reads the permissions in the sign-in token', () => {
    expect(tokenScopes(jwt({ scp: 'Files.ReadWrite.All Mail.Send User.Read' }))).toContain('Mail.Send');
    expect(canSendMail(jwt({ scp: 'Files.ReadWrite.All Mail.Send' }))).toBe(true);
    expect(canSendMail(jwt({ scp: 'Sites.ReadWrite.All User.Read' }))).toBe(false);
    expect(canSendMail('not-a-token')).toBe(false);
  });

  it('sends through /me/sendMail and reports a missing permission', async () => {
    const calls: { url: string; body: string }[] = [];
    let status = 202;
    const http = new GraphHttp({
      getToken: async () => 'tok',
      sleep: async () => undefined,
      fetch: (async (url: string, init: RequestInit) => {
        calls.push({ url, body: String(init.body) });
        return new Response(status === 202 ? '' : JSON.stringify({ error: { code: 'ErrorAccessDenied', message: 'Access is denied.' } }), { status });
      }) as unknown as typeof fetch,
    });
    const { mail } = reportEmail({ rows, report, schema, ctx, summary: '', email: base });
    await sendMyMail(http, mail);
    expect(calls[0]!.url).toBe('https://graph.microsoft.com/v1.0/me/sendMail');
    expect(JSON.parse(calls[0]!.body).message.subject).toBe('Daily');
    status = 403;
    await expect(sendMyMail(http, mail)).rejects.toBeInstanceOf(MailPermissionError);
  });
});
