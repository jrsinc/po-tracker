/**
 * "Email report": the report as an email from the signed-in user's own mailbox, with the table
 * in the email and/or the Excel file attached.
 */
import { cleanEmails, emailTableHtml, escHtml, invalidEmails, toBase64 } from '../alerts/alerts';
import type { GraphMailMessage } from '../alerts/sender';
import type { LocalItem } from '../db/repositories/items';
import type { Schema } from '../schema/columnMapper';
import type { ValueContext } from '../schema/values';
import { exportFileName, reportXlsx } from './reportExport';
import type { Report } from './reports';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** Above this many lines the table is left out of the email body (the Excel file has them all). */
export const EMAIL_TABLE_MAX_LINES = 500;

export interface ReportEmailOptions {
  to: string[];
  cc: string[];
  subject: string;
  message: string;
  includeTable: boolean;
  attachExcel: boolean;
}

export function defaultSubject(report: Report, now: Date = new Date()): string {
  return `${report.name} – ${now.toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' })}`;
}

export function reportEmailHtml(opts: {
  rows: LocalItem[];
  report: Report;
  schema: Schema;
  ctx: ValueContext;
  summary: string;
  message: string;
  includeTable: boolean;
  attachmentName?: string;
  senderName?: string;
  now?: Date;
}): string {
  const { rows, report } = opts;
  const now = opts.now ?? new Date();
  const dateText = now.toLocaleDateString(undefined, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
  const n = rows.length;
  const tooBig = opts.includeTable && n > EMAIL_TABLE_MAX_LINES;
  const table = opts.includeTable && !tooBig ? emailTableHtml(rows, report, opts.schema, opts.ctx) : '';
  const note = tooBig
    ? `<p style="font-size:13px;color:#555555;">${n} lines are too many to show in the email${opts.attachmentName ? '; they are all in the attached Excel file' : ''}.</p>`
    : '';
  const attached = opts.attachmentName
    ? `<p style="font-size:13px;color:#555555;margin:12px 0 0;">Attached: <b>${escHtml(opts.attachmentName)}</b></p>`
    : '';
  return `<!doctype html><html><body style="margin:0;padding:16px;font-family:Segoe UI,Arial,sans-serif;color:#111111;">
${opts.message.trim() ? `<p style="font-size:14px;margin:0 0 14px;">${escHtml(opts.message.trim()).replace(/\n/g, '<br>')}</p>` : ''}
<h2 style="margin:0 0 4px;color:#1F4E79;font-size:20px;">${escHtml(report.name)}</h2>
<div style="color:#555555;font-size:13px;margin-bottom:12px;">${escHtml(dateText)} · ${n} line${n === 1 ? '' : 's'}${opts.summary ? ` · ${escHtml(opts.summary)}` : ''}</div>
${table}${note}${attached}
<p style="color:#888888;font-size:11px;margin-top:18px;">Sent from PO Tracker${opts.senderName ? ` by ${escHtml(opts.senderName)}` : ''}.</p>
</body></html>`;
}

/** The Graph sendMail body, plus its approximate size (Graph limit about 4 MB). */
export function reportEmail(opts: {
  rows: LocalItem[];
  report: Report;
  schema: Schema;
  ctx: ValueContext;
  summary: string;
  email: ReportEmailOptions;
  senderName?: string;
  now?: Date;
}): { mail: GraphMailMessage; html: string; bytes: number } {
  const { rows, report, schema, ctx, summary, email } = opts;
  const now = opts.now ?? new Date();
  const fileName = exportFileName(report, 'xlsx', now);
  const xlsx = email.attachExcel ? reportXlsx(rows, report, schema, ctx, summary, now) : null;
  const html = reportEmailHtml({
    rows,
    report,
    schema,
    ctx,
    summary,
    message: email.message,
    includeTable: email.includeTable,
    attachmentName: xlsx ? fileName : undefined,
    senderName: opts.senderName,
    now,
  });
  const contentBytes = xlsx ? toBase64(xlsx) : '';
  const addr = (list: string[]) => list.map((a) => ({ emailAddress: { address: a } }));
  const mail: GraphMailMessage = {
    message: {
      subject: email.subject.trim() || defaultSubject(report, now),
      body: { contentType: 'HTML', content: html },
      toRecipients: addr(email.to),
      ccRecipients: email.cc.length ? addr(email.cc) : undefined,
      attachments: xlsx ? [{ '@odata.type': '#microsoft.graph.fileAttachment', name: fileName, contentType: XLSX_MIME, contentBytes }] : undefined,
    },
    saveToSentItems: true,
  };
  return { mail, html, bytes: html.length + contentBytes.length };
}

/** Problems that stop sending ([] = ok). */
export function emailProblems(toText: string, ccText: string, opts: { includeTable: boolean; attachExcel: boolean }): string[] {
  const out: string[] = [];
  if (!cleanEmails(toText).length) out.push('Add at least one address in To.');
  const bad = [...invalidEmails(toText), ...invalidEmails(ccText)];
  if (bad.length) out.push(`Not valid email addresses: ${bad.join(', ')}`);
  if (!opts.includeTable && !opts.attachExcel) out.push('Choose the table in the email, the Excel file, or both.');
  return out;
}
