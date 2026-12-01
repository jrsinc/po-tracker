import type { LocalItem } from '../db/repositories/items';
import type { FieldDef, Schema } from '../schema/columnMapper';
import { isoToYmd } from '../schema/dates';
import { displayValue, readRaw, type ValueContext } from '../schema/values';
import { groupReport, reportDefs, type Report } from './reports';
import { buildXlsx, excelDate, type Cell, type CellStyle, type SheetSpec } from './xlsx';

/** File name without characters Windows / iOS don't allow. */
export function exportFileName(report: Report, ext: string, now: Date = new Date()): string {
  const date = now.toISOString().slice(0, 10);
  return `${report.name.replace(/[^\w -]+/g, '').trim() || 'report'} ${date}.${ext}`;
}

/** Status value -> colour key (shared by Excel and the printout). */
export function statusKey(status: string): 'active' | 'ready' | 'stored' | 'completed' | 'cancelled' | null {
  const v = status.trim().toLowerCase();
  if (v === 'active') return 'active';
  if (v.startsWith('ready')) return 'ready';
  if (v === 'stored') return 'stored';
  if (v === 'completed' || v === 'complete') return 'completed';
  if (v.startsWith('cancel')) return 'cancelled';
  return null;
}

function subtitle(rows: LocalItem[], summary: string, now: Date): string {
  const date = now.toLocaleDateString(undefined, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
  return `${date}  ·  ${rows.length} line${rows.length === 1 ? '' : 's'}${summary ? `  ·  ${summary}` : ''}`;
}

function excelCell(item: LocalItem, def: FieldDef, ctx: ValueContext, groupBy?: string): Cell {
  const text = displayValue(item.fields, def, ctx);
  if (!text) return { v: null };
  if (def.semantic === 'status') {
    const k = statusKey(text);
    return { v: text, s: k ? (`status-${k}` as CellStyle) : 'bold' };
  }
  if (def.name === groupBy) return { v: text, s: 'group' };
  if (def.kind === 'date') {
    const raw = readRaw(item.fields, def);
    const ymd = typeof raw === 'string' ? isoToYmd(raw, ctx.timeZone) : null;
    const serial = ymd ? excelDate(ymd) : null;
    return serial === null ? { v: text } : { v: serial, s: 'date' };
  }
  if (def.kind === 'number' || def.kind === 'currency') {
    const raw = readRaw(item.fields, def);
    if (typeof raw === 'number') return { v: raw };
  }
  if (def.kind === 'note' || text.length > 60) return { v: text, s: 'wrap' };
  return { v: text };
}

/** The report as an Excel workbook: a formatted table, plus a summary sheet for grouped reports. */
export function reportXlsx(rows: LocalItem[], report: Report, schema: Schema, ctx: ValueContext, summary: string, now: Date = new Date()): Uint8Array {
  const defs = reportDefs(report, schema);
  const sheets: SheetSpec[] = [
    {
      name: 'Report',
      title: report.name,
      subtitle: subtitle(rows, summary, now),
      columns: [{ header: 'S.No', width: 7 }, ...defs.map((d) => ({ header: d.label, wrap: d.kind === 'note' }))],
      rows: rows.map((r, i) => [{ v: i + 1 }, ...defs.map((d) => excelCell(r, d, ctx, report.groupBy))]),
    },
  ];

  const groups = groupReport(rows, report, schema, ctx);
  if (groups.length) {
    const groupLabel = schema.byName[report.groupBy!]?.label ?? 'Group';
    const statuses: string[] = [];
    for (const g of groups) for (const [st] of g.statusCounts) if (!statuses.includes(st)) statuses.push(st);
    const count = (g: (typeof groups)[number], st: string) => g.statusCounts.find((x) => x[0] === st)?.[1] ?? 0;
    sheets.push({
      name: 'Summary',
      title: `${report.name}: summary`,
      subtitle: subtitle(rows, '', now),
      tableStyle: 'TableStyleMedium9',
      columns: [{ header: groupLabel }, ...statuses.map((st) => ({ header: st, width: Math.max(st.length + 5, 10) })), { header: 'Total lines', width: 13 }],
      rows: groups.map((g) => [{ v: g.title, s: 'bold' as const }, ...statuses.map((st) => ({ v: count(g, st) || null })), { v: g.rows.length, s: 'bold' as const }]),
      after: [
        [
          { v: 'Total', s: 'bold' },
          ...statuses.map((st) => ({ v: groups.reduce((n, g) => n + count(g, st), 0), s: 'bold' as const })),
          { v: rows.length, s: 'bold' },
        ],
      ],
    });
  }
  return buildXlsx(sheets);
}

const h = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const STATUS_CSS: Record<string, [string, string]> = {
  active: ['#DBEAFE', '#1D4ED8'],
  ready: ['#EDE9FE', '#6D28D9'],
  stored: ['#FEF3C7', '#B45309'],
  completed: ['#DCFCE7', '#15803D'],
  cancelled: ['#FEE2E2', '#B91C1C'],
};

function htmlCell(item: LocalItem, def: FieldDef, ctx: ValueContext): string {
  const text = displayValue(item.fields, def, ctx);
  if (!text) return '<td class="empty">—</td>';
  if (def.semantic === 'status') {
    const k = statusKey(text);
    const [bg, fg] = (k && STATUS_CSS[k]) || ['#EEF0F3', '#333'];
    return `<td><span class="pill" style="background:${bg};color:${fg}">${h(text)}</span></td>`;
  }
  if (def.kind === 'date' || def.kind === 'datetime') return `<td class="date">${h(text)}</td>`;
  if (def.kind === 'number' || def.kind === 'currency') return `<td class="num">${h(text)}</td>`;
  return `<td>${h(text)}</td>`;
}

/**
 * The whole report as a print-ready HTML page (landscape A4, every line, column headers repeated
 * on each page). Printed directly, or saved as a PDF.
 */
export function reportHtml(rows: LocalItem[], report: Report, schema: Schema, ctx: ValueContext, summary: string, now: Date = new Date()): string {
  const groups = groupReport(rows, report, schema, ctx);
  // Grouped reports show the group as a band, not a column.
  const defs = reportDefs(report, schema).filter((d) => !groups.length || d.name !== report.groupBy);
  const ncol = defs.length + 1;
  const head = `<tr><th class="sno">S.No</th>${defs.map((d) => `<th>${h(d.label)}</th>`).join('')}</tr>`;
  const line = (r: LocalItem, i: number) => `<tr><td class="sno">${i + 1}</td>${defs.map((d) => htmlCell(r, d, ctx)).join('')}</tr>`;

  let body: string;
  if (groups.length) {
    body = groups
      .map((g) => {
        const counts = g.statusCounts.map(([st, n]) => `${h(st)} ${n}`).join(' · ');
        return (
          `<tbody class="group"><tr class="band"><td colspan="${ncol}"><b>${h(g.title)}</b>` +
          `<span class="count">${g.rows.length} line${g.rows.length === 1 ? '' : 's'}${counts ? ` · ${counts}` : ''}</span></td></tr>` +
          g.rows.map(line).join('') +
          `</tbody>`
        );
      })
      .join('');
  } else {
    body = `<tbody>${rows.map(line).join('')}</tbody>`;
  }

  return `<!doctype html>
<html><head><meta charset="utf-8"><title>${h(report.name)}</title>
<style>
  @page { size: A4 landscape; margin: 10mm 8mm; }
  * { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  body { font-family: -apple-system, "Segoe UI", Roboto, Arial, sans-serif; color: #111; margin: 0; }
  h1 { font-size: 16pt; color: #1F4E79; margin: 0 0 2px; }
  .sub { font-size: 8.5pt; color: #555; margin-bottom: 8px; }
  table { width: 100%; border-collapse: collapse; font-size: 8pt; table-layout: auto; }
  thead { display: table-header-group; }
  th { background: #1F4E79; color: #fff; text-align: left; padding: 4px 5px; font-weight: 700; border: 1px solid #1F4E79; }
  td { padding: 3px 5px; border: 1px solid #D0D7E2; vertical-align: top; word-break: break-word; overflow-wrap: anywhere; }
  tr { page-break-inside: avoid; break-inside: avoid; }
  tbody tr:nth-child(even) td { background: #F4F7FB; }
  tr.band td { background: #DDEBF7 !important; color: #1F4E79; font-size: 9pt; padding: 5px; border-color: #B4C7E7; }
  tr.band .count { font-weight: 400; margin-left: 10px; color: #333; }
  th.sno { width: 32px; text-align: right; }
  td.sno { text-align: right; color: #555; }
  .num { text-align: right; }
  .date { color: #1D4ED8; white-space: nowrap; }
  .empty { color: #AAA; }
  .pill { display: inline-block; padding: 1px 7px; border-radius: 9px; font-weight: 700; white-space: nowrap; }
</style></head>
<body>
  <h1>${h(report.name)}</h1>
  <div class="sub">${h(subtitle(rows, summary, now))}</div>
  <table><thead>${head}</thead>${body}</table>
</body></html>`;
}
