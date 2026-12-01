import { writeFileSync } from 'fs';
import type { LocalItem } from '../../db/repositories/items';
import { reportHtml, reportXlsx } from '../../reports/reportExport';
import { builtInReports, runReport } from '../../reports/reports';
import { excelDate } from '../../reports/xlsx';
import { crc32 } from '../../reports/zip';
import { SAMPLE_COLUMNS } from '../../testing/fakeList';
import { buildSchema } from '../columnMapper';

const schema = buildSchema([
  ...SAMPLE_COLUMNS,
  { name: 'Remarks', displayName: 'Remarks', text: { allowMultipleLines: true } },
  { name: 'Trackingno_x002e_', displayName: 'AWB#', text: {} },
]);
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

/** Reads the entries of a stored (uncompressed) zip. */
function unzip(bytes: Uint8Array): Map<string, string> {
  const out = new Map<string, string>();
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let p = 0;
  while (v.getUint32(p, true) === 0x04034b50) {
    const crc = v.getUint32(p + 14, true);
    const size = v.getUint32(p + 18, true);
    const nameLen = v.getUint16(p + 26, true);
    const name = Buffer.from(bytes.subarray(p + 30, p + 30 + nameLen)).toString('utf8');
    const data = bytes.subarray(p + 30 + nameLen, p + 30 + nameLen + size);
    expect(crc32(data)).toBe(crc);
    out.set(name, Buffer.from(data).toString('utf8'));
    p += 30 + nameLen + size;
  }
  return out;
}

const preset = builtInReports(schema).find((r) => r.id === 'daily-meeting')!;
const meet = { ...preset, columns: [...preset.columns, 'ReceivedDate'] };
const rows = runReport(
  [
    item('1', { Title: '10', Status: 'Active', AccountManagerLookupId: '9', ReceivedDate: '2026-03-05T08:00:00Z', Remarks: 'Waiting on <COA> & docs' }),
    item('2', { Title: '11', Status: 'Ready to Ship', AccountManagerLookupId: '7', ProductName: 'Ünïcode — “quotes”' }),
    item('3', { Title: '13', Status: 'Active' }),
  ],
  meet,
  schema,
  ctx,
);

describe('report export', () => {
  it('converts dates to Excel serial numbers', () => {
    expect(excelDate('1900-03-01')).toBe(61);
    expect(excelDate('2026-03-05')).toBe(46086);
    expect(excelDate('bad')).toBeNull();
  });

  it('builds a valid xlsx with an Excel table and a summary sheet for grouped reports', () => {
    const bytes = reportXlsx(rows, meet, schema, ctx, 'Status is Active or Ready to Ship', new Date(2026, 10, 30));
    if (process.env.XLSX_OUT) writeFileSync(process.env.XLSX_OUT, bytes);
    const files = unzip(bytes);
    expect([...files.keys()]).toEqual(
      expect.arrayContaining([
        '[Content_Types].xml',
        'xl/workbook.xml',
        'xl/worksheets/sheet1.xml',
        'xl/tables/table1.xml',
        'xl/worksheets/sheet2.xml',
        'xl/tables/table2.xml',
        'xl/sharedStrings.xml',
      ]),
    );
    const t1 = files.get('xl/tables/table1.xml')!;
    // Title, subtitle, blank, header on row 4; 3 data rows.
    expect(t1).toContain('ref="A4:');
    expect(t1).toMatch(/ref="A4:[A-Z]+7"/);
    expect(t1).toContain('<tableColumn id="1" name="S.No"/>');
    expect(t1).toContain('name="Account Manager"');
    const strings = files.get('xl/sharedStrings.xml')!;
    expect(strings).toContain('Waiting on &lt;COA&gt; &amp; docs');
    expect(strings).toContain('Ünïcode — “quotes”');
    expect(strings).toContain('Not assigned');
    // Received date written as a real date.
    expect(files.get('xl/worksheets/sheet1.xml')).toContain('<v>46086</v>');
    expect(files.get('xl/workbook.xml')).toContain('<sheet name="Summary"');
  });

  it('prints every line, grouped, with headers repeated on each page', () => {
    const html = reportHtml(rows, meet, schema, ctx, 'Status is Active or Ready to Ship', new Date(2026, 10, 30));
    if (process.env.HTML_OUT) writeFileSync(process.env.HTML_OUT, html);
    expect(html).toContain('@page { size: A4 landscape');
    expect(html).toContain('display: table-header-group');
    expect((html.match(/<td class="sno">/g) ?? []).length).toBe(3);
    expect(html).toContain('<b>Pat Shah</b>');
    expect(html).toContain('<b>Not assigned</b>');
    expect(html).toContain('Waiting on &lt;COA&gt; &amp; docs');
  });
});
