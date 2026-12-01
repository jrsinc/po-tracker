import { zip } from './zip';

/**
 * Small .xlsx writer: each sheet has a title, a subtitle and one real Excel table (filter
 * buttons, banded rows, header repeated when printed), plus optional rows under the table.
 */

/** Named cell formats (see STYLES below). */
export type CellStyle =
  | 'title'
  | 'subtitle'
  | 'date'
  | 'wrap'
  | 'bold'
  | 'status-active'
  | 'status-ready'
  | 'status-stored'
  | 'status-completed'
  | 'status-cancelled'
  | 'group';

export interface Cell {
  v: string | number | null;
  s?: CellStyle;
}

export interface SheetColumn {
  header: string;
  /** Width in characters; computed from the content when omitted. */
  width?: number;
  wrap?: boolean;
}

export interface SheetSpec {
  name: string;
  title?: string;
  subtitle?: string;
  columns: SheetColumn[];
  rows: Cell[][];
  /** Excel table style, e.g. TableStyleMedium2 (blue). */
  tableStyle?: string;
  /** Rows written under the table (e.g. totals). */
  after?: Cell[][];
}

// cellXfs index for each named style.
const STYLE_INDEX: Record<CellStyle, number> = {
  title: 1,
  subtitle: 2,
  date: 3,
  wrap: 4,
  'status-active': 5,
  'status-ready': 6,
  'status-stored': 7,
  'status-completed': 8,
  'status-cancelled': 9,
  bold: 10,
  group: 11,
};

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="dd\\-mmm\\-yyyy"/></numFmts>
<fonts count="10">
<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="16"/><color rgb="FF1F4E79"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><i/><sz val="10"/><color rgb="FF595959"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color rgb="FF1D4ED8"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color rgb="FF6D28D9"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color rgb="FFB45309"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color rgb="FF15803D"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color rgb="FFB91C1C"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color rgb="FF1F4E79"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
</fonts>
<fills count="8">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFEDE9FE"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="12">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="4" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="5" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="6" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="7" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="8" fillId="6" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="9" fillId="7" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

/** Excel serial number for a calendar date 'YYYY-MM-DD'. */
export function excelDate(ymd: string): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(ymd);
  if (!m) return null;
  return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86_400_000 + 25_569;
}

export function colLetter(i: number): string {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

function esc(s: string): string {
  // Characters XML 1.0 does not allow are dropped.
  return s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Sheet names: max 31 characters, no []:*?/\ and unique. */
function sheetName(name: string, used: Set<string>): string {
  const base = name.replace(/[[\]:*?/\\]/g, ' ').trim().slice(0, 31) || 'Sheet';
  let n = base;
  for (let i = 2; used.has(n.toLowerCase()); i++) n = `${base.slice(0, 28)} ${i}`;
  used.add(n.toLowerCase());
  return n;
}

/** Table headers must be unique and on one line. */
function uniqueHeaders(cols: SheetColumn[]): string[] {
  const seen = new Set<string>();
  return cols.map((c, i) => {
    const base = c.header.replace(/[\r\n\t]+/g, ' ').trim() || `Column ${i + 1}`;
    let h = base;
    for (let k = 2; seen.has(h.toLowerCase()); k++) h = `${base} ${k}`;
    seen.add(h.toLowerCase());
    return h;
  });
}

class SharedStrings {
  list: string[] = [];
  private index = new Map<string, number>();
  id(s: string): number {
    let i = this.index.get(s);
    if (i === undefined) {
      i = this.list.length;
      this.list.push(s);
      this.index.set(s, i);
    }
    return i;
  }
  xml(): string {
    const items = this.list.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${this.list.length}" uniqueCount="${this.list.length}">${items}</sst>`;
  }
}

function cellXml(ref: string, c: Cell | undefined, sst: SharedStrings): string {
  if (!c) return '';
  const s = c.s ? ` s="${STYLE_INDEX[c.s]}"` : '';
  if (c.v === null || c.v === '') return s ? `<c r="${ref}"${s}/>` : '';
  if (typeof c.v === 'number') return Number.isFinite(c.v) ? `<c r="${ref}"${s}><v>${c.v}</v></c>` : '';
  return `<c r="${ref}"${s} t="s"><v>${sst.id(c.v.slice(0, 32_767))}</v></c>`;
}

function rowXml(r: number, cells: Cell[], sst: SharedStrings, height?: number): string {
  const inner = cells.map((c, i) => cellXml(`${colLetter(i)}${r}`, c, sst)).join('');
  const ht = height ? ` ht="${height}" customHeight="1"` : '';
  return `<row r="${r}"${ht}>${inner}</row>`;
}

function autoWidth(col: SheetColumn, header: string, rows: Cell[][], i: number): number {
  if (col.width) return col.width;
  let max = header.length + 3; // room for the filter button
  for (const r of rows) {
    const v = r[i]?.v;
    const len = v === null || v === undefined ? 0 : r[i]?.s === 'date' ? 12 : String(v).length;
    if (len > max) max = len;
  }
  return Math.min(Math.max(max + 2, 8), col.wrap ? 50 : 60);
}

interface BuiltSheet {
  name: string;
  xml: string;
  table: string;
  headerRow: number;
}

function buildSheet(spec: SheetSpec, index: number, sst: SharedStrings, used: Set<string>): BuiltSheet {
  const name = sheetName(spec.name, used);
  const headers = uniqueHeaders(spec.columns);
  const ncol = Math.max(headers.length, 1);
  const lastCol = colLetter(ncol - 1);
  const rows: string[] = [];
  let r = 1;
  if (spec.title) rows.push(rowXml(r++, [{ v: spec.title, s: 'title' }], sst, 24));
  if (spec.subtitle) rows.push(rowXml(r++, [{ v: spec.subtitle, s: 'subtitle' }], sst));
  if (spec.title || spec.subtitle) r++; // blank line before the table
  const headerRow = r;
  rows.push(rowXml(r++, headers.map((h) => ({ v: h })), sst));
  const data = spec.rows.length ? spec.rows : [[]]; // a table needs at least one data row
  for (const cells of data) rows.push(rowXml(r++, cells, sst));
  const lastTableRow = r - 1;
  if (spec.after?.length) {
    r++;
    for (const cells of spec.after) rows.push(rowXml(r++, cells, sst));
  }

  const cols = spec.columns
    .map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${autoWidth(c, headers[i] ?? c.header, spec.rows, i).toFixed(1)}" customWidth="1"/>`)
    .join('');
  const ref = `A${headerRow}:${lastCol}${lastTableRow}`;
  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>` +
    `<dimension ref="A1:${lastCol}${Math.max(r - 1, 1)}"/>` +
    `<sheetViews><sheetView workbookViewId="0"${index === 0 ? ' tabSelected="1"' : ''}>` +
    `<pane ySplit="${headerRow}" topLeftCell="A${headerRow + 1}" activePane="bottomLeft" state="frozen"/>` +
    `<selection pane="bottomLeft" activeCell="A${headerRow + 1}" sqref="A${headerRow + 1}"/></sheetView></sheetViews>` +
    `<sheetFormatPr defaultRowHeight="15"/>` +
    (cols ? `<cols>${cols}</cols>` : '') +
    `<sheetData>${rows.join('')}</sheetData>` +
    `<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>` +
    `<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>` +
    `<tableParts count="1"><tablePart r:id="rId1"/></tableParts>` +
    `</worksheet>`;

  const tableName = `Table${index + 1}`;
  const table =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${index + 1}" name="${tableName}" displayName="${tableName}" ref="${ref}" totalsRowShown="0">` +
    `<autoFilter ref="${ref}"/>` +
    `<tableColumns count="${ncol}">${headers.map((h, i) => `<tableColumn id="${i + 1}" name="${esc(h)}"/>`).join('')}</tableColumns>` +
    `<tableStyleInfo name="${spec.tableStyle ?? 'TableStyleMedium2'}" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>` +
    `</table>`;
  return { name, xml, table, headerRow };
}

/** Builds the .xlsx file bytes. */
export function buildXlsx(sheets: SheetSpec[]): Uint8Array {
  const sst = new SharedStrings();
  const used = new Set<string>();
  const built = sheets.map((s, i) => buildSheet(s, i, sst, used));
  const quote = (n: string) => `'${n.replace(/'/g, "''")}'`;

  const workbook =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<bookViews><workbookView activeTab="0"/></bookViews>` +
    `<sheets>${built.map((b, i) => `<sheet name="${esc(b.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>` +
    `<definedNames>${built
      .map((b, i) => `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${esc(quote(b.name))}!$${b.headerRow}:$${b.headerRow}</definedName>`)
      .join('')}</definedNames>` +
    `</workbook>`;

  const n = built.length;
  const workbookRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    built
      .map(
        (_, i) =>
          `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
      )
      .join('') +
    `<Relationship Id="rId${n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId${n + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` +
    `</Relationships>`;

  const contentTypes =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    built
      .map(
        (_, i) =>
          `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
          `<Override PartName="/xl/tables/table${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`,
      )
      .join('') +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
    `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>` +
    `</Types>`;

  const rootRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
    `</Relationships>`;

  const sheetRels = (i: number) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table${i + 1}.xml"/>` +
    `</Relationships>`;

  return zip([
    { name: '[Content_Types].xml', data: contentTypes },
    { name: '_rels/.rels', data: rootRels },
    { name: 'xl/workbook.xml', data: workbook },
    { name: 'xl/_rels/workbook.xml.rels', data: workbookRels },
    { name: 'xl/styles.xml', data: STYLES_XML },
    ...built.flatMap((b, i) => [
      { name: `xl/worksheets/sheet${i + 1}.xml`, data: b.xml },
      { name: `xl/worksheets/_rels/sheet${i + 1}.xml.rels`, data: sheetRels(i) },
      { name: `xl/tables/table${i + 1}.xml`, data: b.table },
    ]),
    // Written last: every string has been collected by now.
    { name: 'xl/sharedStrings.xml', data: sst.xml() },
  ]);
}
