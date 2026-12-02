import type { SemanticKey } from '../config/schemaGroups';
import type { FieldDef, Schema } from './columnMapper';
import { todayYmd, ymdToIso } from './dates';
import type { FormValue, FormValues } from './values';

/** Number column -> its date column, filled with today when the number is first entered. */
export const AUTO_DATE_PAIRS: [SemanticKey, SemanticKey][] = [
  ['customerPo', 'customerPoDate'],
  ['salesOrder', 'salesOrderDate'],
  ['vendorPo', 'vendorPoDate'],
  ['invoice', 'invoiceDate'],
];

const empty = (v: FormValue | undefined) => v === null || v === undefined || v === '' || (Array.isArray(v) && !v.length);

/**
 * Called on every change in a form. When a PO / SO / invoice number goes from empty to filled
 * and its date is empty, the date becomes today (it can still be changed by hand). A date that
 * already has a value is never changed or cleared.
 */
export function applyAutoDates(initial: FormValues, prev: FormValues, next: FormValues, schema: Schema, timeZone: string, now: number = Date.now()): FormValues {
  const ymd = todayYmd(timeZone, now);
  let out = next;
  for (const [numKey, dateKey] of AUTO_DATE_PAIRS) {
    const num = schema.bySemantic[numKey];
    const date = schema.bySemantic[dateKey];
    if (!num || !date || !isAutoDate(date)) continue;
    // Date-only columns take YYYY-MM-DD; date-and-time columns the start of today (site time).
    const today = date.kind === 'date' ? ymd : ymdToIso(ymd, timeZone);
    const was = prev[num.name];
    const now = out[num.name];
    if (empty(was) && !empty(now) && empty(out[date.name]) && empty(initial[date.name])) {
      out = { ...out, [date.name]: today };
    }
  }
  return out;
}

/** The date columns that can be filled automatically. */
export function autoDateDefs(schema: Schema): FieldDef[] {
  return AUTO_DATE_PAIRS.map(([n, d]) => (schema.bySemantic[n] ? schema.bySemantic[d] : undefined)).filter(
    (d): d is FieldDef => !!d && isAutoDate(d),
  );
}

function isAutoDate(d: FieldDef): boolean {
  return !d.readOnly && (d.kind === 'date' || d.kind === 'datetime');
}
