/** Values for a new PO line added in the table: blank, or copied from another line. */
import type { LocalItem } from '../db/repositories/items';
import type { FieldDef, Schema } from './columnMapper';
import { formFromFields, validateForm, type FormValues, type ValueContext } from './values';


/** Empty values for every column. */
export function blankValues(schema: Schema): FormValues {
  const out: FormValues = {};
  for (const f of schema.fields) out[f.name] = f.kind === 'boolean' ? false : f.kind === 'multichoice' ? [] : '';
  return out;
}

/**
 * Values for a copy of `item`: the columns shown in the table (like copying a row in SharePoint's grid),
 * with Line # one higher when it is a number. Other columns start empty.
 */
export function copyValues(item: LocalItem, shown: FieldDef[], schema: Schema, ctx: ValueContext): FormValues {
  const from = formFromFields(item.fields, schema, ctx);
  const out = blankValues(schema);
  for (const d of shown) if (!d.readOnly) out[d.name] = from[d.name] ?? out[d.name] ?? null;
  // Copy the PO's identity even if those columns are hidden, so the new line lands in the same PO.
  for (const k of ['folder', 'customer'] as const) {
    const d = schema.bySemantic[k];
    if (d && !d.readOnly) out[d.name] = from[d.name] ?? null;
  }
  const line = schema.bySemantic.line;
  if (line && !line.readOnly) {
    const v = String(from[line.name] ?? '').trim();
    out[line.name] = /^\d+$/.test(v) ? String(Number(v) + 1) : v;
  }
  return out;
}

/** Problems that stop the new line from being saved: required columns not shown, and invalid values. */
export function draftProblems(values: FormValues, schema: Schema, shown: FieldDef[]): { cell: Record<string, string>; hidden: string[] } {
  const errs = validateForm(values, schema);
  const shownNames = new Set(shown.map((d) => d.name));
  const cell: Record<string, string> = {};
  const hidden: string[] = [];
  for (const [name, msg] of Object.entries(errs)) {
    if (shownNames.has(name)) cell[name] = msg;
    else hidden.push(schema.byName[name]?.label ?? name);
  }
  return { cell, hidden };
}
