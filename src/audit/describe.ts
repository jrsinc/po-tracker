import type { FieldValues } from '../graph/types';
import type { FieldDef, Schema } from '../schema/columnMapper';
import { displayValue, fieldKey, type ValueContext } from '../schema/values';

/** Turns PO lines and changes into readable text for the activity log. */
export interface AuditDescriber {
  /** "922 / line 2 · Rigen Pharma" */
  po(fields: FieldValues): string;
  /** "Status: Active → Completed; Remarks: (empty) → Waiting on COA" */
  changes(before: FieldValues, after: FieldValues): string;
  /** Column names of a patch: "Status, Remarks" */
  columns(patch: FieldValues): string;
}

const short = (s: string) => (s.length > 120 ? `${s.slice(0, 117)}…` : s);

export function auditDescriber(schema: Schema | null, ctx: ValueContext): AuditDescriber {
  const byKey = new Map<string, FieldDef>();
  for (const f of schema?.fields ?? []) byKey.set(fieldKey(f), f);
  const label = (k: string) => byKey.get(k)?.label ?? k;
  const text = (k: string, v: unknown) => {
    if (v === null || v === undefined || v === '' || (Array.isArray(v) && !v.length)) return '(empty)';
    const def = byKey.get(k);
    const shown = def ? displayValue({ [k]: v } as FieldValues, def, ctx) : Array.isArray(v) ? v.join(', ') : String(v);
    return short(shown || String(v));
  };
  const val = (fields: FieldValues, def: FieldDef | undefined) => (def ? displayValue(fields, def, ctx) : '');

  return {
    po(fields) {
      const folder = val(fields, schema?.bySemantic.folder) || String(fields.Title ?? '') || '(new)';
      const line = val(fields, schema?.bySemantic.line);
      const customer = val(fields, schema?.bySemantic.customer);
      return `${folder}${line ? ` / line ${line}` : ''}${customer ? ` · ${customer}` : ''}`;
    },
    changes(before, after) {
      return Object.keys(after)
        .filter((k) => !k.startsWith('@') && k !== DELETE_KEY)
        .map((k) => `${label(k)}: ${text(k, before[k])} → ${text(k, after[k])}`)
        .join('; ');
    },
    columns(patch) {
      return Object.keys(patch)
        .filter((k) => !k.startsWith('@') && k !== DELETE_KEY)
        .map(label)
        .join(', ');
    },
  };
}

/** Same as upstream's DELETE_SP_ID (kept here to avoid an import cycle). */
const DELETE_KEY = '__spId';
