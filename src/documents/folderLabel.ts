import type { LocalItem } from '../db/repositories/items';
import type { FieldDef, Schema } from '../schema/columnMapper';
import { fieldKey } from '../schema/values';
import type { PoFolderLabel } from './paths';

function text(it: LocalItem, def: FieldDef | undefined): string {
  const v = def ? it.fields[fieldKey(def)] : null;
  if (v === null || v === undefined) return '';
  return String(Array.isArray(v) ? v.join(', ') : v).trim();
}

/**
 * Customer and product for a Folder #'s document folder name: from its first line (lowest
 * Line #; lines without a number last). If the first line has no customer, the next line's is used.
 * multi is set when the Folder # has more than one line.
 */
export function poFolderLabel(items: LocalItem[], schema: Schema | null, folderValue: string): PoFolderLabel {
  const defs = schema?.bySemantic;
  if (!defs?.folder) return { folder: folderValue };
  const lineNo = (it: LocalItem) => {
    const s = text(it, defs.line);
    const n = Number(s);
    return s !== '' && Number.isFinite(n) ? n : Number.MAX_SAFE_INTEGER;
  };
  const lines = items.filter((it) => text(it, defs.folder) === folderValue).sort((a, b) => lineNo(a) - lineNo(b));
  const first = lines[0];
  if (!first) return { folder: folderValue };
  return {
    folder: folderValue,
    customer: text(first, defs.customer) || lines.map((l) => text(l, defs.customer)).find(Boolean) || null,
    product: text(first, defs.product) || null,
    multi: lines.length > 1,
  };
}
