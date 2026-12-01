/**
 * Renaming existing PO document folders to "{Folder #} {Customer} {first line's Product}".
 * planFolderRenames is read-only; applyFolderRename renames one folder (never moves or deletes).
 */
import type { DriveClient } from '../graph/drive';
import { GraphError } from '../graph/http';
import { baseFolderPath, isPoFolderName, joinPath, poFolderName, type PoFolderLabel } from './paths';

export type RenameStatus =
  /** Will be renamed. */
  | 'rename'
  /** Already has the new name. */
  | 'ok'
  /** No folder yet (it gets the new name on the first upload). */
  | 'missing'
  /** Two or more folders for this Folder #: left alone, sort out by hand. */
  | 'duplicate'
  /** Another folder already has the new name. */
  | 'taken'
  | 'done'
  | 'failed';

export interface RenameRow {
  folder: string;
  /** Current folder name(s) in SharePoint. */
  current: string[];
  target: string;
  status: RenameStatus;
  note?: string;
}

export interface RenamePlan {
  base: string;
  rows: RenameRow[];
  /** Folders in the library that belong to no Folder # in the list (left alone). */
  unmatched: string[];
}

/** Longest-first so "9221" is not taken as a folder of "922". */
function ownerOf(name: string, folders: string[]): string | undefined {
  return folders.find((f) => isPoFolderName(name, f));
}

export async function planFolderRenames(drive: DriveClient, baseFolder: string, labels: PoFolderLabel[]): Promise<RenamePlan> {
  const base = baseFolderPath(baseFolder);
  let existing: string[] = [];
  let allNames: string[] = [];
  try {
    const children = await drive.listChildren(base);
    existing = children.filter((c) => c.folder).map((c) => c.name);
    allNames = children.map((c) => c.name);
  } catch (e) {
    if (!(e instanceof GraphError && e.status === 404)) throw e;
  }
  const values = [...new Set(labels.map((l) => l.folder.trim()).filter(Boolean))].sort((a, b) => b.length - a.length);
  const byFolder = new Map<string, string[]>();
  const unmatched: string[] = [];
  for (const name of existing) {
    const owner = ownerOf(name, values);
    if (!owner) unmatched.push(name);
    else byFolder.set(owner, [...(byFolder.get(owner) ?? []), name]);
  }
  // Files and folders: a new name may not clash with either.
  const taken = new Set(allNames.map((n) => n.toLowerCase()));
  const rows: RenameRow[] = labels
    .filter((l, i, all) => l.folder.trim() && all.findIndex((x) => x.folder.trim() === l.folder.trim()) === i)
    .map((l) => {
      const folder = l.folder.trim();
      const target = poFolderName(l);
      const current = byFolder.get(folder) ?? [];
      if (!current.length) return { folder, current, target, status: 'missing' as const };
      if (current.length > 1) return { folder, current, target, status: 'duplicate' as const, note: 'More than one folder for this Folder #' };
      if (current[0] === target) return { folder, current, target, status: 'ok' as const };
      // A different-case-only change is allowed; otherwise the name must be free.
      if (current[0]!.toLowerCase() !== target.toLowerCase() && taken.has(target.toLowerCase())) {
        return { folder, current, target, status: 'taken' as const, note: 'A folder with the new name already exists' };
      }
      return { folder, current, target, status: 'rename' as const };
    })
    .sort((a, b) => a.folder.localeCompare(b.folder, undefined, { numeric: true }));
  return { base, rows, unmatched: unmatched.sort() };
}

/** Renames one planned folder; returns the row with its result. */
export async function applyFolderRename(drive: DriveClient, base: string, row: RenameRow): Promise<RenameRow> {
  if (row.status !== 'rename') return row;
  try {
    await drive.rename(joinPath(base, row.current[0]!), row.target);
    return { ...row, status: 'done', note: undefined };
  } catch (e) {
    const msg = e instanceof GraphError ? (e.status === 409 ? 'The new name was taken meanwhile' : `${e.status} ${e.message}`) : e instanceof Error ? e.message : String(e);
    return { ...row, status: 'failed', note: msg };
  }
}

/** CSV of the plan, for review before renaming. */
export function renamePlanCsv(plan: RenamePlan): string {
  const esc = (v: string) => (/[",\n\r]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
  const lines = ['Folder #,Current name,New name,Status,Note'];
  for (const r of plan.rows) lines.push([r.folder, r.current.join(' | '), r.target, r.status, r.note ?? ''].map(esc).join(','));
  for (const n of plan.unmatched) lines.push(['', n, '', 'not a PO folder (left alone)', ''].map(esc).join(','));
  return lines.join('\r\n');
}
