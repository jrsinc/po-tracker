import { buildXlsx, type Cell } from '../reports/xlsx';
import type { QueuedAuditEvent } from '../db/repositories/audit';
import type { ActivityRow } from './activityList';

/** An event from this device's local database, in the activity log's row shape. */
export function localActivityRow(e: QueuedAuditEvent, device: string, fallbackWho: string | null): ActivityRow {
  return {
    id: String(e.id),
    at: new Date(e.at).toISOString(),
    person: e.who ?? fallbackWho ?? 'Unknown',
    action: e.action,
    po: e.po ?? '',
    details: e.details ?? '',
    device,
    level: e.level === 'error' || e.level === 'warn' ? e.level : 'info',
  };
}

export interface ActivityFilter {
  /** Exact person label, or '' for everyone. */
  person: string;
  /** Matches action, PO, details, device (case-insensitive, all words). */
  search: string;
  problemsOnly: boolean;
}

export function filterActivity(rows: ActivityRow[], f: ActivityFilter): ActivityRow[] {
  const words = f.search.toLowerCase().split(/\s+/).filter(Boolean);
  return rows.filter((r) => {
    if (f.person && r.person !== f.person) return false;
    if (f.problemsOnly && r.level === 'info') return false;
    if (!words.length) return true;
    const text = `${r.action} ${r.po} ${r.details} ${r.device} ${r.person}`.toLowerCase();
    return words.every((w) => text.includes(w));
  });
}

/** People in the rows, most active first. */
export function activityPeople(rows: ActivityRow[]): { person: string; count: number; problems: number }[] {
  const map = new Map<string, { person: string; count: number; problems: number }>();
  for (const r of rows) {
    const p = map.get(r.person) ?? { person: r.person, count: 0, problems: 0 };
    p.count++;
    if (r.level !== 'info') p.problems++;
    map.set(r.person, p);
  }
  return [...map.values()].sort((a, b) => b.count - a.count);
}

export function formatWhen(iso: string, timeZone?: string): string {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleString(undefined, { day: 'numeric', month: 'short', year: 'numeric', hour: 'numeric', minute: '2-digit', second: '2-digit', timeZone });
}

export function activityXlsx(rows: ActivityRow[], subtitle: string, timeZone?: string): Uint8Array {
  const cells = (r: ActivityRow): Cell[] => [
    { v: formatWhen(r.at, timeZone) },
    { v: r.person },
    { v: r.action, s: r.level === 'info' ? undefined : 'status-cancelled' },
    { v: r.po },
    { v: r.details, s: 'wrap' },
    { v: r.device },
    { v: r.level },
  ];
  return buildXlsx([
    {
      name: 'Activity',
      title: 'PO Tracker activity log',
      subtitle,
      columns: [
        { header: 'When', width: 24 },
        { header: 'Person', width: 30 },
        { header: 'Action', width: 30 },
        { header: 'PO', width: 30 },
        { header: 'Details', width: 70, wrap: true },
        { header: 'Device', width: 28 },
        { header: 'Level', width: 8 },
      ],
      rows: rows.map(cells),
    },
  ]);
}
