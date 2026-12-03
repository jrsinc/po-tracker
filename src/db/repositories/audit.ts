import type { SqlDriver } from '../SqlDriver';

export type AuditLevel = 'info' | 'warn' | 'error';

export interface AuditEvent {
  /** Epoch ms when it happened (on the device). */
  at: number;
  /** "Name <email>" of the signed-in user; null = not known yet (filled in at upload). */
  who: string | null;
  /** Short name of what happened, e.g. "Edited", "SharePoint refused the change". */
  action: string;
  /** Which PO line, e.g. "922 / line 2 · Rigen Pharma". */
  po: string | null;
  details: string | null;
  level: AuditLevel;
}

export interface QueuedAuditEvent extends AuditEvent {
  id: number;
}

/** Most events kept on a device (the oldest are dropped first). */
export const AUDIT_MAX_QUEUED = 20000;

/** Activity events recorded on this device (the activity log's local database). */
export class AuditRepo {
  /** Set by the app once the signed-in user is known. */
  actor: string | null = null;

  constructor(private readonly db: SqlDriver) {}

  async add(e: Omit<AuditEvent, 'who' | 'level' | 'po' | 'details'> & Partial<Pick<AuditEvent, 'who' | 'level' | 'po' | 'details'>>): Promise<void> {
    await this.db.run('INSERT INTO audit (at, who, action, po, details, level) VALUES (?, ?, ?, ?, ?, ?)', [
      e.at,
      e.who ?? this.actor,
      e.action,
      e.po ?? null,
      e.details ? e.details.slice(0, 4000) : null,
      e.level ?? 'info',
    ]);
  }

  async pending(limit: number): Promise<QueuedAuditEvent[]> {
    return this.db.all<QueuedAuditEvent>('SELECT * FROM audit ORDER BY id LIMIT ?', [limit]);
  }

  /** Events since `fromMs`, newest first. */
  async since(fromMs: number, limit = AUDIT_MAX_QUEUED): Promise<QueuedAuditEvent[]> {
    return this.db.all<QueuedAuditEvent>('SELECT * FROM audit WHERE at >= ? ORDER BY at DESC, id DESC LIMIT ?', [fromMs, limit]);
  }

  /** Deletes every event on this device. */
  async clear(): Promise<void> {
    await this.db.run('DELETE FROM audit', []);
  }

  async remove(ids: number[]): Promise<void> {
    for (const id of ids) await this.db.run('DELETE FROM audit WHERE id = ?', [id]);
  }

  async count(): Promise<number> {
    return (await this.db.get<{ n: number }>('SELECT COUNT(*) AS n FROM audit'))?.n ?? 0;
  }

  /** Keeps the newest events when the queue grows too long (list missing for a long time). */
  async trim(max = AUDIT_MAX_QUEUED): Promise<void> {
    await this.db.run('DELETE FROM audit WHERE id NOT IN (SELECT id FROM audit ORDER BY id DESC LIMIT ?)', [max]);
  }
}
