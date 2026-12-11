import { auditDescriber } from '../audit/describe';
import { SYNC_KEYS, type LocalStore } from '../db/store';
import { normalizeEtag } from '../graph/etag';
import { GraphError } from '../graph/http';
import type { ListClient } from '../graph/lists';
import type { FieldValues } from '../graph/types';
import { buildSchema, duplicateColumnNames, type Schema } from '../schema/columnMapper';
import { buildIndexer } from '../schema/search';
import type { SyncContext } from './context';
import { resolveConflict, getConflictView, type Resolution } from './conflicts';
import { syncDown } from './downstream';
import { createLocalItem, deleteLocalItem, updateLocalItem } from './mutations';
import { cleanFields, type DownResult, type UpResult } from './types';
import { syncUp } from './upstream';

export interface SyncEngineDeps {
  store: LocalStore;
  list: ListClient;
  now?: () => number;
  random?: () => number;
  /** How often to re-read the list's columns (default 1 min: in practice every sync). */
  schemaMaxAgeMs?: number;
  /** How often to re-read the site users (default 12 h). */
  peopleMaxAgeMs?: number;
  /** Site time zone, for dates in the activity log (default Pacific). */
  timeZone?: string;
  /** Called before each sync (e.g. to resolve site/list IDs once online). */
  prepare?: () => Promise<void>;
}

export interface SyncReport {
  up: UpResult;
  down: DownResult | null;
  startedAt: number;
  finishedAt: number;
}

/**
 * Record sync facade: schema cache, local edits, and the up/down sync cycle.
 * Pure TypeScript (no UI or Expo imports); a single sync runs at a time.
 */
export class SyncEngine {
  private schema: Schema | null = null;
  /** Person names by lookup id, for the activity log. */
  private names: Record<string, string> = {};
  private running: Promise<SyncReport> | null = null;
  private readonly now: () => number;

  constructor(private readonly deps: SyncEngineDeps) {
    this.now = deps.now ?? Date.now;
  }

  get store(): LocalStore {
    return this.deps.store;
  }

  /** Forgets the in-memory schema (after sign-out). */
  resetCache(): void {
    this.schema = null;
  }

  /** Filled-line counts for same-named columns, so the one holding data gets the plain name. */
  private async twinCounts(columns: Parameters<typeof buildSchema>[0]): Promise<Record<string, number>> {
    const names = duplicateColumnNames(columns);
    return names.length ? this.deps.store.items.filledCounts(names) : {};
  }

  /** Schema from the local cache (works offline). */
  async getSchema(): Promise<Schema | null> {
    if (!this.schema) {
      const cols = await this.deps.store.columns.all();
      this.schema = cols.length ? buildSchema(cols, undefined, await this.twinCounts(cols)) : null;
      this.names = await this.deps.store.people.nameMap();
    }
    return this.schema;
  }

  context(): SyncContext {
    return {
      store: this.deps.store,
      list: this.deps.list,
      now: this.now,
      random: this.deps.random,
      indexer: buildIndexer(this.schema),
      describe: auditDescriber(this.schema, { timeZone: this.deps.timeZone ?? 'America/Los_Angeles', people: this.names }),
    };
  }

  /**
   * Re-reads the columns (one small request, so on every sync) and the site users (every 12 h).
   * Columns added in SharePoint appear at once. Their values for existing lines are then
   * downloaded with a full reload, because a new calculated or default-valued column does not
   * change the lines' versions and so never shows up in the change feed.
   */
  async refreshSchema(force = false): Promise<Schema> {
    const { store, list } = this.deps;
    const last = Number((await store.syncState.get(SYNC_KEYS.lastSchemaSync)) ?? 0);
    const maxAge = this.deps.schemaMaxAgeMs ?? 60_000;
    const current = await this.getSchema();
    if (!force && current && this.now() - last < maxAge) return current;

    const columns = await list.getColumns();
    await store.columns.replaceAll(columns);
    const peopleLast = Number((await store.syncState.get(SYNC_KEYS.lastPeopleSync)) ?? 0);
    if (force || !current || this.now() - peopleLast >= (this.deps.peopleMaxAgeMs ?? 12 * 3600_000)) {
      try {
        await store.people.replaceAll(await list.getSiteUsers());
        this.names = await store.people.nameMap();
        await store.syncState.set(SYNC_KEYS.lastPeopleSync, String(this.now()));
      } catch (e) {
        // Person names are a convenience; keep going if the user list is not readable.
        if (!(e instanceof GraphError)) throw e;
        await store.log.add('warn', `Could not load site users: ${e.message}`, this.now());
      }
    }
    const beforeNames = current?.fields.map((f) => f.name) ?? [];
    this.schema = buildSchema(columns, undefined, await this.twinCounts(columns));
    await store.syncState.set(SYNC_KEYS.lastSchemaSync, String(this.now()));

    const added = current ? this.schema.fields.filter((f) => !beforeNames.includes(f.name)) : [];
    if (added.length) {
      await store.syncState.set(SYNC_KEYS.deltaLink, null); // next download is a full reload
      const pending = await this.pendingNewColumns();
      const names = [...pending, ...added.map((f) => f.name).filter((n) => !pending.includes(n))];
      await store.syncState.set(SYNC_KEYS.newColumns, JSON.stringify(names));
      await store.log.add('info', `New SharePoint column${added.length === 1 ? '' : 's'}: ${added.map((f) => f.label).join(', ')}`, this.now());
    }
    if (JSON.stringify(beforeNames) !== JSON.stringify(this.schema.fields.map((f) => f.name))) await this.reindex();
    return this.schema;
  }

  /** Columns added in SharePoint since the list screen last took them (internal names). */
  async pendingNewColumns(): Promise<string[]> {
    try {
      const v = JSON.parse((await this.deps.store.syncState.get(SYNC_KEYS.newColumns)) ?? '[]') as unknown;
      return Array.isArray(v) ? v.filter((x): x is string => typeof x === 'string') : [];
    } catch {
      return [];
    }
  }

  async clearNewColumns(): Promise<void> {
    await this.deps.store.syncState.set(SYNC_KEYS.newColumns, null);
  }

  /** Recomputes search text for all items (after a schema change). */
  async reindex(): Promise<void> {
    const ctx = this.context();
    const items = await ctx.store.items.all();
    await ctx.store.transaction(async () => {
      for (const it of items) await ctx.store.items.upsert(it, ctx.indexer(it.fields));
    });
  }

  /** Push queued changes, then pull server changes. Concurrent calls share one run. */
  sync(): Promise<SyncReport> {
    if (!this.running) {
      this.running = this.runSync().finally(() => {
        this.running = null;
      });
    }
    return this.running;
  }

  get isSyncing(): boolean {
    return this.running !== null;
  }

  private async runSync(): Promise<SyncReport> {
    const startedAt = this.now();
    const { store } = this.deps;
    try {
      await this.deps.prepare?.();
      await this.refreshSchema();
      const up = await syncUp(this.context());
      const down = up.interrupted ? null : await syncDown(this.context());
      await store.syncState.set(SYNC_KEYS.lastSync, new Date(this.now()).toISOString());
      await store.syncState.set(SYNC_KEYS.lastError, null);
      return { up, down, startedAt, finishedAt: this.now() };
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      // Once per new problem, not on every retry.
      if ((await store.syncState.get(SYNC_KEYS.lastError)) !== msg) {
        await store.audit.add({ at: this.now(), level: 'error', action: 'Sync failed', details: msg });
      }
      await store.syncState.set(SYNC_KEYS.lastError, msg);
      await store.log.add('error', `Sync failed: ${msg}`, this.now());
      throw e;
    }
  }

  // ----- local edits -----

  async createItem(fields: FieldValues): Promise<string> {
    await this.getSchema();
    return createLocalItem(this.context(), fields);
  }

  async updateItem(localId: string, patch: FieldValues): Promise<void> {
    await this.getSchema();
    return updateLocalItem(this.context(), localId, patch);
  }

  async deleteItem(localId: string): Promise<number[]> {
    await this.getSchema();
    return deleteLocalItem(this.context(), localId);
  }

  /**
   * Drops a queued change (e.g. one SharePoint keeps rejecting) and restores the server
   * version of the PO. If the server cannot be reached, the next sync does a full reload.
   */
  async discardChange(outboxId: number): Promise<void> {
    const { store, list } = this.deps;
    const entry = await store.outbox.get(outboxId);
    if (!entry) return;
    await this.getSchema();
    const ctx = this.context();
    const item = await store.items.get(entry.itemLocalId);
    await store.audit.add({
      at: this.now(),
      level: 'warn',
      action: 'Change discarded',
      po: item ? ctx.describe.po(item.fields) : null,
      details: [entry.lastError, entry.op === 'update' ? ctx.describe.changes(entry.base ?? {}, entry.payload) : entry.op].filter(Boolean).join(' · '),
    });
    if (entry.op === 'create') {
      await deleteLocalItem(ctx, entry.itemLocalId);
      return;
    }
    await store.outbox.remove(outboxId);
    const remaining = await store.outbox.forItem(entry.itemLocalId);
    const spId = entry.op === 'delete' ? String(entry.payload.__spId ?? '') : (await store.items.get(entry.itemLocalId))?.spId;
    if (!spId) return;
    try {
      await this.deps.prepare?.();
      const gi = await list.getItem(spId);
      const fields = cleanFields(gi.fields);
      const existing = await store.items.get(entry.itemLocalId);
      await store.items.upsert(
        {
          localId: existing?.localId ?? spId,
          spId,
          fields: remaining.length && existing ? existing.fields : fields,
          etag: normalizeEtag(gi.eTag) ?? normalizeEtag(gi.fields?.['@odata.etag']),
          modifiedAt: gi.lastModifiedDateTime ?? null,
          modifiedBy: gi.lastModifiedBy?.user?.displayName ?? null,
          createdAt: gi.createdDateTime ?? null,
          dirty: remaining.length > 0,
        },
        ctx.indexer(fields),
      );
    } catch {
      if (!remaining.length) await store.items.setDirty(entry.itemLocalId, false);
      await store.syncState.set(SYNC_KEYS.deltaLink, null);
    }
  }

  getConflict(outboxId: number) {
    return getConflictView(this.context(), outboxId);
  }

  async resolveConflict(outboxId: number, resolution: Resolution): Promise<void> {
    const schema = await this.getSchema();
    const writable = (schema?.fields ?? [])
      .filter((f) => !f.readOnly)
      .map((f) => (f.kind === 'person' ? `${f.name}LookupId` : f.name));
    const ctx = this.context();
    const view = await getConflictView(ctx, outboxId);
    await resolveConflict(ctx, outboxId, resolution, writable);
    if (view) {
      const how = resolution.mode === 'server' ? 'kept the SharePoint version' : resolution.mode === 'mine' ? 'kept my change' : 'merged';
      await this.deps.store.audit.add({
        at: this.now(),
        action: `Conflict resolved: ${how}`,
        po: view.item ? ctx.describe.po(view.item.fields) : null,
        details: view.entry.op === 'update' ? ctx.describe.changes(view.entry.base ?? {}, view.entry.payload) : view.entry.op,
      });
    }
  }
}
