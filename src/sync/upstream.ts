import { AuthRequiredError } from '../auth/types';
import type { OutboxEntry } from '../db/repositories/outbox';
import { normalizeEtag, sameEtag } from '../graph/etag';
import { GraphError, isRetryableError } from '../graph/http';
import type { FieldValues } from '../graph/types';
import { computeBackoffMs } from '../utils/backoff';
import type { SyncContext } from './context';
import { same } from './conflicts';
import { remapTempId } from './tempIds';
import { cleanFields, isTempId, type UpResult } from './types';

/** Key in a delete entry's payload holding the SharePoint id (the local row is already gone). */
export const DELETE_SP_ID = '__spId';

function isVersionMismatch(e: unknown): boolean {
  return e instanceof GraphError && (e.status === 412 || (e.status === 409 && e.code === 'resourceModified'));
}

/**
 * The item's version changed since we read it. If none of the fields this change touches were
 * changed on the server (a flow, another column, or our own earlier save bumped the version),
 * returns the server's current eTag so the change can simply be re-sent. Otherwise null (a real
 * conflict for the user).
 */
async function rebaseIfSafe(ctx: SyncContext, entry: OutboxEntry, spId: string): Promise<string | null> {
  if (entry.op !== 'update' || !entry.base) return null;
  let gi;
  try {
    gi = await ctx.list.getItem(spId);
  } catch {
    return null;
  }
  const server = gi.fields ?? {};
  const untouched = Object.entries(entry.payload).every(([k, mine]) => same(server[k], entry.base![k]) || same(server[k], mine));
  if (!untouched) return null;
  return normalizeEtag(gi.eTag) ?? normalizeEtag(gi.fields?.['@odata.etag']);
}

/**
 * Fields saved into this entry while it was being sent (the user edited the same line again
 * during the upload): what is in the entry now but was not part of the request.
 */
function editedSince(sent: FieldValues, current: FieldValues): FieldValues {
  const out: FieldValues = {};
  for (const [k, v] of Object.entries(current)) if (!(k in sent) || !same(sent[k], v)) out[k] = v;
  return out;
}

function errorMessage(e: unknown): string {
  if (e instanceof GraphError) return `${e.status} ${e.code}: ${e.message}`;
  return e instanceof Error ? e.message : String(e);
}

/** Activity log entry for a change that did not go through. */
async function auditProblem(ctx: SyncContext, entry: OutboxEntry, level: 'warn' | 'error', action: string, error: string): Promise<void> {
  const item = await ctx.store.items.get(entry.itemLocalId);
  const change = entry.op === 'update' ? ctx.describe.changes(entry.base ?? {}, entry.payload) : entry.op === 'create' ? 'New PO' : 'Delete';
  await ctx.store.audit.add({
    at: ctx.now(),
    level,
    action,
    po: item ? ctx.describe.po(item.fields) : entry.op === 'delete' ? `SharePoint id ${String(entry.payload[DELETE_SP_ID] ?? '')}` : null,
    details: [error, change].filter(Boolean).join(' · '),
  });
}

/** Fetches the server version and records a conflict for the user to resolve. */
async function recordConflict(ctx: SyncContext, entry: OutboxEntry, spId: string, reason: string): Promise<void> {
  const { store, list } = ctx;
  let serverFields: FieldValues | null = null;
  let serverEtag: string | null = null;
  let serverDeleted = false;
  try {
    const gi = await list.getItem(spId);
    serverFields = cleanFields(gi.fields);
    serverEtag = normalizeEtag(gi.eTag) ?? normalizeEtag(gi.fields?.['@odata.etag']);
  } catch (e) {
    if (e instanceof GraphError && e.status === 404) serverDeleted = true;
    else throw e;
  }
  await store.transaction(async () => {
    await store.outbox.saveConflict({ outboxId: entry.id, serverFields, serverEtag, serverDeleted, fetchedAt: ctx.now() });
    await store.outbox.markConflict(entry.id, reason);
  });
}

/**
 * Sends queued record changes to SharePoint in queue order.
 * - Entries for an item wait behind that item's earlier unresolved entries (order per item).
 * - HTTP 412 / 409 resourceModified (eTag mismatch) or 404 on update/delete -> conflict, resolved by the user.
 * - Network / 429 / 5xx -> retry later with backoff; processing stops (likely offline).
 * - Other 4xx (e.g. validation) -> failed, needs a manual retry.
 */
export async function syncUp(ctx: SyncContext): Promise<UpResult> {
  const { store, list } = ctx;
  const result: UpResult = { sent: 0, conflicts: 0, failed: 0, interrupted: false };
  const ids = (await store.outbox.all()).map((e) => e.id);
  const blocked = new Set<string>();

  for (const id of ids) {
    // Re-read: earlier steps may have remapped the item id or rebased the eTag.
    let entry = await store.outbox.get(id);
    if (!entry) continue;
    const itemLocalId = entry.itemLocalId;
    if (blocked.has(itemLocalId)) continue;
    // Older versions marked eTag mismatches as "failed"; give those another go.
    if (entry.status === 'failed' && /^(409 resourceModified|412 )/.test(entry.lastError ?? '')) {
      await store.outbox.retry(entry.id);
      entry = (await store.outbox.get(id))!;
    }
    if (entry.status === 'conflict' || entry.status === 'failed') {
      blocked.add(itemLocalId);
      if (entry.status === 'conflict') result.conflicts++;
      else result.failed++;
      continue;
    }
    if (entry.nextAttemptAt > ctx.now()) {
      blocked.add(itemLocalId);
      continue;
    }

    try {
      if (entry.op === 'create') {
        const sentPayload = entry.payload;
        const created = await list.createItem(sentPayload);
        const fields = cleanFields(created.fields);
        await store.transaction(async () => {
          const local = await store.items.get(itemLocalId);
          // Edits saved into this create while it was being sent go out as an update next.
          const late = editedSince(sentPayload, (await store.outbox.get(entry.id))?.payload ?? sentPayload);
          await remapTempId(store, itemLocalId, created.id);
          await store.outbox.remove(entry.id);
          if (Object.keys(late).length) {
            const base: FieldValues = {};
            for (const k of Object.keys(late)) base[k] = fields[k] ?? null;
            await store.outbox.add({ itemLocalId: created.id, op: 'update', payload: late, baseEtag: normalizeEtag(created.eTag), base, now: ctx.now() });
          }
          await store.audit.add({ at: ctx.now(), action: 'New PO saved to SharePoint', po: ctx.describe.po({ ...fields, ...(local?.fields ?? {}) }), details: `SharePoint id ${created.id}` });
          const remaining = await store.outbox.forItem(created.id);
          await store.items.upsert(
            {
              localId: created.id,
              spId: created.id,
              // Keep local values for fields edited after the create was queued.
              fields: remaining.length ? { ...fields, ...(local?.fields ?? {}) } : { ...(local?.fields ?? {}), ...fields },
              etag: normalizeEtag(created.eTag),
              modifiedAt: created.lastModifiedDateTime ?? null,
              modifiedBy: created.lastModifiedBy?.user?.displayName ?? null,
              createdAt: created.createdDateTime ?? null,
              dirty: remaining.length > 0,
            },
            ctx.indexer({ ...fields, ...(local?.fields ?? {}) }),
          );
          // Later updates were queued without an eTag; base them on the new item.
          for (const r of remaining) {
            if (r.op !== 'create' && r.baseEtag === null) await store.outbox.retry(r.id, normalizeEtag(created.eTag));
          }
        });
        result.sent++;
      } else if (entry.op === 'update') {
        const item = await store.items.get(itemLocalId);
        if (!item?.spId || isTempId(itemLocalId)) {
          blocked.add(itemLocalId);
          continue;
        }
        const sentPayload = entry.payload;
        let res: FieldValues;
        let rebasedNote = '';
        try {
          res = await list.updateFields(item.spId, sentPayload, normalizeEtag(entry.baseEtag));
        } catch (e) {
          const rebased = isVersionMismatch(e) ? await rebaseIfSafe(ctx, entry, item.spId) : null;
          if (!rebased) throw e;
          // Only the version moved on; nobody changed these fields. Send again on the new version.
          res = await list.updateFields(item.spId, sentPayload, rebased);
          rebasedNote = ' (the line had changed in SharePoint, but not these columns)';
        }
        const newEtag = normalizeEtag(res?.['@odata.etag']);
        await store.transaction(async () => {
          // Re-read: the user may have saved this line again while the request was on its way.
          const now = (await store.items.get(itemLocalId)) ?? item;
          const queued = await store.outbox.get(entry.id);
          const late = editedSince(sentPayload, queued?.payload ?? sentPayload);
          if (Object.keys(late).length) {
            // Keep only the late edits, based on the version just written; sent on the next run.
            const base: FieldValues = {};
            for (const k of Object.keys(late)) base[k] = queued?.base?.[k] ?? null;
            await store.outbox.setPayload(entry.id, late, base);
            await store.outbox.retry(entry.id, newEtag);
          } else {
            await store.outbox.remove(entry.id);
          }
          const remaining = await store.outbox.forItem(itemLocalId);
          const fields = { ...now.fields, ...cleanFields(res) };
          await store.items.upsert(
            {
              ...now,
              fields: remaining.length ? now.fields : fields,
              etag: newEtag ?? now.etag,
              modifiedAt: typeof res?.Modified === 'string' ? (res.Modified as string) : new Date(ctx.now()).toISOString(),
              dirty: remaining.length > 0,
            },
            ctx.indexer(remaining.length ? now.fields : fields),
          );
          await store.audit.add({ at: ctx.now(), action: 'Saved to SharePoint', po: ctx.describe.po(fields), details: `${ctx.describe.columns(sentPayload)}${rebasedNote}` });
          // Chain later queued edits onto the version we just wrote.
          for (const r of remaining) {
            if (r.id !== entry.id && r.status === 'pending' && sameEtag(r.baseEtag, entry.baseEtag)) await store.outbox.retry(r.id, newEtag);
          }
        });
        result.sent++;
      } else {
        const spId = String(entry.payload[DELETE_SP_ID] ?? '');
        if (!spId) {
          await store.outbox.remove(entry.id);
          continue;
        }
        try {
          await list.deleteItem(spId, normalizeEtag(entry.baseEtag));
        } catch (e) {
          if (!(e instanceof GraphError && e.status === 404)) throw e; // already gone: fine
        }
        await store.transaction(async () => {
          await store.outbox.removeForItem(itemLocalId);
          await store.items.delete(itemLocalId);
          await store.audit.add({ at: ctx.now(), action: 'Delete saved to SharePoint', po: `SharePoint id ${spId}` });
        });
        result.sent++;
      }
    } catch (e) {
      // 412, or 409 resourceModified (what SharePoint returns for list items): changed by someone else.
      const modified = isVersionMismatch(e);
      if (e instanceof GraphError && (modified || (e.status === 404 && entry.op === 'update'))) {
        const spId = entry.op === 'delete' ? String(entry.payload[DELETE_SP_ID]) : (await store.items.get(itemLocalId))?.spId;
        if (spId) {
          await recordConflict(
            ctx,
            entry,
            spId,
            modified ? 'Changed in SharePoint by someone else.' : 'Deleted in SharePoint.',
          );
          await auditProblem(ctx, entry, 'warn', modified ? 'Conflict: changed in SharePoint by someone else' : 'Conflict: deleted in SharePoint', '');
          result.conflicts++;
          blocked.add(itemLocalId);
          continue;
        }
      }
      if (isRetryableError(e) || e instanceof AuthRequiredError) {
        const retryAfter = e instanceof GraphError ? e.retryAfterMs : undefined;
        await store.outbox.markRetryLater(
          entry.id,
          errorMessage(e),
          ctx.now() + computeBackoffMs(entry.attempts, retryAfter, { random: ctx.random }),
        );
        result.interrupted = true;
        return result;
      }
      await store.outbox.markFailed(entry.id, errorMessage(e), 0);
      await auditProblem(ctx, entry, 'error', 'SharePoint refused the change', errorMessage(e));
      result.failed++;
      blocked.add(itemLocalId);
    }
  }
  return result;
}
