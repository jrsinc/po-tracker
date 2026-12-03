import { AuthRequiredError } from '../auth/types';
import type { LocalItem } from '../db/repositories/items';
import type { UploadEntry } from '../db/repositories/uploads';
import type { LocalStore } from '../db/store';
import { CHUNK_SIZE, SMALL_UPLOAD_LIMIT, type DriveClient } from '../graph/drive';
import { GraphError, isRetryableError } from '../graph/http';
import type { DriveItem } from '../graph/types';
import { computeBackoffMs } from '../utils/backoff';
import type { FileSource, PickedFile } from './types';
import { baseFolderPath, buildTargetName, isPoFolderName, joinPath, parseRangeStart, poFolderName, poFolderPath, type PoFolderLabel } from './paths';

export class FolderMissingError extends Error {
  constructor() {
    super('This PO has no Folder # yet. Enter a Folder # before adding documents.');
    this.name = 'FolderMissingError';
  }
}

export interface UploadEngineDeps {
  store: LocalStore;
  /** Resolves the document library client (may throw if the library does not exist). */
  drive: () => Promise<DriveClient>;
  files: FileSource;
  /** Folder inside the library that holds the per-PO folders ('' = root). */
  baseFolder: string;
  /** Reads the PO's FOLDER # value (via the schema; no hard-coded column names). */
  folderValue: (item: LocalItem) => Promise<string | null>;
  /** Customer and first line's product for a Folder # (new folders are named after them). */
  folderLabel?: (folderValue: string) => Promise<PoFolderLabel>;
  now?: () => number;
  random?: () => number;
  onProgress?: (uploadId: number, bytesSent: number, total: number) => void;
}

export interface UploadRunResult {
  uploaded: number;
  failed: number;
  blocked: number;
  interrupted: boolean;
}

class SessionExpiredError extends Error {}

function errorMessage(e: unknown): string {
  if (e instanceof GraphError) return `${e.status} ${e.code}: ${e.message}`;
  return e instanceof Error ? e.message : String(e);
}

/**
 * Upload queue for PO documents. Pure TypeScript: storage, network and files are injected.
 * - Files are copied into app storage first, so uploads survive restarts and work offline.
 * - <= 4 MB: single PUT. Larger: upload session in 320 KiB-multiple chunks, resumable.
 * - conflictBehavior=rename everywhere, so existing SharePoint files are never overwritten.
 */
export class UploadEngine {
  private running: Promise<UploadRunResult> | null = null;
  private ensuredFolders = new Set<string>();
  /** Folder # -> actual folder path in SharePoint (found or chosen this session). */
  private resolved = new Map<string, string>();
  /** Names of the folders in the base folder, read once per session when needed. */
  private baseListing: Promise<string[]> | null = null;
  private readonly now: () => number;

  constructor(private readonly deps: UploadEngineDeps) {
    this.now = deps.now ?? Date.now;
  }

  /**
   * The PO's folder name for new folders, "{Folder #} {Customer} {first line's Product}", or null if
   * its FOLDER # is empty. Works offline; also used as the key of the cached document list.
   */
  async folderFor(item: LocalItem): Promise<string | null> {
    const v = (await this.deps.folderValue(item))?.trim();
    return v ? this.folderForValue(v) : null;
  }

  /** Forgets which SharePoint folder each Folder # uses (after folders were renamed). */
  forgetResolved(): void {
    this.resolved.clear();
    this.baseListing = null;
  }

  /** The PO's Folder # value (trimmed), or null when empty. */
  async folderValueOf(item: LocalItem): Promise<string | null> {
    return (await this.deps.folderValue(item))?.trim() || null;
  }

  async folderForValue(folderValue: string): Promise<string> {
    const label = this.deps.folderLabel ? await this.deps.folderLabel(folderValue) : { folder: folderValue };
    return poFolderPath(this.deps.baseFolder, poFolderName(label));
  }

  /**
   * The folder to use in SharePoint for a Folder #. An existing folder for that Folder # is reused,
   * whatever the rest of its name ("922", or an older name after a customer or product change),
   * so documents never end up split over two folders. Otherwise the new name (see folderFor).
   */
  async resolveFolder(drive: DriveClient, folderValue: string): Promise<string> {
    const v = folderValue.trim();
    const hit = this.resolved.get(v);
    if (hit) return hit;
    const wanted = await this.folderForValue(v);
    const legacy = poFolderPath(this.deps.baseFolder, v);
    let found: string | null = null;
    if ((await drive.getByPath(wanted))?.folder) found = wanted;
    else if (legacy !== wanted && (await drive.getByPath(legacy))?.folder) found = legacy;
    else {
      const base = baseFolderPath(this.deps.baseFolder);
      this.baseListing ??= drive
        .listChildren(base)
        .then((c) => c.filter((x) => x.folder).map((x) => x.name))
        .catch((e: unknown) => {
          this.baseListing = null;
          if (e instanceof GraphError && e.status === 404) return [];
          throw e;
        });
      const name = (await this.baseListing).find((n) => isPoFolderName(n, v));
      if (name) found = joinPath(base, name);
    }
    const path = found ?? wanted;
    this.resolved.set(v, path);
    return path;
  }

  /**
   * Adds a picked file to the upload queue (status "pending"). Throws FolderMissingError if the
   * PO has no FOLDER # value, before copying anything.
   */
  async enqueue(itemLocalId: string, docType: string, file: PickedFile): Promise<number> {
    const { store, files } = this.deps;
    const item = await store.items.get(itemLocalId);
    if (!item) throw new Error('This PO no longer exists on this device.');
    if (!(await this.folderFor(item))) throw new FolderMissingError();

    const imported = await files.importFile(file);
    return store.uploads.add({
      itemLocalId,
      docType,
      originalName: file.name,
      targetName: buildTargetName(docType, file.name),
      localUri: imported.uri,
      size: imported.size,
      mimeType: file.mimeType || 'application/octet-stream',
      status: 'pending',
      now: this.now(),
    });
  }

  /** Processes the queue. Concurrent calls share one run. */
  process(): Promise<UploadRunResult> {
    if (!this.running) {
      this.running = this.run().finally(() => {
        this.running = null;
      });
    }
    return this.running;
  }

  get isRunning(): boolean {
    return this.running !== null;
  }

  async retry(uploadId: number): Promise<void> {
    await this.deps.store.uploads.retry(uploadId);
  }

  /** Removes a queued upload and its local copy. */
  async cancel(uploadId: number): Promise<void> {
    const u = await this.deps.store.uploads.get(uploadId);
    if (!u || u.status === 'uploading') return;
    await this.deps.store.uploads.remove(uploadId);
    await this.deps.files.remove(u.localUri).catch(() => undefined);
  }

  private async run(): Promise<UploadRunResult> {
    const { store } = this.deps;
    const result: UploadRunResult = { uploaded: 0, failed: 0, blocked: 0, interrupted: false };
    // An "uploading" row after a crash/kill resumes from its session.
    await store.uploads.resetInterrupted();

    for (const u of await store.uploads.active()) {
      if (u.status === 'failed') {
        result.failed++;
        continue;
      }
      if (u.status === 'pending' && u.nextAttemptAt > this.now()) continue;

      const item = await store.items.get(u.itemLocalId);
      const folder = item ? await this.folderFor(item) : null;
      if (!item || !folder) {
        await store.uploads.setStatus(
          u.id,
          'blocked',
          item ? new FolderMissingError().message : 'The PO for this document was deleted.',
        );
        result.blocked++;
        continue;
      }
      if (u.status === 'blocked') await store.uploads.setStatus(u.id, 'pending');

      try {
        await this.uploadOne(u, folder, (await this.deps.folderValue(item))!.trim());
        result.uploaded++;
      } catch (e) {
        if (isRetryableError(e) || e instanceof AuthRequiredError || e instanceof SessionExpiredError) {
          const retryAfter = e instanceof GraphError ? e.retryAfterMs : undefined;
          const wait = e instanceof SessionExpiredError ? 0 : computeBackoffMs(u.attempts, retryAfter, { random: this.deps.random });
          await store.uploads.markRetryLater(u.id, errorMessage(e), this.now() + wait);
          if (!(e instanceof SessionExpiredError)) {
            result.interrupted = true;
            return result;
          }
          continue;
        }
        await store.uploads.markFailed(u.id, errorMessage(e), 0);
        await store.audit.add({ at: this.now(), level: 'error', action: 'Document upload failed', po: `Folder ${(await this.deps.folderValue(item)) ?? '?'}`, details: `${u.originalName} (${u.docType}): ${errorMessage(e)}` });
        result.failed++;
      }
    }
    return result;
  }

  /** Creates the folder (and parents) if needed. */
  async ensureFolder(drive: DriveClient, folderPath: string): Promise<void> {
    if (this.ensuredFolders.has(folderPath)) return;
    const existing = await drive.getByPath(folderPath);
    if (!existing) {
      const parts = folderPath.split('/');
      for (let i = 0; i < parts.length; i++) {
        const parent = parts.slice(0, i).join('/');
        if (i < parts.length - 1 && (await drive.getByPath(joinPath(parent, parts[i]!)))) continue;
        await drive.createFolder(parent, parts[i]!);
      }
    } else if (!existing.folder) {
      throw new Error(`"${folderPath}" exists in the library but is a file, not a folder.`);
    }
    this.ensuredFolders.add(folderPath);
  }

  private async uploadOne(u: UploadEntry, folder: string, folderValue: string): Promise<void> {
    const { store, files } = this.deps;
    if (!(await files.exists(u.localUri))) {
      throw new Error('The local copy of this file is missing. Remove it and add the document again.');
    }
    const drive = await this.deps.drive();
    const target = await this.resolveFolder(drive, folderValue);
    await this.ensureFolder(drive, target);
    await store.uploads.setStatus(u.id, 'uploading');
    const path = joinPath(target, u.targetName);

    const item = u.size <= SMALL_UPLOAD_LIMIT ? await this.uploadSmall(drive, u, path) : await this.uploadChunked(drive, u, path);

    await store.uploads.markDone(u.id, item.id, item.name);
    await store.audit.add({ at: this.now(), action: 'Document uploaded', po: `Folder ${folderValue}`, details: `${item.name} → ${target}` });
    await store.docs.insert({
      folder,
      driveItemId: item.id,
      name: item.name,
      size: item.size ?? u.size,
      webUrl: item.webUrl ?? null,
      mimeType: item.file?.mimeType ?? u.mimeType,
      modifiedAt: item.lastModifiedDateTime ?? new Date(this.now()).toISOString(),
      modifiedBy: item.lastModifiedBy?.user?.displayName ?? null,
      localUri: null,
    });
    await files.remove(u.localUri).catch(() => undefined);
  }

  private async uploadSmall(drive: DriveClient, u: UploadEntry, path: string): Promise<DriveItem> {
    const content = await this.deps.files.readAll(u.localUri);
    const item = await drive.uploadSmall(path, content, u.mimeType);
    this.deps.onProgress?.(u.id, u.size, u.size);
    return item;
  }

  private async uploadChunked(drive: DriveClient, u: UploadEntry, path: string): Promise<DriveItem> {
    const { store, files } = this.deps;
    let url = u.sessionUrl;
    let offset = 0;

    // Resume an existing session if it is still valid.
    if (url && (!u.sessionExpires || Date.parse(u.sessionExpires) > this.now() + 60_000)) {
      try {
        const status = await drive.getUploadSession(url);
        offset = parseRangeStart(status.nextExpectedRanges?.[0]) ?? 0;
      } catch (e) {
        if (!(e instanceof GraphError) || e.isRetryable) throw e;
        url = null; // expired or unknown session: start over
      }
    } else {
      url = null;
    }

    if (!url) {
      const session = await drive.createUploadSession(path);
      url = session.uploadUrl;
      offset = 0;
      await store.uploads.setSession(u.id, url, session.expirationDateTime ?? null);
    }
    await store.uploads.setProgress(u.id, offset);
    this.deps.onProgress?.(u.id, offset, u.size);

    for (;;) {
      const length = Math.min(CHUNK_SIZE, u.size - offset);
      const chunk = await files.read(u.localUri, offset, length);
      let res;
      try {
        res = await drive.uploadChunk(url, chunk, offset, u.size);
      } catch (e) {
        if (e instanceof GraphError && (e.status === 404 || e.status === 410)) {
          await store.uploads.setSession(u.id, null, null);
          throw new SessionExpiredError('Upload session expired; restarting the upload.');
        }
        throw e;
      }
      if (res.done) return res.item;
      offset = parseRangeStart(res.nextExpectedRanges[0]) ?? offset + length;
      await store.uploads.setProgress(u.id, offset);
      this.deps.onProgress?.(u.id, offset, u.size);
    }
  }
}
