import { useCallback, useEffect, useMemo, useState } from 'react';
import { ActivityServerUnavailableError } from '../audit/activityServer';
import { useAsync, useDataVersion, useSchema, useServices } from '../hooks/services';
import { BUILTIN_OVERRIDES_KEY, builtInReports, REPORTS_KEY, SHARED_CACHE_KEY, type Report } from './reports';
import type { SharedReport, ShareWith } from './sharedReports';

const NONE: Report[] = [];

/** State of the shared reports: loaded, no shared database here, or could not load (showing the last copy). */
export type SharedStatus = 'loading' | 'ok' | 'unavailable' | 'error';

/** Applies this device's changes to the built-in reports. */
export function applyOverrides(builtIns: Report[], overrides: Record<string, Report>): Report[] {
  return builtIns.map((b) => (overrides[b.id] ? { ...overrides[b.id]!, id: b.id, builtIn: true, edited: true } : b));
}

/** My own shared reports from another device that this device does not have yet. */
export function missingOwnReports(custom: Report[], server: SharedReport[]): Report[] {
  const have = new Set(custom.map((r) => r.id));
  return server.filter((s) => s.mine && !have.has(s.report.id)).map((s) => ({ ...s.report, shareWith: s.shareWith }));
}

/**
 * All reports: built-in (with this device's changes), my reports (saved on this device, some shared),
 * and reports others shared with me (from the shared database, kept for offline use).
 */
export function useReports() {
  const services = useServices();
  const version = useDataVersion();
  const schemaState = useSchema();
  const schema = schemaState.data?.schema ?? null;
  const settings = services.store.settings;
  const custom = useAsync(async () => (await settings.getJson<Report[]>(REPORTS_KEY)) ?? [], [services, version]);
  const overrides = useAsync(async () => (await settings.getJson<Record<string, Report>>(BUILTIN_OVERRIDES_KEY)) ?? {}, [services, version]);
  const cached = useAsync(async () => (await settings.getJson<Report[]>(SHARED_CACHE_KEY)) ?? [], [services]);
  const [shared, setShared] = useState<Report[] | null>(null);
  const [sharedStatus, setSharedStatus] = useState<SharedStatus>('loading');
  const [sharedError, setSharedError] = useState<string | null>(null);
  const [refresh, setRefresh] = useState(0);

  const reloadCustom = custom.reload;
  const saveCustom = useCallback(
    async (list: Report[]) => {
      await settings.setJson(REPORTS_KEY, list);
      reloadCustom();
    },
    [settings, reloadCustom],
  );

  // Load reports shared with me (and my own shared ones, for a new device).
  useEffect(() => {
    const client = services.getSharedReports();
    if (!client) return;
    let live = true;
    client
      .list()
      .then(async (rows) => {
        if (!live) return;
        const others = rows.filter((r) => !r.mine).map((r) => ({ ...r.report, sharedBy: r.owner }));
        setShared(others);
        setSharedStatus('ok');
        setSharedError(null);
        await settings.setJson(SHARED_CACHE_KEY, others);
        const mine = (await settings.getJson<Report[]>(REPORTS_KEY)) ?? [];
        const missing = missingOwnReports(mine, rows);
        if (missing.length) await saveCustom([...mine, ...missing]);
      })
      .catch((e: unknown) => {
        if (!live) return;
        setSharedStatus(e instanceof ActivityServerUnavailableError ? 'unavailable' : 'error');
        setSharedError(e instanceof Error ? e.message : String(e));
      });
    return () => {
      live = false;
    };
  }, [services, settings, saveCustom, refresh]);

  /** Shares my report (or changes who sees it); null stops sharing. Throws if the shared database cannot be reached. */
  const setSharing = useCallback(
    async (report: Report, shareWith: ShareWith | null) => {
      const client = services.getSharedReports();
      if (!client) throw new Error('Sharing needs the shared database. It works on the website once it is set up (see docs/ACTIVITY_LOG.md).');
      if (shareWith) await client.share(report, shareWith);
      else await client.unshare(report.id);
    },
    [services],
  );

  const reloadOverrides = overrides.reload;
  /** Saves a change to a built-in report on this device; null brings back the original. */
  const saveBuiltIn = useCallback(
    async (id: string, report: Report | null) => {
      const all = { ...((await settings.getJson<Record<string, Report>>(BUILTIN_OVERRIDES_KEY)) ?? {}) };
      if (report) all[id] = { ...report, id, builtIn: true };
      else delete all[id];
      await settings.setJson(BUILTIN_OVERRIDES_KEY, all);
      reloadOverrides();
    },
    [settings, reloadOverrides],
  );

  const builtIns = useMemo(() => (schema ? applyOverrides(builtInReports(schema), overrides.data ?? {}) : []), [schema, overrides.data]);
  const customList = custom.data ?? NONE;
  const sharedList = useMemo(() => {
    const mine = new Set(customList.map((r) => r.id));
    return (shared ?? cached.data ?? NONE).filter((r) => !mine.has(r.id));
  }, [shared, cached.data, customList]);
  const find = useCallback(
    (id: string | undefined) => (id ? (builtIns.find((r) => r.id === id) ?? customList.find((r) => r.id === id) ?? sharedList.find((r) => r.id === id)) : undefined),
    [builtIns, customList, sharedList],
  );

  return {
    schemaState,
    builtIns,
    custom: customList,
    shared: sharedList,
    sharedStatus: services.getSharedReports() ? sharedStatus : ('unavailable' as SharedStatus),
    sharedError,
    reloadShared: () => setRefresh((n) => n + 1),
    find,
    loading: custom.loading || overrides.loading || schemaState.loading,
    saveCustom,
    saveBuiltIn,
    setSharing,
  };
}
