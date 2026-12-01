import { useCallback, useEffect, useState } from 'react';
import { GraphError } from '../graph/http';
import { useServices } from '../hooks/services';
import type { AlertRecord } from './alerts';

export type AlertsState =
  | { status: 'loading' }
  | { status: 'missing' }
  | { status: 'ready'; records: AlertRecord[] }
  | { status: 'error'; message: string };

export function errorText(e: unknown): string {
  if (e instanceof GraphError && e.status === 403) return 'You do not have permission for the alerts list in SharePoint. Ask the site owner.';
  return e instanceof Error ? e.message : String(e);
}

/** Alert rules from the "PO Tracker Alerts" SharePoint list (needs a connection). */
export function useAlerts(): { state: AlertsState; reload: () => void } {
  const services = useServices();
  const [state, setState] = useState<AlertsState>({ status: 'loading' });
  const [tick, setTick] = useState(0);
  useEffect(() => {
    let live = true;
    void (async () => {
      try {
        const api = await services.getAlerts();
        if (!(await api.connect())) {
          if (live) setState({ status: 'missing' });
          return;
        }
        const records = await api.all();
        if (live) setState({ status: 'ready', records });
      } catch (e) {
        if (live) setState({ status: 'error', message: errorText(e) });
      }
    })();
    return () => {
      live = false;
    };
  }, [services, tick]);
  const reload = useCallback(() => setTick((n) => n + 1), []);
  return { state, reload };
}
