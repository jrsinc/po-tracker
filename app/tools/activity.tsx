import { Stack } from 'expo-router';
import { useCallback, useEffect, useMemo, useState } from 'react';
import { FlatList, Platform, ScrollView, StyleSheet, TextInput, View } from 'react-native';
import type { ActivityRow } from '../../src/audit/activityList';
import { activityPeople, activityXlsx, filterActivity, formatWhen, localActivityRow } from '../../src/audit/activityView';
import { ActivityServerUnavailableError } from '../../src/audit/activityServer';
import { deviceLabel } from '../../src/audit/device';
import { confirm, notify } from '../../src/components/confirm';
import { spacing, useTheme } from '../../src/components/theme';
import { Banner, Button, Card, Chip, LoadingState, Txt } from '../../src/components/ui';
import { getConfig } from '../../src/config/env';
import { useServices } from '../../src/hooks/services';
import { saveFile, XLSX_MIME } from '../../src/reports/saveFile';

const RANGES = [
  { days: 1, label: 'Today' },
  { days: 7, label: '7 days' },
  { days: 30, label: '30 days' },
  { days: 90, label: '90 days' },
];

type State =
  | { status: 'loading' }
  | { status: 'error'; message: string }
  /** shared: everyone's events from the shared database; otherwise only this device's (with the reason). */
  | { status: 'ready'; rows: ActivityRow[]; shared: boolean; why?: string };

const errText = (e: unknown) => (e instanceof Error ? e.message : String(e));

/**
 * Activity log: who did what in the app, and what SharePoint answered.
 * Testing mode: read from this device's local database (nothing is written to SharePoint).
 */
export default function ActivityLog() {
  const t = useTheme();
  const services = useServices();
  const [days, setDays] = useState(7);
  const [state, setState] = useState<State>({ status: 'loading' });
  const [person, setPerson] = useState('');
  const [search, setSearch] = useState('');
  const [problemsOnly, setProblemsOnly] = useState(false);
  const [total, setTotal] = useState(0);

  const load = useCallback(async () => {
    setState({ status: 'loading' });
    try {
      const from = new Date(Date.now() - days * 86_400_000);
      if (days === 1) from.setHours(0, 0, 0, 0);
      // Upload this device's events first, so they are in the shared list too.
      const uploadError = await services.flushActivity(true).then(
        () => null,
        (e: unknown) => errText(e),
      );
      const device = deviceLabel();
      const me = services.store.audit.actor;
      // Events still on this device (not uploaded yet).
      const local = (await services.store.audit.since(from.getTime())).map((e) => localActivityRow(e, device, me));
      setTotal(await services.store.audit.count());
      const server = services.getActivityServer();
      if (!server) return setState({ status: 'ready', rows: local, shared: false, why: 'The shared database is only reachable from the website.' });
      try {
        const shared = await server.since(from.toISOString());
        const rows = [...local.map((r) => ({ ...r, action: `${r.action} (not uploaded yet)` })), ...shared].sort((a, b) => b.at.localeCompare(a.at));
        setState({ status: 'ready', rows, shared: true, why: uploadError ? `Upload from this device failed: ${uploadError}` : undefined });
      } catch (e) {
        setState({ status: 'ready', rows: local, shared: false, why: e instanceof ActivityServerUnavailableError ? e.message : errText(e) });
      }
    } catch (e) {
      setState({ status: 'error', message: errText(e) });
    }
  }, [services, days]);

  useEffect(() => {
    // A data loader: showing "loading" when the period changes is intended.
    // eslint-disable-next-line react-hooks/set-state-in-effect
    void load();
  }, [load]);

  const clearLog = async () => {
    const ok = await confirm(
      'Clear this device’s events?',
      `This deletes the ${total} event${total === 1 ? '' : 's'} on this device that are not uploaded yet. It cannot be undone. The shared database and your PO list are not changed.`,
      'Clear',
    );
    if (!ok) return;
    try {
      await services.store.audit.clear();
      await load();
    } catch (e) {
      notify('Could not clear the log', errText(e));
    }
  };

  const rows = useMemo(() => (state.status === 'ready' ? state.rows : []), [state]);
  const shown = useMemo(() => filterActivity(rows, { person, search, problemsOnly }), [rows, person, search, problemsOnly]);
  const people = useMemo(() => activityPeople(rows), [rows]);
  const tz = getConfig().siteTimeZone;

  const exportExcel = async () => {
    try {
      const range = RANGES.find((r) => r.days === days)?.label ?? '';
      const sub = [range, person || 'Everyone', problemsOnly ? 'problems only' : '', search ? `search “${search}”` : ''].filter(Boolean).join(' · ');
      await saveFile(`PO activity ${new Date().toISOString().slice(0, 10)}.xlsx`, activityXlsx(shown, sub, tz), XLSX_MIME);
    } catch (e) {
      notify('Export failed', errText(e));
    }
  };

  const header = (
    <View style={s.page}>
      <Card>
        <Txt size={14}>
          Every edit, new PO, delete, document upload, report email and sign-in is recorded with who did it, on which device, and what SharePoint answered
          (saved, refused, or a conflict). Use it to see what happened when someone says a change did not save.
        </Txt>
        {state.status === 'ready' && state.shared ? (
          <Txt size={12} color={t.success} style={{ marginTop: 6 }}>
            Shared database: everyone&apos;s activity, from every device.{total ? ` ${total} event${total === 1 ? '' : 's'} on this device not uploaded yet.` : ''}
          </Txt>
        ) : state.status === 'ready' ? (
          <Txt size={12} color={t.warning} style={{ marginTop: 6 }}>
            Showing only this {Platform.OS === 'web' ? 'browser' : 'device'}&apos;s activity ({total} event{total === 1 ? '' : 's'}), kept until the shared database
            is reachable. {state.why ?? ''}
          </Txt>
        ) : null}
        {state.status === 'ready' && state.shared && state.why ? (
          <Txt size={12} color={t.danger} style={{ marginTop: 4 }}>
            {state.why}
          </Txt>
        ) : null}
      </Card>

      {state.status === 'error' ? <Banner tone="danger" text={`Could not load the activity log: ${state.message}`} action={<Button compact title="Retry" onPress={load} />} /> : null}

      <Card>
        <View style={s.row}>
          {RANGES.map((r) => (
            <Chip key={r.days} label={r.label} active={days === r.days} onPress={() => setDays(r.days)} />
          ))}
          <Chip label="Problems only" active={problemsOnly} onPress={() => setProblemsOnly(!problemsOnly)} />
        </View>
        <TextInput
          value={search}
          onChangeText={setSearch}
          placeholder="Search PO / folder #, column, error…"
          placeholderTextColor={t.muted}
          style={[s.input, { color: t.text, borderColor: t.border, backgroundColor: t.inputBg }]}
          accessibilityLabel="Search the activity log"
        />
        {people.length ? (
          <ScrollView horizontal showsHorizontalScrollIndicator={false} style={{ marginTop: spacing.sm }}>
            <Chip label={`Everyone (${rows.length})`} active={!person} onPress={() => setPerson('')} />
            {people.map((p) => (
              <Chip
                key={p.person}
                label={`${p.person.replace(/ <.*>$/, '')} (${p.count}${p.problems ? `, ${p.problems} problem${p.problems === 1 ? '' : 's'}` : ''})`}
                active={person === p.person}
                onPress={() => setPerson(person === p.person ? '' : p.person)}
              />
            ))}
          </ScrollView>
        ) : null}
        <View style={[s.row, { marginTop: spacing.sm, justifyContent: 'space-between' }]}>
          <Txt size={13} muted>
            {state.status === 'ready' ? `${shown.length} of ${rows.length} event${rows.length === 1 ? '' : 's'}` : ''}
          </Txt>
          <View style={s.row}>
            <Button compact kind="ghost" title="Refresh" onPress={load} />
            <Button compact kind="secondary" title="Export Excel" onPress={exportExcel} disabled={!shown.length} />
            <Button compact kind="ghost" title="Clear this device" onPress={clearLog} disabled={!total} />
          </View>
        </View>
      </Card>
    </View>
  );

  return (
    <>
      <Stack.Screen options={{ title: 'Activity log' }} />
      <FlatList
        style={{ flex: 1, backgroundColor: t.bg }}
        data={shown}
        keyExtractor={(r) => r.id}
        ListHeaderComponent={header}
        ListEmptyComponent={
          state.status === 'loading' ? (
            <LoadingState label="Loading activity…" />
          ) : state.status === 'ready' ? (
            <Txt muted style={{ textAlign: 'center', padding: spacing.xl }}>
              Nothing found for this period and filter.
            </Txt>
          ) : undefined
        }
        contentContainerStyle={{ paddingBottom: 96 }}
        renderItem={({ item: r }) => (
          <View style={[s.item, { borderColor: r.level === 'error' ? t.danger : r.level === 'warn' ? t.warning : t.border, backgroundColor: t.card }]}>
            <View style={[s.row, { justifyContent: 'space-between' }]}>
              <Txt size={14} weight="700" color={r.level === 'error' ? t.danger : r.level === 'warn' ? t.warning : t.text} style={{ flexShrink: 1 }}>
                {r.action}
              </Txt>
              <Txt size={12} muted>
                {formatWhen(r.at, tz)}
              </Txt>
            </View>
            <Txt size={13} style={{ marginTop: 2 }}>
              {r.person}
              {r.po ? ` · ${r.po}` : ''}
            </Txt>
            {r.details ? (
              <Txt size={13} muted style={{ marginTop: 4 }}>
                {r.details}
              </Txt>
            ) : null}
            <Txt size={11} muted style={{ marginTop: 4 }}>
              {r.device}
            </Txt>
          </View>
        )}
      />
    </>
  );
}

const s = StyleSheet.create({
  page: { padding: spacing.lg, paddingBottom: 0, maxWidth: 1000, width: '100%', alignSelf: 'center' },
  row: { flexDirection: 'row', flexWrap: 'wrap', gap: spacing.sm, alignItems: 'center' },
  input: { borderWidth: 1, borderRadius: 8, paddingHorizontal: 12, paddingVertical: 10, fontSize: 15, marginTop: spacing.md },
  item: { borderWidth: 1, borderLeftWidth: 4, borderRadius: 8, padding: spacing.md, marginHorizontal: spacing.lg, marginBottom: spacing.sm, maxWidth: 1000, alignSelf: 'center', width: '100%' },
});
