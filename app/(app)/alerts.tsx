import { Ionicons } from '@expo/vector-icons';
import { useFocusEffect, useRouter } from 'expo-router';
import { useCallback, useMemo, useState } from 'react';
import { Pressable, RefreshControl, ScrollView, StyleSheet, View } from 'react-native';
import { alertTemplates, describeSchedule, type AlertRecord } from '../../src/alerts/alerts';
import { ALERTS_LIST_NAME } from '../../src/alerts/alertsList';
import { errorText, useAlerts } from '../../src/alerts/useAlerts';
import { spacing, useTheme } from '../../src/components/theme';
import { Badge, Banner, Button, Card, EmptyState, ErrorState, LoadingState, SectionHeader, Txt } from '../../src/components/ui';
import { useAsync, useDataVersion, useSchema, useServices } from '../../src/hooks/services';
import { describeConditions } from '../../src/schema/conditions';
import { runReport } from '../../src/reports/reports';
import { getConfig } from '../../src/config/env';

/** Email alerts: scheduled emails (e.g. every Monday, each account manager gets their Active lines). */
export default function AlertsScreen() {
  const t = useTheme();
  const router = useRouter();
  const services = useServices();
  const version = useDataVersion();
  const schemaState = useSchema();
  const { state, reload } = useAlerts();
  const items = useAsync(() => services.store.items.query({}), [services, version]);
  const [creating, setCreating] = useState(false);
  const [createError, setCreateError] = useState<string | null>(null);

  // Back from the editor: show the saved changes.
  useFocusEffect(useCallback(() => reload(), [reload]));

  const schema = schemaState.data?.schema;
  const ctx = schemaState.data?.ctx;
  const records = useMemo(() => (state.status === 'ready' ? state.records : []), [state]);
  const counts = useMemo(() => {
    const out: Record<string, number> = {};
    if (!schema || !ctx || !items.data) return out;
    for (const r of records) out[r.rule.id] = runReport(items.data, { id: r.rule.id, name: r.rule.name, conditions: r.rule.conditions, columns: [] }, schema, ctx).length;
    return out;
  }, [records, schema, ctx, items.data]);

  if (state.status === 'loading' || (!schema && schemaState.loading)) return <LoadingState />;
  if (!schema || !ctx) return <EmptyState title="No data yet" message="Sync once while online to load the SharePoint columns." />;
  if (state.status === 'error') return <ErrorState message={state.message} onRetry={reload} />;

  const createList = async () => {
    setCreating(true);
    setCreateError(null);
    try {
      await (await services.getAlerts()).createList();
      reload();
    } catch (e) {
      setCreateError(errorText(e));
    } finally {
      setCreating(false);
    }
  };

  if (state.status === 'missing') {
    return (
      <ScrollView style={{ flex: 1, backgroundColor: t.bg }} contentContainerStyle={s.page}>
        <Card>
          <View style={{ flexDirection: 'row', alignItems: 'center', gap: spacing.sm, marginBottom: spacing.sm }}>
            <Ionicons name="mail-unread-outline" size={26} color={t.primary} />
            <Txt size={18} weight="700">
              Set up email alerts
            </Txt>
          </View>
          <Txt>
            Alerts email people on a schedule, for example every Monday each account manager gets a table of their Active orders. You choose the conditions,
            the columns, who gets it and when.
          </Txt>
          <Txt muted size={13} style={{ marginTop: spacing.sm }}>
            The alerts are saved in a new SharePoint list “{ALERTS_LIST_NAME}” on the same site, so everyone using the app sees the same alerts. Your PO list is
            not changed.
          </Txt>
          {createError ? (
            <View style={{ marginTop: spacing.md }}>
              <Banner tone="danger" text={`Could not create the list: ${createError}`} />
              <Txt size={13} muted>
                A site owner can create it by hand: on the SharePoint site choose New → List → Blank list, name it “{ALERTS_LIST_NAME}”, then add the columns
                AlertConfig (Multiple lines of text, plain text), LastSent (Single line of text), LastResult (Multiple lines of text, plain text) and SendNow
                (Yes/No).
              </Txt>
            </View>
          ) : null}
          <Button title={creating ? 'Creating…' : `Create “${ALERTS_LIST_NAME}” list`} onPress={createList} disabled={creating} style={{ marginTop: spacing.md }} />
        </Card>
      </ScrollView>
    );
  }

  const templates = alertTemplates(schema);
  const tz = getConfig().siteTimeZone;

  const row = (r: AlertRecord) => {
    const rule = r.rule;
    const n = counts[rule.id];
    const person = rule.personField ? schema.byName[rule.personField]?.label : undefined;
    const who = [person ? `each ${person}` : '', rule.emails.length ? `${rule.emails.length} address${rule.emails.length === 1 ? '' : 'es'}` : ''].filter(Boolean).join(' + ');
    const failed = r.lastResult?.startsWith('Failed');
    return (
      <Pressable
        key={rule.id}
        onPress={() => router.push({ pathname: '/alert/edit', params: { id: rule.id } })}
        style={({ pressed }) => [s.row, { backgroundColor: t.card, borderColor: rule.enabled ? t.primary : t.border, opacity: pressed ? 0.8 : 1 }]}
        accessibilityRole="button"
        accessibilityLabel={`${rule.name}, ${rule.enabled ? 'on' : 'off'}, ${describeSchedule(rule)}`}
      >
        <View style={[s.icon, { backgroundColor: rule.enabled ? t.chipActive : t.chip }]}>
          <Ionicons name={rule.enabled ? 'mail' : 'mail-outline'} size={20} color={rule.enabled ? t.primary : t.muted} />
        </View>
        <View style={{ flex: 1 }}>
          <View style={{ flexDirection: 'row', alignItems: 'center', gap: spacing.sm, flexWrap: 'wrap' }}>
            <Txt size={16} weight="700">
              {rule.name}
            </Txt>
            <Badge label={rule.enabled ? 'On' : 'Off'} tone={rule.enabled ? 'success' : 'neutral'} />
            {r.sendNow ? <Badge label="Sending soon" tone="info" /> : null}
          </View>
          <Txt size={13} color={t.primary} style={{ marginTop: 2 }}>
            {describeSchedule(rule)} · to {who || 'nobody yet'}
          </Txt>
          <Txt size={12} muted numberOfLines={2} style={{ marginTop: 2 }}>
            {describeConditions(rule.conditions, schema, ctx)}
            {n !== undefined ? `  ·  ${n} line${n === 1 ? '' : 's'} match now` : ''}
          </Txt>
          <Txt size={12} color={failed ? t.danger : t.muted} style={{ marginTop: 2 }}>
            {r.lastSent ? `Last sent ${r.lastSent}` : 'Not sent yet'}
            {r.lastResult ? ` · ${r.lastResult}` : ''}
          </Txt>
        </View>
        <Ionicons name="chevron-forward" size={18} color={t.muted} />
      </Pressable>
    );
  };

  return (
    <ScrollView style={{ flex: 1, backgroundColor: t.bg }} contentContainerStyle={s.page} refreshControl={<RefreshControl refreshing={false} onRefresh={reload} />}>
      <View style={{ flexDirection: 'row', alignItems: 'center', gap: spacing.sm, marginBottom: spacing.sm }}>
        <Txt size={13} muted style={{ flex: 1 }}>
          Scheduled emails with a table of the matching lines (and an Excel file). Times are site time ({tz}).
        </Txt>
        <Button compact title="+ New alert" onPress={() => router.push('/alert/edit')} />
      </View>

      <SectionHeader title={`Alerts (${records.length})`} />
      {records.length ? records.map(row) : <Txt muted>No alerts yet. Start from a ready-made one below or tap New alert.</Txt>}

      {templates.length ? (
        <>
          <SectionHeader title="Start from a ready-made alert" />
          {templates.map((tpl, i) => (
            <Pressable
              key={tpl.name}
              onPress={() => router.push({ pathname: '/alert/edit', params: { template: String(i) } })}
              style={({ pressed }) => [s.row, { backgroundColor: t.card, borderColor: t.border, borderStyle: 'dashed', opacity: pressed ? 0.8 : 1 }]}
              accessibilityRole="button"
            >
              <Ionicons name="add-circle-outline" size={22} color={t.primary} />
              <View style={{ flex: 1 }}>
                <Txt weight="700">{tpl.name}</Txt>
                <Txt size={12} muted>
                  {describeSchedule(tpl)} · {describeConditions(tpl.conditions, schema, ctx)}
                  {tpl.personField ? ` · each ${schema.byName[tpl.personField]?.label} gets their own lines` : ''}
                </Txt>
              </View>
            </Pressable>
          ))}
        </>
      ) : null}
    </ScrollView>
  );
}

const s = StyleSheet.create({
  page: { padding: spacing.lg, maxWidth: 900, width: '100%', alignSelf: 'center', paddingBottom: spacing.xl * 2 },
  row: { flexDirection: 'row', alignItems: 'center', gap: spacing.md, padding: spacing.md, borderWidth: 1, borderRadius: 12, marginBottom: spacing.sm },
  icon: { width: 40, height: 40, borderRadius: 20, alignItems: 'center', justifyContent: 'center' },
});
