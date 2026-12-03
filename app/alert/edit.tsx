import { Stack, useLocalSearchParams, useRouter } from 'expo-router';
import { useState } from 'react';
import { ScrollView, StyleSheet, TextInput, View } from 'react-native';
import {
  alertTemplates,
  buildAlertMessages,
  cleanEmails,
  DAY_NAMES,
  describeSchedule,
  hourLabel,
  invalidEmails,
  newAlertRule,
  validateRule,
  type AlertRecord,
  type AlertRule,
} from '../../src/alerts/alerts';
import { errorText, useAlerts } from '../../src/alerts/useAlerts';
import { ColumnPickerModal } from '../../src/components/ColumnPickerModal';
import { ConditionsModal } from '../../src/components/ConditionsModal';
import { confirm, notify } from '../../src/components/confirm';
import { PickerModal } from '../../src/components/PickerModal';
import { spacing, useTheme } from '../../src/components/theme';
import { Banner, Button, Card, Chip, EmptyState, ErrorState, LoadingState, SectionHeader, Txt } from '../../src/components/ui';
import { getConfig } from '../../src/config/env';
import { useAsync, useDataVersion, useSchema, useServices } from '../../src/hooks/services';
import { previewHtml } from '../../src/reports/saveFile';
import { useReports } from '../../src/reports/useReports';
import type { Report } from '../../src/reports/reports';
import type { Schema } from '../../src/schema/columnMapper';
import { describeConditions, isComplete } from '../../src/schema/conditions';
import type { ValueContext } from '../../src/schema/values';

/** Create or change an email alert. */
export default function EditAlert() {
  const { id, template, fromReport } = useLocalSearchParams<{ id?: string; template?: string; fromReport?: string }>();
  const schemaState = useSchema();
  const { state, reload } = useAlerts();
  const reports = useReports();
  const schema = schemaState.data?.schema;
  const ctx = schemaState.data?.ctx;
  if (state.status === 'loading' || (!schema && schemaState.loading)) return <LoadingState />;
  if (!schema || !ctx) return <EmptyState title="No data yet" message="Sync once while online to load the SharePoint columns." />;
  if (state.status === 'error') return <ErrorState message={state.message} onRetry={reload} />;
  if (state.status === 'missing') return <EmptyState title="Alerts are not set up" message="Open the Alerts tab to create the alerts list first." />;
  const existing = id ? state.records.find((r) => r.rule.id === id) : undefined;
  if (id && !existing) return <EmptyState title="Alert not found" message="It may have been deleted on another device." />;
  const report = fromReport ? (reports.builtIns.find((r) => r.id === fromReport) ?? reports.custom.find((r) => r.id === fromReport)) : undefined;
  if (fromReport && !report && reports.loading) return <LoadingState />;
  const start = existing?.rule ?? (template ? alertTemplates(schema)[Number(template)] : undefined) ?? (report ? ruleFromReport(report, schema) : undefined) ?? newAlertRule();
  return <Editor key={existing?.rule.id ?? `new-${template ?? ''}-${fromReport ?? ''}`} start={start} record={existing} schema={schema} ctx={ctx} />;
}

/** "Schedule email" on a report: same lines and columns, each person gets theirs, Mondays at 7. */
function ruleFromReport(report: Report, schema: Schema): AlertRule {
  const group = report.groupBy ? schema.byName[report.groupBy] : undefined;
  const person = group?.kind === 'person' ? group : schema.bySemantic.accountManager;
  return {
    ...newAlertRule(),
    name: `Monday: ${report.name}`,
    conditions: report.conditions,
    columns: report.columns.filter((c) => c !== person?.name),
    personField: person?.name,
    missingOnly: report.missingOnly,
    days: [1],
    hour: 7,
  };
}

function Editor({ start, record, schema, ctx }: { start: AlertRule; record?: AlertRecord; schema: Schema; ctx: ValueContext }) {
  const t = useTheme();
  const router = useRouter();
  const services = useServices();
  const version = useDataVersion();
  const [rule, setRule] = useState<AlertRule>(start);
  const [emailText, setEmailText] = useState(start.emails.join(', '));
  const [modal, setModal] = useState<'conditions' | 'columns' | 'person' | 'hour' | null>(null);
  const [errors, setErrors] = useState<string[]>([]);
  const [busy, setBusy] = useState(false);
  const set = (patch: Partial<AlertRule>) => setRule((r) => ({ ...r, ...patch }));

  const items = useAsync(() => services.store.items.query({}), [services, version]);
  const people = useAsync(() => services.store.people.all(), [services]);
  const current: AlertRule = { ...rule, emails: cleanEmails(emailText), conditions: { ...rule.conditions, conditions: rule.conditions.conditions.filter((c) => isComplete(c, schema)) } };
  const [openedAt] = useState(() => Date.now());
  const preview =
    items.data && people.data && current.conditions.conditions.length
      ? buildAlertMessages({ rule: current, items: items.data, schema, ctx, people: people.data, now: openedAt, noAttachments: true })
      : null;

  const badEmails = invalidEmails(emailText);
  const personFields = schema.fields.filter((f) => f.kind === 'person');
  const suggested = [...new Set(current.conditions.conditions.map((c) => c.field))];

  const save = async (sendNow: boolean) => {
    const problems = [...validateRule(current, schema), ...(badEmails.length ? [`Not valid email addresses: ${badEmails.join(', ')}`] : [])];
    setErrors(problems);
    if (problems.length) return;
    setBusy(true);
    try {
      const api = await services.getAlerts();
      // Assignment alerts keep their "who was on each line" in a column added after the first version.
      if (current.trigger === 'assigned') await api.ensureColumns();
      const id = await api.save({ ...current, name: current.name.trim() });
      await services.logActivity({ action: record ? 'Alert changed' : 'Alert created', po: current.name.trim(), details: `${describeSchedule(current)}${sendNow ? ' · send now' : ''}` });
      if (sendNow) await api.requestSendNow(id);
      if (sendNow) notify('Saved', 'The alert will be sent at the next hourly run of the email sender.');
      router.back();
    } catch (e) {
      setErrors([errorText(e)]);
    } finally {
      setBusy(false);
    }
  };

  const remove = async () => {
    if (!record) return;
    if (!(await confirm('Delete this alert?', `“${record.rule.name}” stops sending and is removed for everyone. No PO data is changed.`, 'Delete', true))) return;
    try {
      await (await services.getAlerts()).remove(record.rule.id);
      await services.logActivity({ action: 'Alert deleted', po: record.rule.name });
      router.back();
    } catch (e) {
      setErrors([errorText(e)]);
    }
  };

  const showPreview = async () => {
    const first = preview?.messages[0];
    if (!first) return notify('Nothing to preview', 'Nobody would get an email right now.');
    try {
      await previewHtml(first.html, first.subject);
    } catch (e) {
      notify('Preview failed', errorText(e));
    }
  };

  const input = [s.input, { color: t.text, borderColor: t.border, backgroundColor: t.inputBg }];
  const personLabel = rule.personField ? schema.byName[rule.personField]?.label : undefined;
  const assigned = rule.trigger === 'assigned';

  return (
    <>
      <Stack.Screen options={{ title: record ? 'Edit alert' : 'New alert' }} />
      <ScrollView style={{ flex: 1, backgroundColor: t.bg }} contentContainerStyle={s.page} keyboardShouldPersistTaps="handled">
        {errors.map((e) => (
          <Banner key={e} tone="danger" text={e} />
        ))}
        {record?.lastResult ? <Banner tone={record.lastResult.startsWith('Failed') ? 'danger' : 'info'} text={`Last run ${record.lastSent ?? ''}: ${record.lastResult}`} /> : null}

        <Card>
          <Txt size={13} weight="600" muted style={{ marginBottom: 6 }}>
            Alert name *
          </Txt>
          <TextInput value={rule.name} onChangeText={(v) => set({ name: v })} placeholder="e.g. Monday: my active orders" placeholderTextColor={t.muted} style={input} accessibilityLabel="Alert name" />
          <View style={{ flexDirection: 'row', gap: spacing.sm, marginTop: spacing.md }}>
            <Chip label="On" active={rule.enabled} onPress={() => set({ enabled: true })} />
            <Chip label="Off (paused)" active={!rule.enabled} onPress={() => set({ enabled: false })} />
          </View>
        </Card>

        <SectionHeader title="1. Which lines" right={<Button compact kind="ghost" title={current.conditions.conditions.length ? 'Change' : '+ Add'} onPress={() => setModal('conditions')} />} />
        <Card>
          {current.conditions.conditions.length ? (
            <Txt size={14}>
              {describeConditions(current.conditions, schema, ctx)}
              {rule.missingOnly ? ' AND any of the email columns is empty' : ''}
            </Txt>
          ) : (
            <Txt muted>{assigned ? 'Optional: every assignment is emailed. Add e.g. Status is “Active” to limit it.' : 'For example: Status is “Active”.'}</Txt>
          )}
          {preview ? (
            <Txt size={13} color={t.primary} style={{ marginTop: 4 }}>
              {preview.rows.length} line{preview.rows.length === 1 ? '' : 's'} match right now.
            </Txt>
          ) : null}
        </Card>

        <SectionHeader title="2. Columns in the email" right={<Button compact kind="ghost" title="Choose" onPress={() => setModal('columns')} />} />
        <Card>
          <Txt>Folder #, Line #, Customer, Product, Status{rule.columns.length ? `, ${rule.columns.map((n) => schema.byName[n]?.label).filter(Boolean).join(', ')}` : ''}</Txt>
          <Txt size={12} muted style={{ marginTop: 4 }}>
            The first five are always included. Add more, e.g. Remarks or dates.
          </Txt>
        </Card>

        <SectionHeader title="3. Who gets it" />
        <Card>
          <Txt size={13} weight="600" muted style={{ marginBottom: 6 }}>
            Each person in this column gets only their own lines
          </Txt>
          <Button kind="secondary" title={personLabel ? `Each ${personLabel}` : 'Choose a person column (optional)'} onPress={() => setModal('person')} />
          <Txt size={13} weight="600" muted style={{ marginTop: spacing.md, marginBottom: 6 }}>
            These addresses get the full list{personLabel ? ` (grouped by ${personLabel})` : ''}
          </Txt>
          <TextInput
            value={emailText}
            onChangeText={setEmailText}
            placeholder="e.g. manager@company.com, ops@company.com"
            placeholderTextColor={t.muted}
            style={[input, { minHeight: 60, paddingTop: 10 }]}
            multiline
            autoCapitalize="none"
            keyboardType="email-address"
            accessibilityLabel="Email addresses for the full list"
          />
          {badEmails.length ? (
            <Txt size={12} color={t.danger} style={{ marginTop: 4 }}>
              Not valid: {badEmails.join(', ')}
            </Txt>
          ) : null}
          <View style={{ flexDirection: 'row', gap: spacing.sm, marginTop: spacing.md, flexWrap: 'wrap' }}>
            <Chip label="Attach Excel file" active={rule.attachExcel} onPress={() => set({ attachExcel: !rule.attachExcel })} />
            <Chip label="Send even when nothing matches" active={rule.sendEmpty} onPress={() => set({ sendEmpty: !rule.sendEmpty })} />
          </View>
        </Card>

        <SectionHeader title="4. When" />
        <Card>
          <View style={{ flexDirection: 'row', gap: spacing.sm, flexWrap: 'wrap', marginBottom: spacing.md }}>
            <Chip label="On a schedule (e.g. every Monday)" active={!assigned} onPress={() => set({ trigger: undefined })} />
            <Chip label="When a line is assigned to someone" active={assigned} onPress={() => set({ trigger: 'assigned' })} />
          </View>
          {assigned ? (
            <Txt size={13}>
              When a line gets a new {personLabel ?? 'person (choose the person column in 3)'}, that person gets an email with the lines just assigned to them
              {current.conditions.conditions.length ? ' (only lines that match the conditions in 1)' : ''}. Checked every hour by the email sender; the first check only
              records who is on each line.
            </Txt>
          ) : (
          <>
          <View style={{ flexDirection: 'row', gap: spacing.xs, flexWrap: 'wrap' }}>
            {DAY_NAMES.map((d, i) => (
              <Chip
                key={d}
                label={d.slice(0, 3)}
                active={rule.days.includes(i)}
                onPress={() => set({ days: rule.days.includes(i) ? rule.days.filter((x) => x !== i) : [...rule.days, i].sort() })}
              />
            ))}
          </View>
          <View style={{ flexDirection: 'row', gap: spacing.sm, marginTop: spacing.sm, flexWrap: 'wrap' }}>
            <Chip label="Mon–Fri" active={false} onPress={() => set({ days: [1, 2, 3, 4, 5] })} />
            <Chip label="Every day" active={false} onPress={() => set({ days: [0, 1, 2, 3, 4, 5, 6] })} />
          </View>
          <Button kind="secondary" title={`At ${hourLabel(rule.hour)}`} onPress={() => setModal('hour')} style={{ marginTop: spacing.md }} />
          <Txt size={12} muted style={{ marginTop: 6 }}>
            {describeSchedule(current)}, site time ({getConfig().siteTimeZone}). Emails go out within the hour.
          </Txt>
          </>
          )}
        </Card>

        <SectionHeader title="5. Message (optional)" />
        <Card>
          <TextInput
            value={rule.message ?? ''}
            onChangeText={(v) => set({ message: v || undefined })}
            placeholder="Shown above the table, e.g. Please update remarks before the Monday meeting."
            placeholderTextColor={t.muted}
            style={[input, { minHeight: 70, paddingTop: 10 }]}
            multiline
            accessibilityLabel="Message"
          />
        </Card>

        {assigned ? null : (
        <>
        <SectionHeader title="Who would get it right now" right={<Button compact kind="ghost" title="Preview email" onPress={showPreview} disabled={!preview?.messages.length} />} />
        <Card>
          {!preview ? (
            <Txt muted>Add a condition to see who gets what.</Txt>
          ) : (
            <>
              {preview.messages.map((m) => (
                <View key={m.to.map((x) => x.email).join()} style={[s.recipient, { borderColor: t.border }]}>
                  <Txt style={{ flex: 1 }} numberOfLines={2}>
                    {m.kind === 'full' ? `Full list → ${m.to.map((x) => x.email).join(', ')}` : `${m.to[0]!.name} · ${m.to[0]!.email}`}
                  </Txt>
                  <Txt weight="700" color={t.primary}>
                    {m.lineCount} line{m.lineCount === 1 ? '' : 's'}
                  </Txt>
                </View>
              ))}
              {!preview.messages.length ? <Txt muted>Nobody would get an email right now.</Txt> : null}
              {preview.noEmail.map((p) => (
                <Txt key={p.name} size={13} color={t.warning} style={{ marginTop: 6 }}>
                  {p.count} line{p.count === 1 ? '' : 's'} for {p.name}: no email address{rule.emails.length ? ' (still in the full list)' : ', so nobody gets them'}.
                </Txt>
              ))}
            </>
          )}
        </Card>
        </>
        )}

        <View style={{ flexDirection: 'row', gap: spacing.sm, marginTop: spacing.lg, flexWrap: 'wrap' }}>
          <Button kind="ghost" title="Cancel" onPress={() => router.back()} style={{ flex: 1 }} />
          {assigned ? null : <Button kind="secondary" title="Save and send now" onPress={() => save(true)} disabled={busy} style={{ flex: 2 }} />}
          <Button title={busy ? 'Saving…' : 'Save alert'} onPress={() => save(false)} disabled={busy} style={{ flex: 2 }} />
        </View>
        {record ? <Button kind="ghost" title="Delete alert" onPress={remove} style={{ marginTop: spacing.md }} /> : null}
      </ScrollView>

      {modal === 'conditions' ? (
        <ConditionsModal visible schema={schema} ctx={ctx} value={rule.conditions} onClose={() => setModal(null)} onApply={(c) => set({ conditions: c })} />
      ) : modal === 'columns' ? (
        <ColumnPickerModal visible schema={schema} value={rule.columns} defaults={suggested} onClose={() => setModal(null)} onApply={(c) => set({ columns: c })} />
      ) : modal === 'person' ? (
        <PickerModal
          visible
          title="Each person in this column gets their own lines"
          options={[{ value: '', label: 'Nobody (only the addresses below)' }, ...personFields.map((f) => ({ value: f.name, label: f.label }))]}
          selected={[rule.personField ?? '']}
          onClose={() => setModal(null)}
          onChange={(v) => set({ personField: v[0] || undefined })}
        />
      ) : modal === 'hour' ? (
        <PickerModal
          visible
          title="Send at"
          options={Array.from({ length: 24 }, (_, h) => ({ value: String(h), label: hourLabel(h) }))}
          selected={[String(rule.hour)]}
          onClose={() => setModal(null)}
          onChange={(v) => set({ hour: Number(v[0] ?? rule.hour) })}
        />
      ) : null}
    </>
  );
}

const s = StyleSheet.create({
  page: { padding: spacing.lg, maxWidth: 760, width: '100%', alignSelf: 'center', paddingBottom: spacing.xl * 2 },
  input: { borderWidth: 1, borderRadius: 10, minHeight: 44, paddingHorizontal: 12, fontSize: 15 },
  recipient: { flexDirection: 'row', alignItems: 'center', gap: spacing.sm, paddingVertical: 8, borderBottomWidth: StyleSheet.hairlineWidth },
});
