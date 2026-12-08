import { Stack, useLocalSearchParams, useRouter } from 'expo-router';
import { useState } from 'react';
import { ScrollView, StyleSheet, TextInput, View } from 'react-native';
import { ColumnPickerModal } from '../../src/components/ColumnPickerModal';
import { ConditionsModal } from '../../src/components/ConditionsModal';
import { PickerModal } from '../../src/components/PickerModal';
import { spacing, useTheme } from '../../src/components/theme';
import { Banner, Button, Card, Chip, ChipRow, EmptyState, LoadingState, SectionHeader, Txt } from '../../src/components/ui';
import { newReportId, type Report } from '../../src/reports/reports';
import { confirm } from '../../src/components/confirm';
import { parseEmails, type ShareWith } from '../../src/reports/sharedReports';
import { useReports } from '../../src/reports/useReports';
import { describeConditions, EMPTY_CONDITIONS, isComplete, type ConditionSet } from '../../src/schema/conditions';

/** Create or change a custom report: name, conditions, columns to fill in. */
export default function EditReport() {
  const { id } = useLocalSearchParams<{ id?: string }>();
  const { schemaState, find, loading } = useReports();
  if (loading && !schemaState.data) return <LoadingState />;
  const found = find(id);
  // Reports shared by someone else cannot be changed here (Copy and change makes your own).
  const existing = found?.sharedBy ? undefined : found;
  if (id && !existing && !loading) return <EmptyState title="Report not found" message={found ? 'Only the person who shared it can change it.' : undefined} />;
  // Keyed so the form starts from the loaded report.
  return <Editor key={existing?.id ?? 'new'} existing={existing} />;
}

function Editor({ existing }: { existing?: Report }) {
  const t = useTheme();
  const router = useRouter();
  const { schemaState, custom, saveCustom, saveBuiltIn, setSharing } = useReports();
  const isBuiltIn = !!existing?.builtIn;
  const schema = schemaState.data?.schema;
  const ctx = schemaState.data?.ctx;
  const [name, setName] = useState(existing?.name ?? '');
  const [description, setDescription] = useState(existing?.description ?? '');
  const [conditions, setConditions] = useState<ConditionSet>(existing?.conditions ?? EMPTY_CONDITIONS);
  const [columns, setColumns] = useState<string[]>(existing?.columns ?? []);
  const [groupBy, setGroupBy] = useState<string>(existing?.groupBy ?? '');
  const [missingOnly, setMissingOnly] = useState(!!existing?.missingOnly);
  const [modal, setModal] = useState<'conditions' | 'columns' | 'group' | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [share, setShare] = useState<'me' | 'everyone' | 'people'>(!existing?.shareWith ? 'me' : existing.shareWith === 'everyone' ? 'everyone' : 'people');
  const [emails, setEmails] = useState(Array.isArray(existing?.shareWith) ? existing.shareWith.join(', ') : '');
  const [saving, setSaving] = useState(false);

  if (!schema || !ctx) return <EmptyState title="No data yet" message="Sync once while online to load the SharePoint columns." />;

  const complete = conditions.conditions.filter((c) => isComplete(c, schema));
  // Suggested columns to fill: the fields the conditions check.
  const suggested = [...new Set(complete.map((c) => c.field))];

  const save = async () => {
    if (!name.trim()) return setError('Give the report a name.');
    if (!complete.length) return setError('Add at least one condition.');
    let shareWith: ShareWith | undefined;
    if (!isBuiltIn && share === 'everyone') shareWith = 'everyone';
    if (!isBuiltIn && share === 'people') {
      const parsed = parseEmails(emails);
      if (parsed.invalid.length) return setError(`Not an email address: ${parsed.invalid.join(', ')}`);
      if (!parsed.emails.length) return setError('Type at least one email address to share with, or choose Only me.');
      shareWith = parsed.emails;
    }
    const report: Report = {
      id: existing?.id ?? newReportId(),
      name: name.trim(),
      description: description.trim() || undefined,
      conditions: { ...conditions, conditions: complete },
      columns: columns.length ? columns : suggested,
      groupBy: groupBy || undefined,
      missingOnly: missingOnly || undefined,
      shareWith,
    };
    setSaving(true);
    try {
      if (isBuiltIn) {
        await saveBuiltIn(report.id, { ...report, builtIn: true });
      } else {
        // Share first, so a failure leaves the saved report as it was.
        if (shareWith) await setSharing(report, shareWith);
        else if (existing?.shareWith) await setSharing(report, null);
        await saveCustom(existing ? custom.map((r) => (r.id === report.id ? report : r)) : [...custom, report]);
      }
    } catch (e) {
      setSaving(false);
      return setError(`Could not save the sharing: ${e instanceof Error ? e.message : String(e)}`);
    }
    router.replace({ pathname: '/report/[id]', params: { id: report.id } });
  };

  const reset = async () => {
    if (!existing || !(await confirm('Reset to default?', `“${existing.name}” goes back to how it came with the app. Your changes to it are removed.`, 'Reset', true))) return;
    await saveBuiltIn(existing.id, null);
    router.replace({ pathname: '/report/[id]', params: { id: existing.id } });
  };

  const input = [s.input, { color: t.text, borderColor: t.border, backgroundColor: t.inputBg }];

  return (
    <>
      <Stack.Screen options={{ title: isBuiltIn ? 'Edit default report' : existing ? 'Edit report' : 'New report' }} />
      <ScrollView style={{ flex: 1, backgroundColor: t.bg }} contentContainerStyle={{ padding: spacing.lg, maxWidth: 760, width: '100%', alignSelf: 'center' }} keyboardShouldPersistTaps="handled">
        {error ? <Banner tone="danger" text={error} /> : null}
        {isBuiltIn ? (
          <Banner
            text="This is a default report. Your changes are saved on this device only; Reset to default brings the original back."
            action={existing?.edited ? <Button compact kind="ghost" title="Reset to default" onPress={reset} /> : undefined}
          />
        ) : null}
        <Card>
          <Txt size={13} weight="600" muted style={{ marginBottom: 6 }}>
            Report name *
          </Txt>
          <TextInput value={name} onChangeText={setName} placeholder="e.g. Ready to ship, no dispatch date" placeholderTextColor={t.muted} style={input} accessibilityLabel="Report name" />
          <Txt size={13} weight="600" muted style={{ marginTop: spacing.md, marginBottom: 6 }}>
            Description
          </Txt>
          <TextInput value={description} onChangeText={setDescription} placeholder="Optional" placeholderTextColor={t.muted} style={input} accessibilityLabel="Description" />
        </Card>

        <SectionHeader title="1. Conditions" right={<Button compact kind="ghost" title={complete.length ? 'Change' : '+ Add'} onPress={() => setModal('conditions')} />} />
        <Card>
          {complete.length ? (
            <Txt size={14}>{describeConditions(conditions, schema, ctx)}</Txt>
          ) : (
            <Txt muted>For example: Status is “Completed” AND Outbound AWB # is empty.</Txt>
          )}
        </Card>

        <SectionHeader title="2. Columns to show and fill in" right={<Button compact kind="ghost" title="Choose" onPress={() => setModal('columns')} />} />
        <Card>
          <Txt>
            {(columns.length ? columns : suggested)
              .map((n) => schema.byName[n]?.label)
              .filter(Boolean)
              .join(', ') || 'The columns used in the conditions.'}
          </Txt>
          {!columns.length && suggested.length ? (
            <Txt size={12} muted style={{ marginTop: 4 }}>
              Using the columns from your conditions. Tap Choose to change.
            </Txt>
          ) : null}
        </Card>

        <Card>
          <Chip label="Only lines with an empty cell in these columns" active={missingOnly} onPress={() => setMissingOnly(!missingOnly)} />
          <Txt size={12} muted style={{ marginTop: 6 }}>
            {missingOnly
              ? 'On: a line is listed only if at least one of the columns above is empty. Fill them in and the line leaves the report. Calculated columns are not checked.'
              : 'Off: every line that matches the conditions is listed. Turn on to see only lines with something missing, e.g. Status is Completed, Cancelled or Stored with any of the columns empty.'}
          </Txt>
        </Card>

        <SectionHeader title="3. Group lines by (optional)" right={<Button compact kind="ghost" title="Choose" onPress={() => setModal('group')} />} />
        <Card>
          <Txt>{groupBy ? (schema.byName[groupBy]?.label ?? groupBy) : 'No grouping'}</Txt>
          <Txt size={12} muted style={{ marginTop: 4 }}>
            For example group by Account Manager or Customer: the report shows one heading per person or customer with their lines under it.
          </Txt>
        </Card>

        {isBuiltIn ? null : (
          <>
            <SectionHeader title="4. Who can see it" />
            <Card>
              <ChipRow>
                <Chip label="Only me" active={share === 'me'} onPress={() => setShare('me')} />
                <Chip label="Everyone in the company" active={share === 'everyone'} onPress={() => setShare('everyone')} />
                <Chip label="Chosen people" active={share === 'people'} onPress={() => setShare('people')} />
              </ChipRow>
              {share === 'people' ? (
                <TextInput
                  value={emails}
                  onChangeText={setEmails}
                  placeholder="Email addresses, separated by commas"
                  placeholderTextColor={t.muted}
                  autoCapitalize="none"
                  keyboardType="email-address"
                  style={[input, { marginTop: spacing.sm }]}
                  accessibilityLabel="Email addresses to share with"
                />
              ) : null}
              <Txt size={12} muted style={{ marginTop: 6 }}>
                {share === 'me'
                  ? 'Only you see this report, on this device.'
                  : 'They see it under Reports → Shared with me, with the same conditions and columns. Each person sees the PO lines they can open in SharePoint and can edit them as usual. Only you can change or delete the report.'}
              </Txt>
            </Card>
          </>
        )}

        <View style={{ flexDirection: 'row', gap: spacing.sm, marginTop: spacing.lg, marginBottom: spacing.xl * 2 }}>
          <Button kind="ghost" title="Cancel" onPress={() => router.back()} style={{ flex: 1 }} />
          <Button title={saving ? 'Saving…' : 'Save report'} onPress={save} disabled={saving} style={{ flex: 2 }} />
        </View>
      </ScrollView>

      {modal === 'conditions' ? (
        <ConditionsModal visible schema={schema} ctx={ctx} value={conditions} onClose={() => setModal(null)} onApply={setConditions} />
      ) : modal === 'columns' ? (
        <ColumnPickerModal
          visible
          schema={schema}
          value={columns.length ? columns : suggested}
          defaults={suggested}
          onClose={() => setModal(null)}
          onApply={setColumns}
        />
      ) : modal === 'group' ? (
        <PickerModal
          visible
          title="Group lines by"
          options={[
            { value: '', label: 'No grouping' },
            ...schema.fields
              .filter((f) => ['choice', 'person', 'text'].includes(f.kind))
              .map((f) => ({ value: f.name, label: f.label })),
          ]}
          selected={[groupBy]}
          onClose={() => setModal(null)}
          onChange={(v) => setGroupBy(v[0] ?? '')}
        />
      ) : null}
    </>
  );
}

const s = StyleSheet.create({
  input: { borderWidth: 1, borderRadius: 10, minHeight: 44, paddingHorizontal: 12, fontSize: 15 },
});
