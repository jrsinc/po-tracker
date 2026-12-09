import { Ionicons } from '@expo/vector-icons';
import { memo, useState } from 'react';
import { StyleSheet, View } from 'react-native';
import type { Person } from '../db/repositories/misc';
import { applyAutoDates } from '../schema/autoDates';
import type { Schema } from '../schema/columnMapper';
import { draftProblems } from '../schema/newLine';
import { formToGraphCreate, type FormValues, type ValueContext } from '../schema/values';
import type { FieldValues } from '../graph/types';
import type { TableColumn } from './EditableRow';
import { ROW_ACTIONS_W, ROW_LINK_W, ROW_SERIAL_W } from './EditableRow';
import { FieldInput } from './FieldInput';
import { spacing, useTheme } from './theme';
import { Button, Txt } from './ui';
export { blankValues, copyValues } from '../schema/newLine';

/** A line being added in the table (not saved yet). */
export interface DraftRow {
  key: string;
  /** Shown right below this line; null = at the top of the table. */
  afterLocalId: string | null;
  initial: FormValues;
}

/** A new line typed straight into the table, like adding a row in SharePoint's grid. */
export const NewTableRow = memo(function NewTableRow({
  draft,
  columns,
  schema,
  ctx,
  people,
  onCreate,
  onCancel,
  onOpenForm,
}: {
  draft: DraftRow;
  columns: TableColumn[];
  schema: Schema;
  ctx: ValueContext;
  people: Person[];
  onCreate: (fields: FieldValues) => Promise<void>;
  onCancel: () => void;
  /** Continue in the full form with what was typed (for columns not in the table). */
  onOpenForm: (values: FormValues) => void;
}) {
  const t = useTheme();
  const [values, setValues] = useState<FormValues>(draft.initial);
  const [cellErrors, setCellErrors] = useState<Record<string, string>>({});
  const [error, setError] = useState<string | null>(null);
  const [saving, setSaving] = useState(false);
  const shown = columns.map((c) => c.def);

  const save = async () => {
    const { cell, hidden } = draftProblems(values, schema, shown);
    setCellErrors(cell);
    if (Object.keys(cell).length) return setError(Object.values(cell).join(' '));
    if (hidden.length) return setError(`Also required: ${hidden.join(', ')}. Use Full form to fill them in.`);
    const fields = formToGraphCreate(values, schema, ctx);
    if (!Object.keys(fields).length) return setError('Type something in the new line first.');
    setSaving(true);
    setError(null);
    try {
      await onCreate(fields);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
      setSaving(false);
    }
  };

  return (
    <View style={[s.tr, { borderColor: t.success, backgroundColor: t.dark ? '#0F3320' : '#EAF8EE' }]} accessibilityLabel="New line, not saved yet">
      <View style={{ width: ROW_SERIAL_W, flexDirection: 'row', alignItems: 'center', gap: 2 }}>
        <Ionicons name="add-circle" size={16} color={t.success} />
        <Txt size={11} weight="700" color={t.success}>
          New
        </Txt>
      </View>
      <View style={{ width: ROW_LINK_W }} />
      {columns.map((c) => (
        <View key={c.def.name} style={[s.cell, { width: c.width }]}>
          {c.def.readOnly ? (
            <Txt size={12} muted>
              (auto)
            </Txt>
          ) : (
            <FieldInput
              compact
              def={c.def}
              value={values[c.def.name] ?? null}
              error={cellErrors[c.def.name]}
              people={people}
              onChange={(nv) => {
                setValues((p) => applyAutoDates(draft.initial, p, { ...p, [c.def.name]: nv }, schema, ctx.timeZone));
                if (cellErrors[c.def.name]) setCellErrors(({ [c.def.name]: _, ...rest }) => rest);
              }}
            />
          )}
        </View>
      ))}
      <View style={[s.cell, { width: ROW_ACTIONS_W, flexDirection: 'row', alignItems: 'center', gap: 4, flexWrap: 'wrap' }]}>
        <Button compact title="Add line" loading={saving} onPress={save} />
        <Button compact kind="ghost" title="Cancel" onPress={onCancel} />
        <Button compact kind="ghost" title="Full form" onPress={() => onOpenForm(values)} />
        {error ? (
          <Txt size={11} color={t.danger} style={{ width: '100%' }}>
            {error}
          </Txt>
        ) : null}
      </View>
    </View>
  );
});

const s = StyleSheet.create({
  tr: { flexDirection: 'row', alignItems: 'center', minHeight: 52, paddingHorizontal: spacing.md, borderWidth: 1, borderRadius: 6, marginVertical: 2 },
  cell: { paddingRight: spacing.sm, paddingVertical: 6 },
});
