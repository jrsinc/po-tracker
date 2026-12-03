import { Stack } from 'expo-router';
import { useRef, useState } from 'react';
import { FlatList, StyleSheet, View } from 'react-native';
import { confirm, notify } from '../../src/components/confirm';
import { spacing, useTheme } from '../../src/components/theme';
import { Badge, Banner, Button, Card, Chip, Txt } from '../../src/components/ui';
import { getConfig } from '../../src/config/env';
import { applyFolderRename, planFolderRenames, renamePlanCsv, type RenamePlan, type RenameRow, type RenameStatus } from '../../src/documents/folderRename';
import { useServices, useSyncStatus } from '../../src/hooks/services';
import { exportCsv } from '../../src/reports/exportCsv';

const LABEL: Record<RenameStatus, { text: string; tone: 'neutral' | 'warning' | 'danger' | 'success' | 'info' }> = {
  rename: { text: 'Will rename', tone: 'info' },
  ok: { text: 'Already OK', tone: 'success' },
  missing: { text: 'No folder yet', tone: 'neutral' },
  duplicate: { text: 'Skipped: 2+ folders', tone: 'warning' },
  taken: { text: 'Skipped: name taken', tone: 'warning' },
  done: { text: 'Renamed', tone: 'success' },
  failed: { text: 'Failed', tone: 'danger' },
};

/**
 * Renames existing PO document folders to "{Folder #} {Customer} {first line's Product}".
 * Step 1 only reads the library; nothing changes until the user confirms step 2.
 */
export default function RenameFolders() {
  const t = useTheme();
  const services = useServices();
  const status = useSyncStatus();
  const [plan, setPlan] = useState<RenamePlan | null>(null);
  const [checking, setChecking] = useState(false);
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState(0);
  const [error, setError] = useState<string | null>(null);
  const [filter, setFilter] = useState<RenameStatus | 'all'>('rename');
  const stop = useRef(false);

  const check = async () => {
    setChecking(true);
    setError(null);
    try {
      const drive = await services.getDrive();
      const p = await planFolderRenames(drive, getConfig().baseFolder, await services.allFolderLabels());
      setPlan(p);
      setFilter(p.rows.some((r) => r.status === 'rename') ? 'rename' : 'all');
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setChecking(false);
    }
  };

  const todo = plan?.rows.filter((r) => r.status === 'rename') ?? [];

  const run = async () => {
    if (!plan || !todo.length) return;
    const ok = await confirm(
      `Rename ${todo.length} folder${todo.length === 1 ? '' : 's'}?`,
      'Folders are renamed in SharePoint, with all their files inside. Nothing is moved or deleted. Links to the old folder paths (bookmarks, flows) stop working; links shared from SharePoint keep working.',
      'Rename',
    );
    if (!ok) return;
    setRunning(true);
    setProgress(0);
    stop.current = false;
    try {
      const drive = await services.getDrive();
      let rows = plan.rows;
      let n = 0;
      for (const row of todo) {
        if (stop.current) break;
        const res: RenameRow = await applyFolderRename(drive, plan.base, row);
        await services.logActivity({
          level: res.status === 'failed' ? 'error' : 'info',
          action: res.status === 'failed' ? 'Folder rename failed' : 'Folder renamed',
          po: `Folder ${row.folder}`,
          details: `${row.current.join(', ')} → ${res.target}${res.note ? ` · ${res.note}` : ''}`,
        });
        rows = rows.map((r) => (r.folder === row.folder ? res : r));
        setPlan({ ...plan, rows });
        setProgress(++n);
      }
      services.uploads.forgetResolved();
      const done = rows.filter((r) => r.status === 'done').length;
      const failed = rows.filter((r) => r.status === 'failed').length;
      setFilter(failed ? 'failed' : 'done');
      notify('Rename finished', `${done} renamed${failed ? `, ${failed} failed (see the list)` : ''}${stop.current ? '. Stopped before the end.' : '.'}`);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setRunning(false);
    }
  };

  const counts = (s: RenameStatus) => plan?.rows.filter((r) => r.status === s).length ?? 0;
  const shown = plan ? (filter === 'all' ? plan.rows : plan.rows.filter((r) => r.status === filter)) : [];
  const statuses: RenameStatus[] = ['rename', 'done', 'failed', 'ok', 'missing', 'duplicate', 'taken'];

  const header = (
    <View style={{ padding: spacing.lg, maxWidth: 1000, width: '100%', alignSelf: 'center' }}>
      <Card>
        <Txt size={16} weight="700">
          Rename document folders
        </Txt>
        <Txt style={{ marginTop: 4 }}>
          New name: <Txt weight="700">Folder # Customer First-line product</Txt>, for example “922 Rigen Pharma Paracetamol 500mg”.
        </Txt>
        <Txt size={13} muted style={{ marginTop: 6 }}>
          1. Check reads the library and lists every change. Nothing changes yet. 2. Review the list (download it if you like). 3. Rename. Only renames: files stay in
          their folders; nothing is moved or deleted. Folders with two or more versions for the same Folder #, or whose new name is already used, are skipped.
        </Txt>
        {!status.online ? <Banner tone="warning" text="You are offline. Connect to check the folders." /> : null}
        {error ? <Banner tone="danger" text={error} /> : null}
        <View style={{ flexDirection: 'row', gap: spacing.sm, marginTop: spacing.md, flexWrap: 'wrap' }}>
          <Button title={checking ? 'Checking…' : plan ? 'Check again' : '1. Check folders'} onPress={check} disabled={checking || running || !status.online} />
          {plan ? (
            <Button
              kind="secondary"
              title="Download list (CSV)"
              onPress={() => exportCsv(`Folder rename plan ${new Date().toISOString().slice(0, 10)}.csv`, renamePlanCsv(plan)).catch((e: unknown) => notify('Download failed', String(e)))}
            />
          ) : null}
          {plan && todo.length && !running ? <Button kind="danger" title={`Rename ${todo.length} folder${todo.length === 1 ? '' : 's'}`} onPress={run} /> : null}
          {running ? <Button kind="ghost" title={`Stop (${progress} of ${todo.length + progress})`} onPress={() => (stop.current = true)} /> : null}
        </View>
        {plan ? (
          <View style={{ flexDirection: 'row', flexWrap: 'wrap', gap: spacing.xs, marginTop: spacing.md }}>
            <Chip label={`All (${plan.rows.length})`} active={filter === 'all'} onPress={() => setFilter('all')} />
            {statuses
              .filter((s) => counts(s))
              .map((s) => (
                <Chip key={s} label={`${LABEL[s].text} (${counts(s)})`} active={filter === s} onPress={() => setFilter(s)} />
              ))}
          </View>
        ) : null}
        {plan?.unmatched.length ? (
          <Txt size={12} muted style={{ marginTop: spacing.sm }}>
            {plan.unmatched.length} other folder{plan.unmatched.length === 1 ? '' : 's'} in the library match no Folder # and are left alone (listed in the CSV).
          </Txt>
        ) : null}
      </Card>
      {plan ? (
        <View style={[s.row, s.head, { backgroundColor: t.chip, borderColor: t.border }]}>
          <Txt size={12} weight="800" muted style={s.cFolder}>
            FOLDER #
          </Txt>
          <Txt size={12} weight="800" muted style={s.cName}>
            NOW
          </Txt>
          <Txt size={12} weight="800" muted style={s.cName}>
            NEW NAME
          </Txt>
          <Txt size={12} weight="800" muted style={s.cStatus}>
            STATUS
          </Txt>
        </View>
      ) : null}
    </View>
  );

  return (
    <>
      <Stack.Screen options={{ title: 'Rename document folders' }} />
      <FlatList
        style={{ flex: 1, backgroundColor: t.bg }}
        data={shown}
        keyExtractor={(r) => r.folder}
        ListHeaderComponent={header}
        renderItem={({ item: r, index }) => (
          <View style={{ paddingHorizontal: spacing.lg, maxWidth: 1000, width: '100%', alignSelf: 'center' }}>
            <View style={[s.row, { borderColor: t.border, backgroundColor: index % 2 ? t.bg : t.card }]}>
              <Txt weight="700" style={s.cFolder}>
                {r.folder}
              </Txt>
              <Txt size={13} muted={!r.current.length} style={s.cName}>
                {r.current.join('  |  ') || '—'}
              </Txt>
              <Txt size={13} color={r.status === 'rename' ? t.primary : undefined} style={s.cName}>
                {r.target}
              </Txt>
              <View style={s.cStatus}>
                <Badge label={LABEL[r.status].text} tone={LABEL[r.status].tone} />
                {r.note ? (
                  <Txt size={11} muted>
                    {r.note}
                  </Txt>
                ) : null}
              </View>
            </View>
          </View>
        )}
        ListEmptyComponent={
          plan ? (
            <Txt muted style={{ textAlign: 'center', padding: spacing.lg }}>
              Nothing in this group.
            </Txt>
          ) : undefined
        }
        contentContainerStyle={{ paddingBottom: spacing.xl * 2 }}
      />
    </>
  );
}

const s = StyleSheet.create({
  row: { flexDirection: 'row', alignItems: 'center', gap: spacing.sm, paddingHorizontal: spacing.md, paddingVertical: 8, borderBottomWidth: StyleSheet.hairlineWidth },
  head: { marginTop: spacing.md, borderTopLeftRadius: 8, borderTopRightRadius: 8 },
  cFolder: { width: 70 },
  cName: { flex: 1 },
  cStatus: { width: 150, gap: 2 },
});
