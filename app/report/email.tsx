import { Stack, useLocalSearchParams, useRouter } from 'expo-router';
import { useEffect, useMemo, useState } from 'react';
import { ScrollView, StyleSheet, TextInput, View } from 'react-native';
import { cleanEmails } from '../../src/alerts/alerts';
import { prepareConsent, requestConsent, tokenManager } from '../../src/auth/authService';
import { AuthCancelledError } from '../../src/auth/types';
import { notify } from '../../src/components/confirm';
import { spacing, useTheme } from '../../src/components/theme';
import { Banner, Button, Card, Chip, EmptyState, LoadingState, Txt } from '../../src/components/ui';
import type { LocalItem } from '../../src/db/repositories/items';
import type { Person } from '../../src/db/repositories/misc';
import { useAsync, useDataVersion, useServices } from '../../src/hooks/services';
import { canSendMail, MAIL_SEND_SCOPE, MailPermissionError, MAX_MAIL_BYTES, sendMyMail } from '../../src/graph/mail';
import { defaultSubject, EMAIL_TABLE_MAX_LINES, emailProblems, reportEmail } from '../../src/reports/reportEmail';
import { describeReport, groupReport, runReport, type Report } from '../../src/reports/reports';
import { previewHtml } from '../../src/reports/saveFile';
import { useReports } from '../../src/reports/useReports';

const errText = (e: unknown) => (e instanceof Error ? e.message : String(e));

/** Email a report (or one account manager's part of it) from the signed-in user's mailbox. */
export default function EmailReport() {
  const { id, group } = useLocalSearchParams<{ id: string; group?: string }>();
  const services = useServices();
  const version = useDataVersion();
  const { schemaState, builtIns, custom, loading } = useReports();
  const items = useAsync(() => services.store.items.query({}), [services, version]);
  const people = useAsync(() => services.store.people.all(), [services]);
  const me = useAsync(() => services.me(), [services]);

  const report = builtIns.find((r) => r.id === id) ?? custom.find((r) => r.id === id);
  const schema = schemaState.data?.schema;
  const ctx = schemaState.data?.ctx;
  const all = useMemo(() => (report && schema && ctx && items.data ? runReport(items.data, report, schema, ctx) : null), [report, schema, ctx, items.data]);

  if ((loading || items.loading || people.loading || me.loading) && !all) return <LoadingState />;
  if (!report || !schema || !ctx || !all) return <EmptyState title="Report not found" message="Go back to Reports and open it again." />;

  const groups = groupReport(all, report, schema, ctx);
  const rows = group ? (groups.find((g) => g.key === group)?.rows ?? []) : all;
  const shown: Report = group ? { ...report, name: `${report.name} - ${group}` } : report;
  const emailOf = (name: string) => people.data?.find((p) => p.name === name)?.email ?? null;
  // Sending one account manager's lines: suggest them as the recipient.
  const groupEmail = group ? emailOf(group) : undefined;
  // Grouped by a person column (e.g. Account Manager): each person can get their own lines.
  const personGroup = !group && report.groupBy && schema.byName[report.groupBy]?.kind === 'person';
  const parts: Part[] | null = personGroup ? groups.map((g) => ({ title: g.title, email: emailOf(g.title), rows: g.rows })) : null;
  const summary = describeReport(report, schema, ctx);
  return (
    <Form
      key={`${id}:${group ?? ''}`}
      report={shown}
      rows={rows}
      summary={summary}
      parts={parts}
      people={people.data ?? []}
      meName={me.data?.displayName}
      meLogin={me.data?.mail ?? me.data?.userPrincipalName}
      startTo={groupEmail ?? ''}
      build={(email, part) =>
        part
          ? reportEmail({ rows: part.rows, report: { ...report, name: `${report.name} - ${part.title}` }, schema, ctx, summary, email, senderName: me.data?.displayName })
          : reportEmail({ rows, report: shown, schema, ctx, summary, email, senderName: me.data?.displayName })
      }
    />
  );
}

type Perm = 'checking' | 'ok' | 'missing';
type Part = { title: string; email: string | null; rows: LocalItem[] };
type EmailOpts = Parameters<typeof reportEmail>[0]['email'];

function Form(props: {
  report: Report;
  rows: unknown[];
  summary: string;
  /** One part per account manager, when the report is grouped by a person column. */
  parts: Part[] | null;
  people: Person[];
  meName?: string;
  meLogin?: string;
  startTo: string;
  build: (email: EmailOpts, part?: Part) => ReturnType<typeof reportEmail>;
}) {
  const t = useTheme();
  const router = useRouter();
  const services = useServices();
  const [to, setTo] = useState(props.startTo);
  const [cc, setCc] = useState('');
  const [subject, setSubject] = useState(() => defaultSubject(props.report));
  const [message, setMessage] = useState('');
  const n = props.rows.length;
  const [includeTable, setIncludeTable] = useState(n <= EMAIL_TABLE_MAX_LINES);
  const [attachExcel, setAttachExcel] = useState(true);
  const [focus, setFocus] = useState<'to' | 'cc' | null>(null);
  const [errors, setErrors] = useState<string[]>([]);
  const [busy, setBusy] = useState(false);
  const [perm, setPerm] = useState<Perm>('checking');
  const [each, setEach] = useState(false);
  const reachable = (props.parts ?? []).filter((p) => p.email);
  const unreachable = (props.parts ?? []).filter((p) => !p.email);

  // Does the current sign-in already allow sending email? If not, get the one-time request ready
  // (on the web the pop-up has to open straight from the button press).
  useEffect(() => {
    let live = true;
    tokenManager
      .getAccessToken()
      .then((tok) => {
        if (!live) return;
        const ok = canSendMail(tok);
        setPerm(ok ? 'ok' : 'missing');
        if (!ok) void prepareConsent([MAIL_SEND_SCOPE], props.meLogin).catch(() => undefined);
      })
      .catch(() => live && setPerm('missing'));
    return () => {
      live = false;
    };
  }, [props.meLogin]);

  const email = { to: cleanEmails(to), cc: cleanEmails(cc), subject, message, includeTable, attachExcel };

  const allow = async () => {
    setErrors([]);
    try {
      await requestConsent([MAIL_SEND_SCOPE], props.meLogin);
      const tok = await tokenManager.getAccessToken();
      if (canSendMail(tok)) setPerm('ok');
      else setErrors(['Microsoft did not give the permission. Your company admin may need to allow "Mail.Send" for PO Tracker in Microsoft Entra.']);
    } catch (e) {
      if (!(e instanceof AuthCancelledError)) setErrors([errText(e)]);
      void prepareConsent([MAIL_SEND_SCOPE], props.meLogin).catch(() => undefined);
    }
  };

  /** Each account manager's own email: their lines, greeted by first name. */
  const personEmail = (p: Part) =>
    props.build({ ...email, to: [p.email!], message: `Hi ${p.title.split(' ')[0]},${message.trim() ? `\n\n${message.trim()}` : ''}` }, p);

  const send = async () => {
    let problems: string[];
    if (each) {
      problems = emailProblems(to || 'skip@x.co', cc, { includeTable, attachExcel });
      if (!reachable.length && !email.to.length) problems.push('Nobody to send to: no account manager has an email address, and To is empty.');
    } else problems = emailProblems(to, cc, { includeTable, attachExcel });
    const mails = problems.length ? [] : [...(each ? reachable.map(personEmail) : []), ...(!each || email.to.length ? [props.build(email)] : [])];
    if (mails.some((m) => m.bytes > MAX_MAIL_BYTES)) problems.push('An email is too large to send (over about 3.5 MB). Turn off the table or the Excel file.');
    setErrors(problems);
    if (problems.length || !mails.length) return;
    setBusy(true);
    let sent = 0;
    const failed: string[] = [];
    try {
      for (const m of mails) {
        try {
          await sendMyMail(services.http, m.mail);
          sent++;
        } catch (e) {
          if (e instanceof MailPermissionError) throw e;
          failed.push(`${m.mail.message.toRecipients.map((r) => r.emailAddress.address).join(', ')}: ${errText(e)}`);
        }
      }
      if (failed.length) {
        setErrors([`${sent} of ${mails.length} email(s) sent. Not sent:`, ...failed]);
      } else {
        await services.logActivity({
          action: 'Report emailed',
          po: props.report.name,
          details: mails.map((m) => [...m.mail.message.toRecipients, ...(m.mail.message.ccRecipients ?? [])].map((r) => r.emailAddress.address).join(', ')).join(' | '),
        });
        notify('Email sent', `${sent === 1 ? '1 email' : `${sent} emails`} sent. Copies are in your Outlook Sent Items.`);
        router.back();
      }
    } catch (e) {
      if (e instanceof MailPermissionError) {
        setPerm('missing');
        void prepareConsent([MAIL_SEND_SCOPE], props.meLogin).catch(() => undefined);
        setErrors(['Sending was refused. Tap "Allow sending email" and approve, then send again.']);
      } else setErrors([`Not sent: ${errText(e)}`]);
    } finally {
      setBusy(false);
    }
  };

  const preview = async () => {
    try {
      const first = each ? reachable[0] : undefined;
      await previewHtml((first ? personEmail(first) : props.build(email)).html, subject);
    } catch (e) {
      notify('Preview failed', errText(e));
    }
  };

  // People from the site whose name or email matches the last thing typed in To/CC.
  const text = focus === 'cc' ? cc : to;
  const lastWord = (text.split(/[,;]/).pop() ?? '').trim().toLowerCase();
  const chosen = new Set(cleanEmails(`${to},${cc}`));
  const suggestions =
    focus && lastWord.length >= 2
      ? props.people.filter((p) => p.email && !chosen.has(p.email.toLowerCase()) && (p.name.toLowerCase().includes(lastWord) || p.email.toLowerCase().includes(lastWord))).slice(0, 6)
      : [];
  const pick = (p: Person) => {
    const set = focus === 'cc' ? setCc : setTo;
    const parts = text.split(/[,;]/);
    parts.pop();
    set([...parts.map((x) => x.trim()).filter(Boolean), p.email!].join(', ') + ', ');
  };

  const input = [s.input, { color: t.text, borderColor: t.border, backgroundColor: t.inputBg }];
  const label = (txt: string) => (
    <Txt size={13} weight="600" muted style={{ marginBottom: 6, marginTop: spacing.md }}>
      {txt}
    </Txt>
  );

  return (
    <>
      <Stack.Screen options={{ title: 'Email report' }} />
      <ScrollView style={{ flex: 1, backgroundColor: t.bg }} contentContainerStyle={s.page} keyboardShouldPersistTaps="handled">
        {errors.map((e) => (
          <Banner key={e} tone="danger" text={e} />
        ))}
        {perm === 'missing' ? (
          <Banner
            tone="warning"
            text="To send email, PO Tracker needs your OK once to send mail from your Microsoft mailbox. A Microsoft window opens; approve it and come back here."
            action={<Button compact title="Allow sending email" onPress={allow} />}
          />
        ) : null}

        <Card>
          <Txt size={16} weight="700">
            {props.report.name}
          </Txt>
          <Txt size={13} muted style={{ marginTop: 2 }}>
            {n} line{n === 1 ? '' : 's'}
            {props.summary ? ` · ${props.summary}` : ''}
          </Txt>
          <Txt size={12} muted style={{ marginTop: 6 }}>
            Sent from your own mailbox{props.meLogin ? ` (${props.meLogin})` : ''}. A copy stays in your Sent Items.
          </Txt>
        </Card>

        {props.parts ? (
          <Card>
            <Txt size={13} weight="600" muted style={{ marginBottom: 6 }}>
              Send to
            </Txt>
            <View style={{ flexDirection: 'row', flexWrap: 'wrap', gap: spacing.sm }}>
              <Chip label="Each account manager: their own lines" active={each} onPress={() => setEach(true)} />
              <Chip label="Everything to the addresses below" active={!each} onPress={() => setEach(false)} />
            </View>
            {each ? (
              <View style={{ marginTop: spacing.sm }}>
                {reachable.map((p) => (
                  <Txt key={p.title} size={13} style={{ marginTop: 2 }}>
                    {p.title} · {p.email} · {p.rows.length} line{p.rows.length === 1 ? '' : 's'}
                  </Txt>
                ))}
                {unreachable.map((p) => (
                  <Txt key={p.title} size={13} color={t.warning} style={{ marginTop: 2 }}>
                    {p.title}: {p.rows.length} line{p.rows.length === 1 ? '' : 's'}, no email address (not sent)
                  </Txt>
                ))}
              </View>
            ) : null}
          </Card>
        ) : null}

        <Card>
          <Txt size={13} weight="600" muted style={{ marginBottom: 6 }}>
            {each ? 'Also send the full report to (optional)' : 'To *'}
          </Txt>
          <TextInput
            value={to}
            onChangeText={setTo}
            onFocus={() => setFocus('to')}
            placeholder="Type a name or email; separate several with commas"
            placeholderTextColor={t.muted}
            style={input}
            autoCapitalize="none"
            keyboardType="email-address"
            accessibilityLabel="To"
          />
          {focus === 'to' && suggestions.length ? <Suggestions list={suggestions} onPick={pick} /> : null}
          {label(each ? 'CC on every email' : 'CC')}
          <TextInput
            value={cc}
            onChangeText={setCc}
            onFocus={() => setFocus('cc')}
            placeholder="Optional"
            placeholderTextColor={t.muted}
            style={input}
            autoCapitalize="none"
            keyboardType="email-address"
            accessibilityLabel="CC"
          />
          {focus === 'cc' && suggestions.length ? <Suggestions list={suggestions} onPick={pick} /> : null}
          {label('Subject')}
          <TextInput value={subject} onChangeText={setSubject} onFocus={() => setFocus(null)} style={input} accessibilityLabel="Subject" />
          {label('Message')}
          <TextInput
            value={message}
            onChangeText={setMessage}
            onFocus={() => setFocus(null)}
            placeholder="Optional, shown above the report"
            placeholderTextColor={t.muted}
            style={[input, { minHeight: 90, textAlignVertical: 'top' }]}
            multiline
            accessibilityLabel="Message"
          />
        </Card>

        <Card>
          <Txt size={13} weight="600" muted style={{ marginBottom: 6 }}>
            Include
          </Txt>
          <View style={{ flexDirection: 'row', flexWrap: 'wrap', gap: spacing.sm }}>
            <Chip label={`${includeTable ? '✓ ' : ''}Table in the email`} active={includeTable} onPress={() => setIncludeTable(!includeTable)} />
            <Chip label={`${attachExcel ? '✓ ' : ''}Excel file attached`} active={attachExcel} onPress={() => setAttachExcel(!attachExcel)} />
          </View>
          {includeTable && n > EMAIL_TABLE_MAX_LINES ? (
            <Txt size={12} color={t.warning} style={{ marginTop: 6 }}>
              {n} lines are too many for the email body; only the Excel file will have them.
            </Txt>
          ) : null}
        </Card>

        <View style={{ flexDirection: 'row', gap: spacing.sm, justifyContent: 'flex-end', marginTop: spacing.sm }}>
          <Button kind="ghost" title="Preview" onPress={preview} />
          <Button title={busy ? 'Sending…' : 'Send'} onPress={send} loading={busy} disabled={perm !== 'ok'} />
        </View>
      </ScrollView>
    </>
  );
}

function Suggestions({ list, onPick }: { list: Person[]; onPick: (p: Person) => void }) {
  const t = useTheme();
  return (
    <View style={[s.suggest, { borderColor: t.border, backgroundColor: t.card }]}>
      {list.map((p) => (
        <Button key={p.lookupId} compact kind="ghost" title={`${p.name} · ${p.email}`} onPress={() => onPick(p)} style={{ alignSelf: 'flex-start' }} />
      ))}
    </View>
  );
}

const s = StyleSheet.create({
  page: { padding: spacing.lg, maxWidth: 760, width: '100%', alignSelf: 'center', paddingBottom: 96 },
  input: { borderWidth: 1, borderRadius: 8, paddingHorizontal: 12, paddingVertical: 10, fontSize: 15 },
  suggest: { borderWidth: 1, borderRadius: 8, marginTop: 4, paddingVertical: 4 },
});
