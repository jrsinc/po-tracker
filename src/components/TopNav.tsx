import { Ionicons } from '@expo/vector-icons';
import { usePathname, useRouter, type Href } from 'expo-router';
import type { ComponentProps } from 'react';
import { Pressable, ScrollView, StyleSheet, useWindowDimensions, View } from 'react-native';
import { useSyncStatus } from '../hooks/services';
import { spacing, useTheme } from './theme';
import { Txt } from './ui';

type Icon = ComponentProps<typeof Ionicons>['name'];

/** Main sections; `match` also covers the pages opened from that section (e.g. a report). */
const ITEMS: { href: Href; label: string; icon: Icon; match: RegExp }[] = [
  { href: '/', label: 'POs', icon: 'list', match: /^\/($|po\/)/ },
  { href: '/reports', label: 'Reports', icon: 'bar-chart-outline', match: /^\/report/ },
  { href: '/alerts', label: 'Alerts', icon: 'mail-outline', match: /^\/alert/ },
  { href: '/sync', label: 'Sync', icon: 'sync', match: /^\/(sync|conflict)/ },
  { href: '/settings', label: 'Settings', icon: 'settings-outline', match: /^\/(settings|tools)/ },
];

/**
 * Web: the main menu as a bar at the top of every page, including pages opened from a section
 * (a report, a PO, the alert editor). The phone apps keep the usual bottom tab bar.
 */
export function TopNav() {
  const t = useTheme();
  const router = useRouter();
  const path = usePathname();
  const { width } = useWindowDimensions();
  const narrow = width < 560;
  const st = useSyncStatus();
  const problems = st.conflicts + st.failedChanges + st.failedUploads + st.blockedUploads;
  const pending = st.pendingChanges + st.pendingUploads;

  return (
    <View style={[s.bar, { backgroundColor: t.card, borderColor: t.border }]} accessibilityRole="menubar">
      {!narrow ? (
        <View style={s.brand}>
          <Ionicons name="cube-outline" size={20} color={t.primary} />
          <Txt size={16} weight="800">
            PO Tracker
          </Txt>
        </View>
      ) : null}
      <ScrollView horizontal showsHorizontalScrollIndicator={false} contentContainerStyle={s.items}>
        {ITEMS.map((it) => {
          const active = it.match.test(path);
          const badge = it.label === 'Sync' ? problems || pending : 0;
          return (
            <Pressable
              key={it.label}
              onPress={() => router.navigate(it.href)}
              accessibilityRole="menuitem"
              accessibilityState={{ selected: active }}
              accessibilityLabel={`${it.label}${badge ? `, ${badge} ${problems ? 'problems' : 'pending'}` : ''}`}
              style={({ pressed, hovered }: { pressed: boolean; hovered?: boolean }) => [
                s.item,
                { backgroundColor: active ? t.chipActive : hovered ? t.chip : 'transparent', opacity: pressed ? 0.7 : 1 },
              ]}
            >
              <Ionicons name={it.icon} size={18} color={active ? t.primary : t.muted} />
              <Txt size={14} weight={active ? '700' : '500'} color={active ? t.primary : t.text}>
                {it.label}
              </Txt>
              {badge ? (
                <View style={[s.badge, { backgroundColor: problems ? t.danger : t.warning }]}>
                  <Txt size={11} weight="700" color="#FFFFFF">
                    {badge > 99 ? '99+' : badge}
                  </Txt>
                </View>
              ) : null}
            </Pressable>
          );
        })}
      </ScrollView>
    </View>
  );
}

const s = StyleSheet.create({
  bar: { flexDirection: 'row', alignItems: 'center', borderBottomWidth: 1, paddingHorizontal: spacing.md, minHeight: 52 },
  brand: { flexDirection: 'row', alignItems: 'center', gap: 6, marginRight: spacing.lg },
  items: { flexDirection: 'row', alignItems: 'center', gap: 4, paddingVertical: 6 },
  item: { flexDirection: 'row', alignItems: 'center', gap: 6, paddingHorizontal: 12, paddingVertical: 8, borderRadius: 8 },
  badge: { minWidth: 18, height: 18, borderRadius: 9, alignItems: 'center', justifyContent: 'center', paddingHorizontal: 4 },
});
