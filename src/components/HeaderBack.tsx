import { Ionicons } from '@expo/vector-icons';
import { useGlobalSearchParams, useRouter, type Href } from 'expo-router';
import { Pressable } from 'react-native';
import { useTheme } from './theme';
import { Txt } from './ui';

/**
 * Back button for inner screens. Goes back when there is history; otherwise (a reloaded or
 * directly opened page on the web, or after a screen replaced itself) goes to `fallback`.
 */
export function HeaderBack({ fallback, close }: { fallback: Href | ((params: Record<string, string | string[]>) => Href); close?: boolean }) {
  const t = useTheme();
  const router = useRouter();
  const params = useGlobalSearchParams();
  const onPress = () => {
    if (router.canGoBack()) router.back();
    else router.replace(typeof fallback === 'function' ? fallback(params as Record<string, string | string[]>) : fallback);
  };
  return (
    <Pressable
      onPress={onPress}
      accessibilityRole="button"
      accessibilityLabel={close ? 'Close' : 'Back'}
      hitSlop={10}
      style={({ pressed }) => ({ flexDirection: 'row', alignItems: 'center', gap: 2, paddingHorizontal: 8, paddingVertical: 4, opacity: pressed ? 0.6 : 1 })}
    >
      <Ionicons name={close ? 'close' : 'chevron-back'} size={22} color={t.primary} />
      <Txt size={15} color={t.primary}>
        {close ? 'Close' : 'Back'}
      </Txt>
    </Pressable>
  );
}
