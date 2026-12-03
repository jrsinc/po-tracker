import Constants from 'expo-constants';
import { Platform } from 'react-native';

/** "Web · Edge · app 1.0.0", "Android · app 1.0.0": helps tell an old version or browser apart. */
export function deviceLabel(): string {
  const version = Constants.expoConfig?.version ?? '?';
  if (Platform.OS !== 'web') return `${Platform.OS === 'ios' ? 'iPhone/iPad' : 'Android'} · app ${version}`;
  const ua = typeof navigator !== 'undefined' ? navigator.userAgent : '';
  const browser = /Edg\//.test(ua) ? 'Edge' : /Chrome\//.test(ua) ? 'Chrome' : /Firefox\//.test(ua) ? 'Firefox' : /Safari\//.test(ua) ? 'Safari' : 'browser';
  const os = /Windows/.test(ua) ? 'Windows' : /Mac OS X/.test(ua) ? (/iPhone|iPad/.test(ua) ? 'iOS' : 'Mac') : /Android/.test(ua) ? 'Android' : '';
  return `Web · ${browser}${os ? ` on ${os}` : ''} · app ${version}`;
}

export function personLabel(me: { displayName?: string; mail?: string | null; userPrincipalName?: string } | null): string | null {
  if (!me) return null;
  const email = me.mail ?? me.userPrincipalName ?? '';
  return `${me.displayName ?? email}${email && me.displayName ? ` <${email}>` : ''}` || null;
}
