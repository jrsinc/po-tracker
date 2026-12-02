import type { GraphMailMessage } from '../alerts/sender';
import { GraphError, type GraphHttp } from './http';

/** Delegated permission for sending email as the signed-in user. */
export const MAIL_SEND_SCOPE = 'Mail.Send';

/** The signed-in user has not allowed the app to send email yet (or an admin blocked it). */
export class MailPermissionError extends Error {
  constructor() {
    super('The app is not allowed to send email from your mailbox yet.');
    this.name = 'MailPermissionError';
  }
}

/** Graph refuses one sendMail request larger than about 4 MB. */
export const MAX_MAIL_BYTES = 3_500_000;

/** Sends from the signed-in user's own mailbox; the email is kept in their Sent Items. */
export async function sendMyMail(http: GraphHttp, message: GraphMailMessage): Promise<void> {
  try {
    await http.request('/me/sendMail', { method: 'POST', body: message, retries: 1 });
  } catch (e) {
    if (e instanceof GraphError && e.status === 403) throw new MailPermissionError();
    throw e;
  }
}

/** Delegated scopes ("scp" claim) in a Microsoft access token; [] when it cannot be read. */
export function tokenScopes(accessToken: string): string[] {
  const part = accessToken.split('.')[1];
  if (!part) return [];
  try {
    const b64 = part.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((part.length + 3) % 4);
    const bin = atob(b64);
    const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
    const claims = JSON.parse(new TextDecoder().decode(bytes)) as { scp?: unknown };
    return typeof claims.scp === 'string' ? claims.scp.split(' ').filter(Boolean) : [];
  } catch {
    return [];
  }
}

export function canSendMail(accessToken: string): boolean {
  return tokenScopes(accessToken).some((s) => s.toLowerCase() === MAIL_SEND_SCOPE.toLowerCase());
}
