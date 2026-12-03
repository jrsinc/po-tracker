/**
 * Cloudflare Pages Function: /api/activity (the shared activity database).
 * Deployed together with the website by `npx wrangler pages deploy dist`. Setup: docs/ACTIVITY_LOG.md.
 */
import { handleActivity, type ActivityEnv } from '../../src/server/activityHandler';

async function whoAmI(token: string) {
  const res = await fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName', {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!res.ok) return null;
  return (await res.json()) as { displayName?: string; mail?: string | null; userPrincipalName?: string };
}

export async function onRequest(context: { request: Request; env: ActivityEnv }): Promise<Response> {
  const { request, env } = context;
  try {
    let body: unknown;
    if (request.method === 'POST') {
      try {
        body = await request.json();
      } catch {
        return Response.json({ error: 'Invalid JSON.' }, { status: 400 });
      }
    }
    const res = await handleActivity(
      { method: request.method, authorization: request.headers.get('Authorization'), query: new URL(request.url).searchParams, body },
      env,
      { whoAmI, now: () => Date.now() },
    );
    return Response.json(res.body, { status: res.status, headers: { 'Cache-Control': 'no-store' } });
  } catch (e) {
    return Response.json({ error: e instanceof Error ? e.message : String(e) }, { status: 500 });
  }
}
