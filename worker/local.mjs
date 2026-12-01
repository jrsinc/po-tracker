// Runs the email alert sender once on this PC (free alternative to the Cloudflare Worker).
// Build first:  npx wrangler deploy --dry-run --outdir dist      (inside this folder)
// Settings:     local.env next to this file (see docs/EMAIL_ALERTS.md)
// Schedule:     Windows Task Scheduler, every hour:  node "<this folder>\local.mjs"
import { readFileSync } from 'node:fs';
import { hostname } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const REQUIRED = ['TENANT_ID', 'CLIENT_ID', 'CLIENT_SECRET', 'SP_HOST', 'SP_SITE_PATH', 'SP_LIST_NAME', 'SENDER'];

function readEnv(file) {
  const env = {};
  for (const line of readFileSync(file, 'utf8').split(/\r?\n/)) {
    const m = /^\s*([A-Z_]+)\s*=\s*(.*?)\s*$/.exec(line);
    if (m) env[m[1]] = m[2].replace(/^"(.*)"$/, '$1');
  }
  return env;
}

let env;
try {
  env = readEnv(join(here, 'local.env'));
} catch {
  console.error(`Missing ${join(here, 'local.env')}. See docs/EMAIL_ALERTS.md.`);
  process.exit(1);
}
const missing = REQUIRED.filter((k) => !env[k] || env[k].startsWith('REPLACE'));
if (missing.length) {
  console.error(`Fill in these settings in local.env: ${missing.join(', ')}`);
  process.exit(1);
}

const forceId = process.argv[2]; // optional: alert id to send now
try {
  const { run } = await import(pathToFileURL(join(here, 'dist', 'index.js')).href);
  env.RUNNER_NAME = env.RUNNER_NAME || hostname();
  const lines = await run(env, forceId);
  console.log(`${new Date().toISOString()}  ${lines.join('\n')}`);
} catch (e) {
  console.error(`${new Date().toISOString()}  Error: ${e instanceof Error ? e.message : String(e)}`);
  process.exit(1);
}
