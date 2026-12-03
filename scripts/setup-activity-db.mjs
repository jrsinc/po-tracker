#!/usr/bin/env node
// One-time setup of the shared activity database (Cloudflare D1) for the website.
// Run from the project folder:  npm run activity:setup
// It creates the database (if missing) and writes wrangler.toml, so that
// `npx wrangler pages deploy dist` connects the website's /api/activity to it.
import { execSync } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { createInterface } from 'node:readline/promises';

const DB_NAME = 'po-tracker-activity';
const GUID = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i;
const rl = createInterface({ input: process.stdin, output: process.stdout });

const wrangler = (args, opts = {}) => execSync(`npx --yes wrangler ${args}`, { encoding: 'utf8', stdio: opts.show ? 'inherit' : 'pipe' });

function readEnvFile() {
  if (!existsSync('.env')) return {};
  const out = {};
  for (const line of readFileSync('.env', 'utf8').split(/\r?\n/)) {
    const m = /^\s*([A-Z0-9_]+)\s*=\s*(.*)\s*$/.exec(line);
    if (m) out[m[1]] = m[2].replace(/^["']|["']$/g, '');
  }
  return out;
}

async function tenantGuid(value) {
  if (GUID.test(value) && value.length === 36) return value.toLowerCase();
  // A domain: ask Microsoft for its tenant id.
  const res = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(value)}/v2.0/.well-known/openid-configuration`);
  if (!res.ok) throw new Error(`Could not find the tenant "${value}".`);
  const issuer = (await res.json()).issuer ?? '';
  const id = GUID.exec(issuer)?.[0];
  if (!id) throw new Error(`Could not read the tenant id for "${value}".`);
  return id.toLowerCase();
}

async function main() {
  console.log('Shared activity database setup\n');

  try {
    if (/not authenticated/i.test(wrangler('whoami'))) throw new Error();
  } catch {
    console.log('First sign in to Cloudflare:  npx wrangler login\nThen run this again.');
    process.exit(1);
  }

  console.log('Your Cloudflare Pages projects:');
  try {
    wrangler('pages project list', { show: true });
  } catch {
    /* listing is only a help */
  }
  const project = (await rl.question('\nName of the PO Tracker website project (as listed above): ')).trim();
  if (!project) throw new Error('A project name is needed.');

  const env = readEnvFile();
  let tenant = env.EXPO_PUBLIC_TENANT_ID ?? '';
  if (!tenant) tenant = (await rl.question('Microsoft tenant id or domain (EXPO_PUBLIC_TENANT_ID): ')).trim();
  const tenantId = await tenantGuid(tenant);

  let dbId = null;
  try {
    const list = JSON.parse(wrangler('d1 list --json'));
    dbId = list.find((d) => d.name === DB_NAME)?.uuid ?? null;
  } catch {
    /* fall through to create */
  }
  if (dbId) {
    console.log(`\nUsing the existing database "${DB_NAME}".`);
  } else {
    console.log(`\nCreating the database "${DB_NAME}"…`);
    const out = wrangler(`d1 create ${DB_NAME}`);
    dbId = GUID.exec(out)?.[0];
    if (!dbId) throw new Error(`Could not read the new database id from:\n${out}`);
  }

  writeFileSync(
    'wrangler.toml',
    `# Website (Cloudflare Pages) + shared activity database. Written by npm run activity:setup.
name = "${project}"
pages_build_output_dir = "dist"
compatibility_date = "2025-11-01"

[vars]
# Only people signed in to this Microsoft tenant can use /api/activity.
TENANT_ID = "${tenantId}"
# Optional: comma-separated emails allowed to READ the log (empty = everyone in the company).
READERS = ""

[[d1_databases]]
binding = "DB"
database_name = "${DB_NAME}"
database_id = "${dbId}"
`,
  );
  console.log('\nDone. wrangler.toml is written. Now build and deploy the website:\n  npm run export:web\n  npx wrangler pages deploy dist');
}

main()
  .catch((e) => {
    console.error(`\nSetup failed: ${e instanceof Error ? e.message : e}`);
    process.exitCode = 1;
  })
  .finally(() => rl.close());
