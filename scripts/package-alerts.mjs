// Builds the email alert sender and packs it for the production PC:
//   npm run alerts:package   ->   worker/package/PO-Tracker-Alerts.zip
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, rmSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const worker = join(root, 'worker');
const out = join(worker, 'package');
const folder = join(out, 'PO-Tracker-Alerts');
const npx = process.platform === 'win32' ? 'npx.cmd' : 'npx';

console.log('Building the sender...');
rmSync(join(worker, 'dist'), { recursive: true, force: true });
execFileSync(process.platform === 'win32' ? 'cmd.exe' : npx, [...(process.platform === 'win32' ? ['/c', npx] : []), '--yes', 'wrangler@4', 'deploy', '--dry-run', '--outdir', 'dist'], { cwd: worker, stdio: 'ignore' });
if (!existsSync(join(worker, 'dist', 'index.js'))) throw new Error('Build failed: worker/dist/index.js missing');

rmSync(out, { recursive: true, force: true });
mkdirSync(join(folder, 'dist'), { recursive: true });
copyFileSync(join(worker, 'dist', 'index.js'), join(folder, 'dist', 'index.js'));
for (const f of ['local.mjs', 'local.env.example', 'install-alerts-task.ps1', 'README-PRODUCTION-PC.txt']) copyFileSync(join(worker, f), join(folder, f));

const zip = join(out, 'PO-Tracker-Alerts.zip');
// Windows 10+ tar.exe writes zip files and copes with long paths (Compress-Archive does not).
execFileSync('tar', ['-a', '-c', '-f', 'PO-Tracker-Alerts.zip', 'PO-Tracker-Alerts'], { cwd: out, stdio: 'inherit' });
console.log(`Package: ${zip}`);
