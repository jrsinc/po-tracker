// Runs after `expo export --platform web` (npm run export:web).
//
// Expo puts library assets (the icon fonts) under dist/assets/node_modules/...  Cloudflare Pages
// does not upload folders named node_modules, so on the live site every icon showed as an empty
// box. This moves them to dist/assets/vendor/ and updates the references in the built files.
import { existsSync, readdirSync, readFileSync, renameSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const dist = process.argv[2] || 'dist';
const from = join(dist, 'assets', 'node_modules');
const to = join(dist, 'assets', 'vendor');
if (!existsSync(from)) {
  console.log('fix-web-assets: nothing to move');
  process.exit(0);
}
if (existsSync(to)) throw new Error(`${to} already exists`);
renameSync(from, to);

let changed = 0;
const walk = (dir) => {
  for (const name of readdirSync(dir)) {
    const p = join(dir, name);
    if (statSync(p).isDirectory()) walk(p);
    else if (/\.(js|html|json|css|map)$/.test(name)) {
      const s = readFileSync(p, 'utf8');
      if (s.includes('assets/node_modules/')) {
        writeFileSync(p, s.split('assets/node_modules/').join('assets/vendor/'));
        changed++;
      }
    }
  }
};
walk(dist);
console.log(`fix-web-assets: moved icon fonts to assets/vendor, updated ${changed} file(s)`);
