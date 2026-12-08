// Test runner.
//   npm test          -> builds the lite version, serves it with production headers, runs e2e + offline
//   npm run test:full -> builds the full version (Office), runs e2e + office + offline
//   both first run the quick logic tests (tests/tables.test.mjs, Node built-in runner)
//   add --no-build to test the existing dist/ (or dist-full/) without rebuilding
import { spawn, spawnSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { preview } from 'vite';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '..');
const FULL = process.argv.includes('--full');
const PORT = 4199;

// npm needs a shell on Windows (it's npm.cmd); node itself must not get one (its path has spaces).
const npm = (script) => spawnSync(`npm run ${script}`, { cwd: root, stdio: 'inherit', shell: true }).status;
// Tests run async: the preview server lives in this process, so we must not block its event loop.
const node = (args) => new Promise((resolve) => {
  spawn(process.execPath, args, { cwd: root, stdio: 'inherit' }).on('exit', (code) => resolve(code));
});

// Quick logic tests first (no build, no browser): a broken table finder fails in a second, not after the build.
console.log('\n=== unit tests (node --test) ===');
if (spawnSync(process.execPath, ['--test', path.join(here, 'tables.test.mjs')], { cwd: root, stdio: 'inherit' }).status !== 0) process.exit(1);

if (!process.argv.includes('--no-build')) {
  console.log(`\n=== Building ${FULL ? 'full (with Office)' : 'lite'} version ===`);
  if (npm(FULL ? 'build:full' : 'build') !== 0) process.exit(1);
}

// Serve the build with the same per-path headers + CSP as production (vite.config.js reads vercel.json).
const server = await preview({
  root,
  mode: FULL ? 'full' : 'production',
  build: { outDir: FULL ? 'dist-full' : 'dist' },
  preview: { port: PORT, strictPort: true },
  logLevel: 'warn',
});
const url = `http://localhost:${PORT}/`;

const suites = ['e2e.mjs', ...(FULL ? ['office.mjs'] : []), 'offline.mjs'];
const failed = [];
try {
  for (const s of suites) {
    console.log(`\n=== ${s} (${url}) ===`);
    if ((await node([path.join(here, s), url, ...(FULL ? ['--full'] : [])])) !== 0) failed.push(s);
  }
} finally {
  await server.close();
}

console.log(failed.length ? `\n✗ Failed: ${failed.join(', ')}` : `\n✓ All ${suites.length} test suites passed (${FULL ? 'full' : 'lite'})`);
process.exit(failed.length ? 1 : 0);
