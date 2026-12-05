// Copies runtime files from node_modules so they're served from our own origin (no CDN).
//   node scripts/copy-assets.mjs           -> pdf.js files + service worker into public/
//   node scripts/copy-assets.mjs --office  -> also the LibreOffice engine into office-assets/
// office-assets/ is NOT public/: Vite only serves/copies it when VITE_ENABLE_OFFICE=true
// (see vite.config.js), so the lite build for Vercel never contains the ~240 MB engine.
// Files that are already up to date are skipped. Safe to run again any time.
import fs from 'node:fs';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..');
const nm = (...p) => path.join(root, 'node_modules', ...p);
const pub = (...p) => path.join(root, 'public', ...p);
const office = (...p) => path.join(root, 'office-assets', ...p);
const rel = (p) => path.relative(root, p);
const withOffice = process.argv.includes('--office');

// Older versions copied the engine into public/, where every build would include it. Remove those.
for (const old of ['wasm', 'dist']) fs.rmSync(pub(old), { recursive: true, force: true });

function copyFile(src, dest) {
  if (!fs.existsSync(src)) throw new Error(`Missing ${rel(src)}. Did you run npm install?`);
  const s = fs.statSync(src);
  const d = fs.existsSync(dest) ? fs.statSync(dest) : null;
  if (d && d.size === s.size && d.mtimeMs >= s.mtimeMs) return false; // up to date
  fs.mkdirSync(path.dirname(dest), { recursive: true });
  fs.copyFileSync(src, dest);
  return true;
}

function copyDir(src, dest, keep = () => true) {
  if (!fs.existsSync(src)) throw new Error(`Missing ${rel(src)}. Did you run npm install?`);
  let n = 0;
  for (const name of fs.readdirSync(src)) {
    const from = path.join(src, name);
    if (fs.statSync(from).isDirectory() || !keep(name)) continue;
    if (copyFile(from, path.join(dest, name))) n++;
  }
  console.log(`${rel(src)} -> ${rel(dest)} (${n ? `${n} file(s) updated` : 'up to date'})`);
}

// pdf.js: standard fonts, CJK cmaps, image-decoder wasm, ICC profiles.
// quickjs-eval is pdf.js's sandbox for PDF JavaScript, which we never enable, so skip it.
copyDir(nm('pdfjs-dist', 'standard_fonts'), pub('pdfjs', 'standard_fonts'));
copyDir(nm('pdfjs-dist', 'cmaps'), pub('pdfjs', 'cmaps'));
copyDir(nm('pdfjs-dist', 'iccs'), pub('pdfjs', 'iccs'));
copyDir(nm('pdfjs-dist', 'wasm'), pub('pdfjs', 'wasm'), (f) => !f.startsWith('quickjs'));

// LibreOffice WASM engine (Office <-> PDF). Only the browser files: skip the Node .cjs loaders.
const lo = (...p) => nm('@matbee', 'libreoffice-converter', ...p);
if (withOffice) {
  copyDir(lo('wasm'), office('wasm'), (f) => ['soffice.js', 'soffice.wasm', 'soffice.data', 'soffice.worker.js'].includes(f));
  copyDir(lo('dist'), office('dist'), (f) => f === 'browser.worker.global.js');
}

// Service worker, stamped with the engine version so a new engine replaces the cached one.
const loVersion = JSON.parse(fs.readFileSync(lo('package.json'), 'utf8')).version;
const sw = fs.readFileSync(path.join(root, 'scripts', 'sw.template.js'), 'utf8').replace('__ENGINE_VERSION__', loVersion);
fs.writeFileSync(pub('sw.js'), sw);
console.log(`scripts/sw.template.js -> public/sw.js (engine ${loVersion})`);
