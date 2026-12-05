// Copies runtime files from node_modules into public/ so they're served from our own origin
// (no CDN). Run automatically before `dev` and `build`; safe to run again any time.
import fs from 'node:fs';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..');
const nm = (...p) => path.join(root, 'node_modules', ...p);
const pub = (...p) => path.join(root, 'public', ...p);

function copyDir(src, dest, skip = () => false) {
  if (!fs.existsSync(src)) throw new Error(`Missing ${src}. Did you run npm install?`);
  fs.rmSync(dest, { recursive: true, force: true });
  fs.cpSync(src, dest, { recursive: true, filter: (f) => !skip(path.basename(f)) });
  console.log(`copied ${path.relative(root, src)} -> ${path.relative(root, dest)}`);
}

// pdf.js: standard fonts, CJK cmaps, image-decoder wasm, ICC profiles.
// quickjs-eval is pdf.js's sandbox for PDF JavaScript, which we never enable, so skip it.
copyDir(nm('pdfjs-dist', 'standard_fonts'), pub('pdfjs', 'standard_fonts'));
copyDir(nm('pdfjs-dist', 'cmaps'), pub('pdfjs', 'cmaps'));
copyDir(nm('pdfjs-dist', 'iccs'), pub('pdfjs', 'iccs'));
copyDir(nm('pdfjs-dist', 'wasm'), pub('pdfjs', 'wasm'), (f) => f.startsWith('quickjs'));
