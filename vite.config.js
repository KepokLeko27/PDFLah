// Two flavours of the app:
//   lite (default)      `npm run dev` / `npm run build`         -> no Office tools, small enough for Vercel free
//   full (Office tools) `npm run dev:full` / `npm run build:full` -> VITE_ENABLE_OFFICE=true (from .env.full)
import fs from 'node:fs';
import path from 'node:path';
import { loadEnv } from 'vite';

const root = import.meta.dirname;
const OFFICE_DIR = path.join(root, 'office-assets'); // filled by `node scripts/copy-assets.mjs --office`

// COOP + COEP make the page "cross-origin isolated", which LibreOffice WASM needs for
// SharedArrayBuffer (threads). Production headers live in vercel.json.
const coi = {
  'Cross-Origin-Opener-Policy': 'same-origin',
  'Cross-Origin-Embedder-Policy': 'require-corp',
};

// `vite preview` serves the production build, so apply the exact per-path header rules from
// vercel.json there too (incl. the CSPs). Dev gets no CSP: Vite's dev server needs
// websockets and inline scripts for hot reload.
const rules = JSON.parse(fs.readFileSync(path.join(root, 'vercel.json'), 'utf8')).headers.map((r) => ({
  re: new RegExp(`^${r.source}$`),
  headers: r.headers,
}));
const productionHeaders = {
  name: 'production-headers',
  configurePreviewServer(server) {
    server.middlewares.use((req, res, next) => {
      const p = new URL(req.url, 'http://x').pathname;
      for (const r of rules) if (r.re.test(p)) for (const h of r.headers) res.setHeader(h.key, h.value);
      next();
    });
  },
};

// Keeps exactly one of the two HTML blocks in index.html:
//   <!-- office:full --> … <!-- /office:full -->   (Office card)
//   <!-- office:lite --> … <!-- /office:lite -->   (note shown in the hosted version)
function officeHtml(enabled) {
  const drop = enabled ? 'lite' : 'full';
  return {
    name: 'office-html',
    transformIndexHtml(html) {
      return html.replace(new RegExp(`<!-- office:${drop} -->[\\s\\S]*?<!-- /office:${drop} -->`, 'g'), '');
    },
  };
}

// Serves (dev) or copies (build) office-assets/{wasm,dist} only when Office is enabled.
// That's why the engine is not in public/: everything in public/ always ends up in the build.
function officeAssets(enabled) {
  const MIME = { '.js': 'text/javascript', '.wasm': 'application/wasm', '.data': 'application/octet-stream' };
  let outDir;
  const requireAssets = () => {
    if (!fs.existsSync(path.join(OFFICE_DIR, 'wasm', 'soffice.wasm'))) {
      throw new Error('office-assets/ is missing: run `npm run copy-wasm` (build:full and dev:full do this for you).');
    }
  };
  return {
    name: 'office-assets',
    configResolved(c) { outDir = path.resolve(c.root, c.build.outDir); },
    configureServer(server) {
      if (!enabled) return;
      requireAssets();
      server.middlewares.use((req, res, next) => {
        const p = decodeURIComponent(new URL(req.url, 'http://x').pathname);
        if (!/^\/(wasm|dist)\//.test(p)) return next();
        const file = path.join(OFFICE_DIR, p);
        if (!file.startsWith(OFFICE_DIR + path.sep) || !fs.existsSync(file)) return next(); // no ../ escapes
        for (const [k, v] of Object.entries(coi)) res.setHeader(k, v); // workers need COEP too
        res.setHeader('Content-Type', MIME[path.extname(file)] || 'application/octet-stream');
        fs.createReadStream(file).pipe(res);
      });
    },
    writeBundle() {
      if (!enabled) return;
      requireAssets();
      for (const d of ['wasm', 'dist']) fs.cpSync(path.join(OFFICE_DIR, d), path.join(outDir, d), { recursive: true });
    },
  };
}

export default ({ mode }) => {
  const env = { ...loadEnv(mode, root, 'VITE_'), ...process.env };
  const office = env.VITE_ENABLE_OFFICE === 'true';
  return {
    define: { 'import.meta.env.VITE_ENABLE_OFFICE': JSON.stringify(office ? 'true' : 'false') },
    plugins: [productionHeaders, officeHtml(office), officeAssets(office)],
    server: { headers: coi },
    build: { chunkSizeWarningLimit: 1500 }, // pdf.js + fabric are big; that's expected
  };
};
