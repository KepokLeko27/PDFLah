// COOP + COEP make the page "cross-origin isolated", which LibreOffice WASM needs for
// SharedArrayBuffer (threads). Production headers live in vercel.json.
import fs from 'node:fs';

const coi = {
  'Cross-Origin-Opener-Policy': 'same-origin',
  'Cross-Origin-Embedder-Policy': 'require-corp',
};

// `vite preview` serves the production build, so apply the exact per-path header rules from
// vercel.json there too (incl. the CSPs). Dev gets no CSP: Vite's dev server needs
// websockets and inline scripts for hot reload.
const rules = JSON.parse(fs.readFileSync(new URL('./vercel.json', import.meta.url), 'utf8')).headers.map((r) => ({
  re: new RegExp(`^${r.source}$`),
  headers: r.headers,
}));

const productionHeaders = {
  name: 'production-headers',
  configurePreviewServer(server) {
    server.middlewares.use((req, res, next) => {
      const path = new URL(req.url, 'http://x').pathname;
      for (const r of rules) if (r.re.test(path)) for (const h of r.headers) res.setHeader(h.key, h.value);
      next();
    });
  },
};

export default {
  plugins: [productionHeaders],
  server: { headers: coi },
};
