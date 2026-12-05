// COOP + COEP make the page "cross-origin isolated", which LibreOffice WASM needs for
// SharedArrayBuffer (threads). Production gets the same headers from vercel.json.
// The CSP is only set in production (vercel.json): Vite's dev server needs websockets + inline scripts.
const coi = {
  'Cross-Origin-Opener-Policy': 'same-origin',
  'Cross-Origin-Embedder-Policy': 'require-corp',
};

export default {
  server: { headers: coi },
  preview: { headers: coi },
};
