// Service worker: makes the app work offline after the first visit.
// Generated into public/sw.js by scripts/copy-assets.mjs (do not edit public/sw.js).
// It only caches our own static files. It never sees user files: those are read
// with FileReader/arrayBuffer in the page and never fetched.
// The build (vite.config.js, sw-precache) fills in PRECACHE with every app file and gives APP_CACHE a
// name that changes with the file list, so each deploy gets a fresh, complete cache.
const APP_CACHE = 'localpdf-app-v1';
const ENGINE_CACHE = 'localpdf-engine-__ENGINE_VERSION__'; // new engine version -> fresh cache
const PRECACHE = [/*__PRECACHE__*/];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(APP_CACHE).then((c) => c.addAll(PRECACHE.length ? PRECACHE : ['./'])).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== APP_CACHE && k !== ENGINE_CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  );
});

// ignoreVary: the server may send "Vary: Origin"; module imports carry an Origin header but the precache
// requests made on install don't, so a strict match would miss. Our static files don't vary by origin.
const cacheable = (res) => res && res.status === 200 && res.type === 'basic';

self.addEventListener('fetch', (e) => {
  const req = e.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin || req.headers.has('range')) return;

  // Engine files (~240 MB): cache-first so they're downloaded once.
  if (/\/(wasm|dist)\//.test(url.pathname)) {
    e.respondWith(
      caches.open(ENGINE_CACHE).then(async (c) => {
        const hit = await c.match(req, { ignoreVary: true });
        if (hit) return hit;
        const res = await fetch(req);
        if (cacheable(res)) c.put(req, res.clone());
        return res;
      }),
    );
    return;
  }

  // Everything else: network-first (always fresh when online), cache as offline fallback.
  e.respondWith(
    caches.open(APP_CACHE).then(async (c) => {
      try {
        const res = await fetch(req);
        if (cacheable(res)) c.put(req, res.clone());
        return res;
      } catch (err) {
        const hit = (await c.match(req, { ignoreVary: true })) || (req.mode === 'navigate' && (await c.match('./')));
        if (hit) return hit;
        throw err;
      }
    }),
  );
});
