// APECHOMES Utility Bills Submission — Lightweight Progressive Web App Service Worker
// Strategy: Network-Only for live APIs / Google Sheets / Apps Script / ZIP downloads,
//           Network-First (with cache fallback) for same-origin app-shell files.
const CACHE_NAME = 'apechomes-utility-shell-v3.7.0-icon2';
const PRECACHE_ASSETS = [
  './manifest.webmanifest',
  './favicon.svg',
  './favicon.png',
  './apechomes-logo.png',
  './pwa-icon-192.png',
  './pwa-icon-512.png',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      Promise.allSettled(
        PRECACHE_ASSETS.map((url) =>
          fetch(url, { cache: 'no-cache' })
            .then((res) => (res && res.ok ? cache.put(url, res) : null))
            .catch(() => null)
        )
      )
    )
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches
      .keys()
      .then((keys) =>
        Promise.all(
          keys
            .filter((key) => key.startsWith('apechomes-utility-shell-') && key !== CACHE_NAME)
            .map((key) => caches.delete(key))
        )
      )
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (!req || req.method !== 'GET') return;

  const url = new URL(req.url);

  // Strictly Network-Only for cross-origin calls (Google Sheets, Apps Script, Drive, CDNs)
  if (url.origin !== self.location.origin) return;

  // Strictly Network-Only for Express API routes, Vite HMR/dev internals, and ZIP downloads
  if (
    url.pathname.startsWith('/api/') ||
    url.pathname.startsWith('/@') ||
    url.pathname.includes('/node_modules/') ||
    /\.zip$/i.test(url.pathname)
  ) {
    return;
  }

  // Network-First for navigations (index.html / SPA routes)
  if (req.mode === 'navigate') {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.ok && res.type === 'basic') {
            const copy = res.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, copy)).catch(() => {});
          }
          return res;
        })
        .catch(async () => {
          const cached = (await caches.match(req)) || (await caches.match('./')) || (await caches.match('./index.html'));
          if (cached) return cached;
          return new Response(
            '<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Offline — APECHOMES Utility Portal</title><style>body{font-family:system-ui,-apple-system,sans-serif;background:#121212;color:#f3f4f6;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;padding:24px;text-align:center}.card{max-width:420px;background:#1a1a1a;border:1px solid #2e2e2e;border-radius:16px;padding:28px}h1{font-size:18px;margin:0 0 10px}p{font-size:13px;color:#9ca3af;line-height:1.5;margin:0 0 18px}button{background:#2563eb;color:#fff;border:0;border-radius:10px;padding:10px 18px;font-weight:600;cursor:pointer}</style></head><body><div class="card"><h1>Internet Connection Required</h1><p>APECHOMES Utility Bills Submission syncs live records with Google Sheets. Please reconnect to the internet and try again.</p><button onclick="location.reload()">Retry Connection</button></div></body></html>',
            { status: 503, headers: { 'Content-Type': 'text/html; charset=utf-8' } }
          );
        })
    );
    return;
  }

  // Network-First with cache fallback for same-origin static assets (icons, manifest, JS, CSS)
  if (/\.(png|jpg|jpeg|svg|ico|webp|webmanifest|css|js)$/i.test(url.pathname)) {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.ok && res.type === 'basic') {
            const copy = res.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, copy)).catch(() => {});
          }
          return res;
        })
        .catch(() => caches.match(req))
    );
  }
});
