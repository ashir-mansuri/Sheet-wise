/* Service worker (sw.js): makes Sheetwise work offline once it has been opened online.
 * Own files: network first, so a new upload shows up at once; the cached copy is used when offline.
 * The pinned Chart.js file on the CDN: cache first, because its URL never changes.
 * Bump VERSION when you upload new files, so old caches are cleared.
 */
const VERSION = 'sheetwise-v3.3.0';
const OWN = [
  './', './index.html', './site.css', './site.js', './geist.woff2', './front-light.webp', './front-dark.webp', './front-phone-light.webp', './front-phone-dark.webp', './legal.html',
  './app.html', './styles.css', './manifest.json', './icon-192.png', './icon-512.png', './apple-touch-icon.png',
  './app.js', './engine.js', './grid.js', './grader.js', './strings.js', './regions.js', './datasets.js', './xlsx.js', './practice.js',
  './lessons-1.js', './lessons-2.js', './lessons-3.js', './lessons-4.js', './lessons-5.js',
  './story.js', './story-1.js', './story-2.js', './story-3.js', './story-4.js', './story-5.js',
];
const CDN = ['https://cdn.jsdelivr.net/npm/chart.js@4.6.3/dist/chart.umd.min.js'];

self.addEventListener('install', (e) => {
  e.waitUntil((async () => {
    const cache = await caches.open(VERSION);
    await cache.addAll(OWN);
    // CDN files are a bonus offline: a failure here must not stop the install.
    await Promise.all(CDN.map((u) => cache.add(new Request(u, { mode: 'cors' })).catch(() => {})));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', (e) => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== VERSION) await caches.delete(k);
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin === location.origin) e.respondWith(networkFirst(req));
  else if (url.hostname === 'cdn.jsdelivr.net' || url.hostname === 'cdnjs.cloudflare.com') e.respondWith(cacheFirst(req));
});

async function networkFirst(req) {
  const cache = await caches.open(VERSION);
  try {
    const res = await fetch(req);
    if (res.ok) cache.put(req, res.clone());
    return res;
  } catch {
    const hit = await cache.match(req, { ignoreSearch: true });
    if (hit) return hit;
    if (req.mode === 'navigate') return (await cache.match('./index.html')) || Response.error();
    return Response.error();
  }
}

async function cacheFirst(req) {
  const cache = await caches.open(VERSION);
  const hit = await cache.match(req);
  if (hit) return hit;
  try {
    const res = await fetch(req);
    if (res.ok || res.type === 'opaque') cache.put(req, res.clone());
    return res;
  } catch {
    return Response.error();
  }
}
