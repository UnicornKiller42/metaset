// metaset service worker: keeps the app available offline. It caches only
// the app's own files; the documents you open never pass through here.
// Bump CACHE_VERSION whenever a precached file changes.

const CACHE_VERSION = 'v1';
const CACHE_NAME = `metaset-${CACHE_VERSION}`;

const PRECACHE = [
  './',
  'index.html',
  'style.css',
  'favicon.svg',
  'manifest.webmanifest',
  'src/app.js',
  'src/ui-model.js',
  'src/ui-formats.js',
  'src/presets.js',
  'src/verify.js',
  'src/pdf.js',
  'src/document.js',
  'src/objects.js',
  'src/text.js',
  'src/xmp.js',
  'src/inflate.js',
  'src/office.js',
  'src/zip.js',
];

self.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    // Add one by one so a single missing file can't block the rest.
    await Promise.allSettled(PRECACHE.map((path) => cache.add(new Request(path, { cache: 'reload' }))));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    const names = await caches.keys();
    await Promise.all(names.filter((n) => n.startsWith('metaset-') && n !== CACHE_NAME).map((n) => caches.delete(n)));
    await self.clients.claim();
  })());
});

// Stale-while-revalidate for same-origin GETs: answer from the cache at once,
// refresh it in the background, and fall back to the cache when offline.
self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    const cached = await cache.match(req, { ignoreSearch: true })
      || (req.mode === 'navigate' ? await cache.match('index.html') : undefined);
    const network = fetch(req).then((res) => {
      if (res && res.ok && res.type === 'basic') cache.put(req, res.clone());
      return res;
    }).catch(() => undefined);
    if (cached) {
      event.waitUntil(network);
      return cached;
    }
    const res = await network;
    return res || new Response('Offline, and this file is not cached yet.', { status: 503, headers: { 'Content-Type': 'text/plain' } });
  })());
});
