// metaset service worker: keeps the app available offline. It caches only
// the app's own files (and the sample files); the documents you open never
// pass through here. Bump CACHE_VERSION whenever a precached file changes.
//
// Network first: when online, every app file is fetched fresh (a cheap
// revalidation when nothing changed), so a new deploy shows on the next
// visit. The cache answers only when the network fails or is very slow.

const CACHE_VERSION = 'v207';
const CACHE_NAME = `metaset-${CACHE_VERSION}`;
const NETWORK_TIMEOUT_MS = 4000;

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
  'src/pdf-warnings.js',
  'src/image-meta.js',
  'src/document.js',
  'src/objects.js',
  'src/text.js',
  'src/xmp.js',
  'src/inflate.js',
  'src/office.js',
  'src/odf.js',
  'src/zip.js',
  'src/local-paths.js',
  'examples/jane-doe-cv.pdf',
  'examples/jane-doe-cover-letter.docx',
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

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    // Stored without the query, so ?sample=pdf and plain visits share one entry.
    const key = new URL(url.pathname, url.origin).href;
    const network = fetch(new Request(req.url, { cache: 'no-cache', credentials: 'same-origin' }))
      .then(async (res) => {
        if (res && res.ok && res.type === 'basic') await cache.put(key, res.clone());
        return res;
      })
      .catch(() => undefined);
    event.waitUntil(network);

    let timer;
    const slow = new Promise((resolve) => { timer = setTimeout(resolve, NETWORK_TIMEOUT_MS, 'slow'); });
    const first = await Promise.race([network, slow]);
    clearTimeout(timer);
    if (first && first !== 'slow') return first;

    // Offline, or the network is very slow: answer from the cache.
    const cached = (await cache.match(key))
      || (await cache.match(req, { ignoreSearch: true }))
      || (req.mode === 'navigate' ? await cache.match('index.html') : undefined);
    if (cached) return cached;
    const res = await network;
    return res || new Response('Offline, and this file is not cached yet.', { status: 503, headers: { 'Content-Type': 'text/plain' } });
  })());
});
