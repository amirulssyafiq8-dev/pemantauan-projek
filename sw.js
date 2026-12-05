// Rangkaian dahulu; guna salinan simpanan bila luar talian. API Apps Script tidak disimpan.
const CACHE = 'pantau-v2';
const ASAS = ['./', 'index.html', 'kemaskini.html', 'data.json', 'pj.json', 'config.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'logo-selangor.png'];
self.addEventListener('install', (e) => { e.waitUntil(caches.open(CACHE).then((c) => c.addAll(ASAS)).then(() => self.skipWaiting())); });
self.addEventListener('activate', (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then((r) => { const c = r.clone(); caches.open(CACHE).then((x) => x.put(e.request, c)); return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true })));
});
