/* Service worker: maakt de app offline beschikbaar. Cachet alleen appcode, nooit je Excel. */
const CACHE = 'lifetracker-v4';
const FILES = ['./', 'index.html', 'css/app.css', 'js/app.js', 'js/intake.js', 'js/score.js', 'js/cockpit.js', 'templates/lifetracker_leeg.xlsx', 'js/xlsx-engine.js', 'js/model.js', 'js/store.js', 'vendor/jszip.min.js', 'manifest.webmanifest', 'icons/icon-180.png', 'icons/icon-192.png', 'icons/icon-512.png'];
self.addEventListener('install', (e) => { e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)).then(() => self.skipWaiting())); });
self.addEventListener('activate', (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((r) => r || fetch(e.request)));
});
