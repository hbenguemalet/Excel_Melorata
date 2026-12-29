// Réseau d'abord (pour recevoir les mises à jour), copie locale si pas de connexion.
const CACHE = 'mes-notes';
const FICHIERS = ['./', 'app.js', 'style.css', 'jsonp.html', 'manifest.webmanifest', 'icone-192.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FICHIERS)));
  self.skipWaiting();
});
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || !e.request.url.startsWith(self.registration.scope)) return;
  e.respondWith(fetch(e.request).then(r => {
    if (r.ok) { const copie = r.clone(); e.waitUntil(caches.open(CACHE).then(c => c.put(e.request, copie))); }
    return r;
  }).catch(async () => (await caches.match(e.request, { ignoreSearch: true })) || Response.error()));
});
