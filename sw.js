// Guarda a app para abrir mesmo sem rede; os dados vêm sempre da folha Google quando há ligação.
const C = 'rumo-3';
const FILES = ['./', './index.html', './manifest.json', './b612-400.woff2', './b612-700.woff2', './rumo-180.png', './rumo-192.png', './rumo-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(C).then(c => Promise.allSettled(FILES.map(f => c.add(f))))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== C).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // a folha Google nunca passa pela cache
  e.respondWith(fetch(e.request).then(r => { if (r.ok) { const copy = r.clone(); caches.open(C).then(c => c.put(e.request, copy)); } return r; }).catch(() => caches.match(e.request).then(r => r || caches.match('./index.html'))));
});
