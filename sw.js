// Publicación 2026-12-30 (2): apoyos con búsqueda por nombre y una sola distancia.
// Guarda la app en el teléfono para que abra sin internet. No guarda ni envía datos de inspección.
const CACHE = 'extintores-v11';
const FILES = ['./', './index.html', './jszip.min.js', './xlsxfill.js', './reglas.js', './seguimiento.js', './manifest.webmanifest', './icon-192.png', './icon-512.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(CACHE)
  .then(c => c.addAll(FILES.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then(r => r || fetch(e.request)));
});
