// Service Worker: nur der Programmcode wird zwischengespeichert (damit die App schnell startet).
// Projektdaten werden NIE gespeichert – sie kommen bei jedem Öffnen frisch aus SharePoint.
const CACHE = 'ibc-mobil-v1';
const SHELL = ['./', 'index.html', 'app.js', 'style.css', 'konfig.js', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  // Nur eigener Programmcode; Daten (lokal: /_daten/) und alles Fremde direkt ans Netz
  if (e.request.method !== 'GET' || url.origin !== location.origin || url.pathname.includes('/_daten/') || url.pathname.includes('/demo/') || url.search) return;
  // Zuerst Netz (neue Version sofort), ohne Netz aus dem Zwischenspeicher
  e.respondWith(fetch(e.request).then((r) => {
    if (r.ok) { const k = r.clone(); caches.open(CACHE).then((c) => c.put(e.request, k)); }
    return r;
  }).catch(() => caches.match(e.request).then((r) => r || caches.match('index.html'))));
});
