// Service Worker: nur der Programmcode wird zwischengespeichert (damit die App schnell startet).
// Projektdaten werden NIE gespeichert – sie kommen bei jedem Öffnen frisch aus SharePoint.
// Eigener Zwischenspeicher pro Bereich (Demo und App liegen auf derselben Domain)
const CACHE = 'ibc-mobil-v4-' + self.registration.scope;
const SHELL = ['./', 'index.html', 'app.js', 'style.css', 'konfig.js', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  // Alte Stände dieses Bereichs (und den alten gemeinsamen Speicher) löschen
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE && (k === 'ibc-mobil-v1' || k.endsWith(self.registration.scope))).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  // Nur eigener Programmcode; Daten (lokal: /_daten/) und alles Fremde direkt ans Netz
  if (e.request.method !== 'GET' || url.origin !== location.origin || url.pathname.includes('/_daten/') || url.pathname.includes('/demo/') || url.search) return;
  // Zuerst Netz (neue Version sofort, am HTTP-Cache vorbei), ohne Netz aus dem Zwischenspeicher
  e.respondWith(fetch(e.request.url, { cache: 'no-cache', credentials: 'same-origin' }).then((r) => {
    if (r.ok) { const k = r.clone(); caches.open(CACHE).then((c) => c.put(e.request, k)); }
    return r;
  }).catch(() => caches.match(e.request).then((r) => r || caches.match('index.html'))));
});

// Tippen auf eine Mitteilung: App öffnen (bzw. nach vorne holen) bei den Benachrichtigungen
self.addEventListener('notificationclick', (e) => {
  e.notification.close();
  const ziel = (e.notification.data && e.notification.data.url) || self.registration.scope;
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then((l) => {
    const c = l.find((x) => x.url.startsWith(self.registration.scope));
    return c ? c.navigate(ziel).then((x) => (x || c).focus()) : self.clients.openWindow(ziel);
  }));
});
