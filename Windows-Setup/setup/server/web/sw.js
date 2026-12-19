/* 3.37: Service Worker – macht die Web-App auf Android installierbar.
   Bewusst KEIN Zwischenspeichern von Daten: nur wenn der Server nicht erreichbar ist, kommt eine Hinweisseite. */
const NAME = "druckbuero-1";
self.addEventListener("install", e => {
  e.waitUntil(caches.open(NAME).then(c => c.addAll(["/offline.html", "/icon-192.png"])));
  self.skipWaiting();
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== NAME).map(n => caches.delete(n)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  if (e.request.mode === "navigate") e.respondWith(fetch(e.request).catch(() => caches.match("/offline.html")));
});
