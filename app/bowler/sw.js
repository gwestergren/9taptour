// Keeps the 9-Tap Tour mockup working offline: the page and its icons are cached, newest copy wins when online.
const C = "bowler-v2", FILES = ["/app/bowler/", "/app/bowler/manifest.webmanifest", "/app/bowler/icon-192.png", "/app/bowler/icon-512.png"];
self.addEventListener("install", e => { e.waitUntil(caches.open(C).then(c => c.addAll(FILES)).then(() => self.skipWaiting())); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(x => x.startsWith("bowler-") && x !== C).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url); if (e.request.method !== "GET") return;
  if (u.origin === location.origin && u.pathname.startsWith("/app/bowler/")) {
    e.respondWith(fetch(e.request).then(r => { const cp = r.clone(); if (r.ok) caches.open(C).then(c => c.put(e.request, cp)); return r; }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match("/app/bowler/"))));
  }
});
