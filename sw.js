const CACHE = "pixel-workshop-v2";
const APP_SHELL = [
  "./",
  "./index.html",
  "./documents.html",
  "./offline-assets.json"
];

self.addEventListener("install", event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    await cache.addAll(APP_SHELL);
    const response = await fetch("./offline-assets.json");
    if (!response.ok) throw new Error(`Offline asset manifest failed: ${response.status}`);
    const assets = await response.json();
    await cache.addAll(assets);
  })());
  self.skipWaiting();
});

self.addEventListener("activate", event => {
  event.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(key => key !== CACHE).map(key => caches.delete(key)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", event => {
  const request = event.request;
  if (request.method !== "GET" || new URL(request.url).origin !== self.location.origin) return;
  event.respondWith(
    caches.match(request).then(cached =>
      cached || fetch(request).then(response => {
        if (response.ok && new URL(request.url).pathname.endsWith("/")) {
          const copy = response.clone();
          caches.open(CACHE).then(cache => cache.put(request, copy));
        }
        return response;
      }).catch(() => request.mode === "navigate" ? caches.match("./index.html") : Promise.reject(new Error("Offline resource unavailable")))
    )
  );
});
