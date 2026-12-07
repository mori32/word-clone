const scope = new URL(self.registration.scope);
const prefix = `word-clone:${scope.pathname}:`;
const cacheName = prefix + buildId;
const files = new Map(assets.map((asset) => {
  const url = new URL(asset, scope);
  return [url.pathname, url.href];
}));

self.addEventListener("install", (event) => {
  event.waitUntil(caches.open(cacheName).then((cache) =>
    cache.addAll([...files.values()].map((url) => new Request(url, { cache: "reload" })))));
});

self.addEventListener("activate", (event) => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter((key) => key.startsWith(prefix) && key !== cacheName).map((key) => caches.delete(key)));
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", (event) => {
  const url = new URL(event.request.url);
  const asset = files.get(url.pathname);
  if (event.request.method !== "GET" || url.origin !== scope.origin || !asset) return;
  event.respondWith(caches.open(cacheName).then(async (cache) =>
    await cache.match(asset) ?? fetch(event.request)));
});
