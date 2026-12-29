// Template for dist/sw.js; scripts/build-site.mjs fills in the name and the files.
// A new version waits until every tab is closed, so an open page never loses its own files.
const CACHE = "sheetview-__VERSION__";
const files = __FILES__;
const scope = self.registration.scope;

self.addEventListener("install", (event) => {
  // The hash keeps a half-finished deployment from being stored.
  event.waitUntil(caches.open(CACHE).then((cache) => cache.addAll(Object.entries(files)
    .map(([path, integrity]) => new Request(new URL(path, scope), { cache: "no-cache", integrity })))));
});

self.addEventListener("activate", (event) => {
  event.waitUntil((async () => {
    for (const name of await caches.keys())
      if (name.startsWith("sheetview-") && name !== CACHE) await caches.delete(name);
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", (event) => {
  const { request } = event;
  if (request.method !== "GET" || !request.url.startsWith(scope)) return;
  const path = request.url.slice(scope.length).replace(/[?#].*$/, "");
  if (!Object.hasOwn(files, path)) return;
  event.respondWith(caches.open(CACHE).then((cache) => cache.match(new URL(path, scope))).then((kept) => kept ?? fetch(request)));
});
