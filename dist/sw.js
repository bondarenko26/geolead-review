const PREFIX = "geolead-review-static-";
const CACHE = PREFIX + "v5";
const BASE = new URL("./", self.location.href);
const SHELL = BASE.href;
const FILES = [
  "./", "./styles.css", "./app.mjs", "./database.mjs", "./model.mjs",
  "./sheet.mjs", "./sheet-worker.mjs", "./vendor/xlsx.mjs",
  "./vendor/inter-latin.woff2", "./vendor/inter-cyrillic.woff2",
  "./manifest.webmanifest", "./icons/review-180.png", "./icons/review-192.png", "./icons/review-512.png",
].map(path => new URL(path, BASE).href);
const ASSETS = new Set(FILES);

self.addEventListener("install", event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    await cache.addAll(FILES.map(url => new Request(url, { cache: "reload", credentials: "same-origin", redirect: "error" })));
    const shell = await cache.match(SHELL);
    if (!(await shell.text()).includes('./app.mjs')) throw new Error("Could not cache the app shell.");
    await self.skipWaiting();
  })());
});

self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(key => key.startsWith(PREFIX) && key !== CACHE).map(key => caches.delete(key)));
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", event => {
  const request = event.request;
  if (request.method !== "GET") return;
  const url = new URL(request.url);
  const isHome = url.origin === BASE.origin && request.mode === "navigate"
    && (url.pathname === BASE.pathname || url.pathname === new URL("index.html", BASE).pathname);
  const key = isHome ? SHELL : request.url;
  if (!ASSETS.has(key)) return;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    return (await cache.match(key)) || fetch(request);
  })());
});
