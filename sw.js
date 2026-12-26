/* ============================================================================
 * xFEASO - Service Worker for Offline Sidebar & Preferences Pop-Up (v0.33)
 * Strategy: Network-first for same-origin app assets with local cache fallback.
 * ============================================================================ */

const CACHE_NAME = "xfeaso-v0.33";
const PRECACHE_URLS = [
  "./",
  "index.html",
  "index.html?v=0.33",
  "styles.css",
  "styles.css?v=0.33",
  "app.js",
  "app.js?v=0.33",
  "settings.html",
  "settings.html?v=0.33",
  "settings.js",
  "settings.js?v=0.33",
  "report.html",
  "report.html?v=0.33",
  "report.js",
  "report.js?v=0.33",
  "version.json",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(PRECACHE_URLS)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((c) => c.put(req, copy)).catch(() => {});
        }
        return res;
      })
      .catch(async () => {
        const cached = await caches.match(req, { ignoreSearch: false });
        if (cached) return cached;
        return caches.match(req, { ignoreSearch: true });
      })
  );
});
