// Service worker: keeps the app shell available offline.
// Budget data itself is cached by the app (localStorage); Graph/login calls are never intercepted.
const VERSION = "fb-v1.2.0";
const SHELL = [
  "./",
  "./index.html",
  "./styles.css",
  "./app.js",
  "./config.js",
  "./js/auth.js",
  "./js/drive.js",
  "./js/queue.js",
  "./js/util.js",
  "./js/dashboard.js",
  "./manifest.webmanifest",
  "./icons/icon.svg",
  "./icons/icon-192.png",
  "./icons/icon-512.png",
  "./icons/apple-touch-icon.png",
  "./mock/status.json",
  "./mock/review_queue.json",
];
const MSAL_HOST = "alcdn.msauth.net";

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(VERSION).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);

  // Pinned MSAL build from Microsoft's CDN: immutable, so cache-first.
  if (url.hostname === MSAL_HOST) {
    event.respondWith(
      caches.match(req).then((hit) => hit || fetch(req).then((res) => {
        if (res.ok || res.type === "opaque") {
          const copy = res.clone();
          caches.open(VERSION).then((c) => c.put(req, copy));
        }
        return res;
      }))
    );
    return;
  }

  if (url.origin !== self.location.origin) return; // Graph, login, downloads: straight to network

  // Page navigations (including ?mock=1 and MSAL's #code= returns): serve index.html.
  if (req.mode === "navigate") {
    event.respondWith(
      fetch(req)
        .then((res) => {
          const copy = res.clone();
          if (res.ok) caches.open(VERSION).then((c) => c.put("./index.html", copy));
          return res;
        })
        .catch(() => caches.match("./index.html").then((hit) => hit || caches.match("./")))
    );
    return;
  }

  // Everything else same-origin: network first (so edits to config.js etc. show up
  // on the next load), falling back to the cache when offline or the network is slow.
  event.respondWith(networkFirst(req, 4000));
});

async function networkFirst(req, timeoutMs) {
  const cache = await caches.open(VERSION);
  const net = fetch(req).then((res) => {
    if (res.ok) cache.put(req, res.clone());
    return res;
  });
  net.catch(() => {}); // avoid unhandled rejection if the timeout wins
  const timeout = new Promise((resolve) => setTimeout(resolve, timeoutMs));
  try {
    const first = await Promise.race([net, timeout]);
    if (first) return first;
  } catch {
    /* offline: fall through to cache */
  }
  const hit = await cache.match(req, { ignoreSearch: true });
  if (hit) return hit;
  return net; // nothing cached: wait for the network after all (or fail)
}
