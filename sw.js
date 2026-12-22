// ─────────────────────────────────────────────────────────────────────────────
// Service worker: cache-first for the app shell so the PWA opens instantly
// and offline. Graph API calls, Microsoft sign-in, and audio streams are
// network-only. Explicit episode downloads live in a separate cache
// ("learnings-audio-v1") managed by app.js — never touched here.
//
// Bump SHELL_CACHE version whenever shell files change.
// ─────────────────────────────────────────────────────────────────────────────

const SHELL_CACHE = "learnings-shell-v11";

const SHELL_FILES = [
  "./",
  "./index.html",
  "./styles.css",
  "./config.js",
  "./auth.js",
  "./graph.js",
  "./app.js",
  "./manifest.webmanifest",
  "./icon-192.png",
  "./icon-512.png",
  "./apple-touch-icon.png",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches
      .open(SHELL_CACHE)
      .then((cache) => cache.addAll(SHELL_FILES))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches
      .keys()
      .then((keys) =>
        Promise.all(
          keys
            .filter((key) => key.startsWith("learnings-shell-") && key !== SHELL_CACHE)
            .map((key) => caches.delete(key))
        )
      )
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const { request } = event;
  if (request.method !== "GET") return;

  const url = new URL(request.url);

  // Network-only: Graph API, Microsoft login, and any cross-origin request
  // (audio download URLs included). Offline episodes are served by app.js
  // from Cache Storage via object URLs, not through fetch.
  if (url.origin !== self.location.origin) return;

  // Page navigations: network-first so updates land quickly, falling back
  // to the cached shell when offline. Auth redirects (?code=...) must reach
  // the network copy of the page with their query string intact — the app
  // handles them on load either way, since the shell is identical.
  if (request.mode === "navigate") {
    event.respondWith(
      fetch(request).catch(() =>
        caches.match("./index.html", { ignoreSearch: true })
      )
    );
    return;
  }

  // App shell assets: cache-first, then network (and refresh the cache).
  event.respondWith(
    caches.match(request, { ignoreSearch: true }).then((cached) => {
      const network = fetch(request)
        .then((response) => {
          if (response.ok) {
            const copy = response.clone();
            caches.open(SHELL_CACHE).then((cache) => cache.put(request, copy));
          }
          return response;
        })
        .catch(() => cached);
      return cached || network;
    })
  );
});
