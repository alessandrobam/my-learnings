// ─────────────────────────────────────────────────────────────────────────────
// Service worker: network-first for shell code (HTML/JS/CSS/manifest) so a
// new deploy reaches the phone on the next open/update check instead of
// being masked by a stale cache-first shell; the cache is the offline
// fallback. Icons are cache-first (stale-while-revalidate). Graph API
// calls, Microsoft sign-in, and audio streams are network-only. Explicit
// episode downloads live in a separate cache ("learnings-audio-v1")
// managed by app.js — never touched here.
//
// Bump SHELL_CACHE version whenever shell files change.
// ─────────────────────────────────────────────────────────────────────────────

const SHELL_CACHE = "learnings-shell-v23";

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
      // Bypass the HTTP cache so a new shell never precaches stale files
      // (GitHub Pages serves shell assets with cacheable headers).
      .then((cache) =>
        cache.addAll(
          SHELL_FILES.map((file) => new Request(file, { cache: "reload" }))
        )
      )
      .then(() => self.skipWaiting())
  );
});

// The page can nudge a waiting worker to take over immediately.
self.addEventListener("message", (event) => {
  if (event.data?.type === "SKIP_WAITING") self.skipWaiting();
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

  // Page navigations: network-first (bypassing the HTTP cache) so updates
  // land quickly, falling back to the cached shell when offline. Auth
  // redirects (?code=...) must reach the network copy of the page with
  // their query string intact — the app handles them on load either way,
  // since the shell is identical.
  if (request.mode === "navigate") {
    event.respondWith(
      fetch(request, { cache: "no-cache" })
        .then((response) => {
          if (response.ok) {
            const copy = response.clone();
            event.waitUntil(
              caches
                .open(SHELL_CACHE)
                .then((cache) => cache.put("./index.html", copy))
                .catch(() => {})
            );
          }
          return response;
        })
        .catch(() => caches.match("./index.html", { ignoreSearch: true }))
    );
    return;
  }

  // Shell code (HTML/JS/CSS/manifest): network-first so a fresh deploy is
  // never masked by the previous shell, with the cache as offline
  // fallback. This is the fix for "new version not visible until the app
  // is killed/refreshed".
  const isShellCode =
    url.pathname.endsWith("/") ||
    /\.(?:html|css|js|webmanifest)$/.test(url.pathname);
  if (isShellCode) {
    event.respondWith(
      fetch(request, { cache: "no-cache" })
        .then((response) => {
          if (response.ok) {
            const copy = response.clone();
            event.waitUntil(
              caches
                .open(SHELL_CACHE)
                .then((cache) => cache.put(request, copy))
                .catch(() => {})
            );
          }
          return response;
        })
        .catch(() => caches.match(request, { ignoreSearch: true }))
    );
    return;
  }

  // Everything else same-origin (icons): cache-first with background
  // revalidation — they change rarely and should open instantly.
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
