/* Movie Time service worker: offline app shell + runtime caching for fonts and TMDB posters.
   Bump CACHE_VERSION whenever app files change so installed copies update. */
const CACHE_VERSION = 'movie-time-v2';
const RUNTIME_CACHE = 'movie-time-runtime-v1';
const SHELL = ['./', 'index.html', 'styles.css', 'enhance.css', 'app.js', 'logo.svg', 'manifest.json', 'apple-touch-icon.png', 'icon-512.png'];
const MAX_RUNTIME_ENTRIES = 150;

self.addEventListener('install', (event) => {
  event.waitUntil(caches.open(CACHE_VERSION).then((cache) => cache.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((key) => key !== CACHE_VERSION && key !== RUNTIME_CACHE).map((key) => caches.delete(key))))
      .then(() => self.clients.claim())
  );
});

async function trim(cacheName) {
  const cache = await caches.open(cacheName);
  const keys = await cache.keys();
  if (keys.length > MAX_RUNTIME_ENTRIES) await Promise.all(keys.slice(0, keys.length - MAX_RUNTIME_ENTRIES).map((key) => cache.delete(key)));
}

function staleWhileRevalidate(request, cacheName) {
  return caches.open(cacheName).then((cache) => cache.match(request).then((cached) => {
    const network = fetch(request).then((response) => {
      if (response && (response.ok || response.type === 'opaque')) { cache.put(request, response.clone()).then(() => trim(cacheName)); }
      return response;
    }).catch(() => cached);
    return cached || network;
  }));
}

self.addEventListener('fetch', (event) => {
  const { request } = event;
  if (request.method !== 'GET') return;
  const url = new URL(request.url);

  // Never intercept the TMDB API or the Google Sheets sync endpoint.
  if (url.hostname === 'api.themoviedb.org' || url.hostname.endsWith('script.google.com') || url.hostname.endsWith('googleusercontent.com')) return;

  if (url.hostname === 'image.tmdb.org' || url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com' || url.hostname.endsWith('themoviedb.org')) {
    event.respondWith(staleWhileRevalidate(request, RUNTIME_CACHE));
    return;
  }

  if (url.origin === self.location.origin) {
    if (request.mode === 'navigate') {
      event.respondWith(fetch(request).catch(() => caches.match('index.html')));
      return;
    }
    event.respondWith(staleWhileRevalidate(request, CACHE_VERSION));
  }
});
