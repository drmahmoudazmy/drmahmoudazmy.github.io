const CACHE_NAME = 'dr-mahmoud-azmy-pwa-v22';
const ASSETS = [
  './',
  './index.html',
  './site.html',
  './aligners.html',
  './manifest.json',
  './logo-full.png',
  './logo-emblem.png',
  './apple-touch-icon.png',
  './icon-192.png',
  './icon-512.png',
  './favicon.png'
];

self.addEventListener('install', function(e) {
  e.waitUntil(
    caches.open(CACHE_NAME).then(function(cache) {
      return cache.addAll(ASSETS);
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', function(e) {
  e.waitUntil(
    caches.keys().then(function(keys) {
      return Promise.all(
        keys.filter(function(k) { return k !== CACHE_NAME; }).map(function(k) { return caches.delete(k); })
      );
    })
  );
  self.clients.claim();
});

self.addEventListener('fetch', function(e) {
  const url = new URL(e.request.url);
  // لا تتدخل أبداً في طلبات الـ API أو الواتساب أو الروابط الخارجية
  if (url.origin !== self.location.origin || e.request.method !== 'GET') {
    return;
  }
  e.respondWith(
    fetch(e.request)
      .then(function(res) {
        const clone = res.clone();
        caches.open(CACHE_NAME).then(function(cache) { cache.put(e.request, clone); });
        return res;
      })
      .catch(function() {
        return caches.match(e.request);
      })
  );
});
