const CACHE_NAME = 'dr-mahmoud-azmy-pwa-v62';
const IDENTITY_CACHE = 'vip-identity-v1';
const ASSETS = [
  './logo-full.png',
  './logo-emblem.png',
  './apple-touch-icon.png',
  './icon-192.png',
  './icon-512.png',
  './favicon.png',
  './manifest.json'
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
        keys
          .filter(function(k) { return k !== CACHE_NAME && k !== IDENTITY_CACHE; })
          .map(function(k) { return caches.delete(k); })
      );
    })
  );
  self.clients.claim();
});

// V10.9: Network-First لصفحات HTML (أحدث نسخة فوراً دائماً بدون كاش قديم) + Cache-First للصور والأيقونات
self.addEventListener('fetch', function(e) {
  const url = new URL(e.request.url);
  if (url.origin !== self.location.origin || e.request.method !== 'GET') {
    return;
  }

  const isHtmlNav = e.request.mode === 'navigate' || url.pathname === '/' || url.pathname.endsWith('.html');
  if (isHtmlNav) {
    const cacheKey = (url.pathname === '/' || url.pathname.endsWith('/index.html')) ? './index.html' : e.request;
    e.respondWith(
      fetch(e.request, { cache: 'no-cache' }).then(function(res) {
        if (res && res.status === 200) {
          const clone = res.clone();
          caches.open(CACHE_NAME).then(function(cache) { cache.put(cacheKey, clone); });
        }
        return res;
      }).catch(function() {
        return caches.match(cacheKey).then(function(hit) {
          return hit || caches.match('./index.html');
        });
      })
    );
    return;
  }

  e.respondWith(
    caches.match(e.request).then(function(cached) {
      const net = fetch(e.request).then(function(res) {
        if (res && res.status === 200) {
          const clone = res.clone();
          caches.open(CACHE_NAME).then(function(cache) { cache.put(e.request, clone); });
        }
        return res;
      }).catch(function() { return cached; });
      return cached || net;
    })
  );
});
