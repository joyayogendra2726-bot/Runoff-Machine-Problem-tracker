const CACHE_NAME = 'runoff-tracker-v1.0.11';
const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', function(event) {
  self.skipWaiting();
  event.waitUntil(
    caches.open(CACHE_NAME).then(function(cache) {
      return cache.addAll(APP_SHELL);
    })
  );
});

self.addEventListener('activate', function(event) {
  event.waitUntil(
    caches.keys().then(function(keys) {
      return Promise.all(
        keys.map(function(key) {
          if (key !== CACHE_NAME) {
            return caches.delete(key);
          }
        })
      );
    }).then(function() {
      return self.clients.claim();
    })
  );
});

self.addEventListener('fetch', function(event) {
  var reqUrl = event.request.url || '';

  // Never cache Google Apps Script live API calls
  if (
    event.request.method !== 'GET' ||
    reqUrl.indexOf('script.google.com') !== -1 ||
    reqUrl.indexOf('script.googleusercontent.com') !== -1
  ) {
    return;
  }

  // Network-first for HTML & app shell so updates apply immediately
  event.respondWith(
    fetch(event.request)
      .then(function(networkRes) {
        if (networkRes && networkRes.status === 200 && reqUrl.startsWith(self.location.origin)) {
          var clone = networkRes.clone();
          caches.open(CACHE_NAME).then(function(cache) {
            cache.put(event.request, clone);
          });
        }
        return networkRes;
      })
      .catch(function() {
        return caches.match(event.request);
      })
  );
});
