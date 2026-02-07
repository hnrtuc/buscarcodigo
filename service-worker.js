const CACHE_NAME = 'scanner-pro-v1';
const urlsToCache = [
  '.', // Alias for index.html
  'index.html',
  'style.css',
  'app.js',
  'manifest.json',
  'icon.svg',
  'https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js',
  'https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;600;700&display=swap'
];

// Install event: cache the application shell
self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => {
        console.log('Opened cache');
        // Caching external resources can be tricky. Using 'no-cors' is a common strategy
        // but it results in an "opaque" response, meaning we can't check if it was successful.
        const cachePromises = urlsToCache.map(url => {
          if (url.startsWith('http')) {
            return fetch(new Request(url, { mode: 'no-cors' })).then(response => cache.put(url, response));
          }
          return cache.add(url);
        });
        return Promise.all(cachePromises);
      })
  );
});

// Activate event: clean up old caches
self.addEventListener('activate', event => {
  const cacheWhitelist = [CACHE_NAME];
  event.waitUntil(
    caches.keys().then(cacheNames => {
      return Promise.all(
        cacheNames.map(cacheName => {
          if (cacheWhitelist.indexOf(cacheName) === -1) {
            return caches.delete(cacheName);
          }
        })
      );
    })
  );
});

// Fetch event: serve from cache first
self.addEventListener('fetch', event => {
  event.respondWith(
    caches.match(event.request)
      .then(response => {
        // Cache hit - return response
        if (response) {
          return response;
        }
        // Not in cache - fetch from network
        return fetch(event.request).catch(() => {
          // This catch is for when the network request itself fails,
          // e.g., when the user is offline. You could return a
          // fallback offline page here if you had one.
        });
      }
    )
  );
});
