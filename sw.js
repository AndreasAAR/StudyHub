const CACHE_NAME = 'studyhub-shell-v13';
const SHELL_ASSETS = [
  './',
  './index.html',
  './assets/workouts/rdl.jpg',
  './assets/workouts/seat-inc-ohp.jpg',
  './assets/workouts/squat.jpg',
  './assets/workouts/pulldown.jpg',
  './assets/workouts/side-hip-dip.jpg',
  './assets/workouts/bent-fly.jpg',
  './assets/workouts/bent-row.jpg',
  './assets/workouts/inc-bench.jpg',
  './assets/workouts/single-leg-rdl.jpg',
  './assets/workouts/upright-row.jpg',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(SHELL_ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  const url = new URL(event.request.url);
  // Only cache same-origin app shell; never intercept Apps Script API calls
  if (event.request.method !== 'GET' || url.origin !== self.location.origin) {
    return;
  }
  event.respondWith(
    fetch(event.request)
      .then((res) => {
        const copy = res.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
        return res;
      })
      .catch(() => caches.match(event.request).then((cached) => cached || caches.match('./index.html')))
  );
});
