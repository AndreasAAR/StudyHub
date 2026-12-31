const CACHE_NAME = 'studyhub-shell-v20';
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
    (async () => {
      const networkPromise = fetch(event.request).then((res) => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
        }
        return res;
      });
      const timeoutPromise = new Promise((resolve) => setTimeout(() => resolve(null), 2500));
      try {
        const raced = await Promise.race([networkPromise, timeoutPromise]);
        if (raced) return raced;
      } catch (_) {}
      const cached = await caches.match(event.request);
      if (cached) return cached;
      try {
        return await networkPromise;
      } catch (_) {
        return caches.match('./index.html');
      }
    })()
  );
});
