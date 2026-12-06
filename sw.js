/* Wordku V4.1 — cache shell untuk penggunaan offline. Semua aset inti harus satu origin. */
const CACHE_NAME = 'wordku-v4.1';
const APP_SHELL = [
  './', './index.html', './style.css', './app.js', './zip.js',
  './docx-read.js', './docx-write.js', './manifest.webmanifest',
  './icon-192.png', './icon-512.png'
];

self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    // addAll sengaja dibuat atomik: jangan tandai versi baru siap bila aset inti gagal.
    await cache.addAll(APP_SHELL);
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(key => key.startsWith('wordku-') && key !== CACHE_NAME)
      .map(key => caches.delete(key)));
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;
  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;

  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    const cached = await cache.match(request, { ignoreSearch: true });
    if (cached) return cached;

    try {
      const response = await fetch(request);
      if (response && response.ok && response.type === 'basic') {
        await cache.put(request, response.clone());
      }
      return response;
    } catch (error) {
      if (request.mode === 'navigate') {
        return (await cache.match('./index.html')) ||
          new Response('Wordku belum pernah dibuka saat online. Hubungkan internet sekali untuk memasang aplikasi offline.', {
            status: 503, headers: { 'Content-Type': 'text/plain; charset=utf-8' }
          });
      }
      return cached || new Response('', { status: 504, statusText: 'Offline' });
    }
  })());
});
