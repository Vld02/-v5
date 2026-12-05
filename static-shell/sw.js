const CACHE_NAME = 'dbv5-static-shell-v8';
const SHELL_URLS = [
  './',
  './index.html',
  './client-config.js',
  './bootstrap.js',
  './bridge-client.js',
  './app.js',
  './sw.js'
];

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => cache.addAll(SHELL_URLS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys
        .filter(key => key.startsWith('dbv5-static-shell-') && key !== CACHE_NAME)
        .map(key => caches.delete(key))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;

  const url = new URL(request.url);
  const scopeUrl = new URL(self.registration.scope);

  // Кэшируем только собственные файлы статической оболочки.
  // Запросы к Apps Script, Google Sheets, Drive и другим доменам не перехватываются.
  if (url.origin !== self.location.origin ||
      !url.pathname.startsWith(scopeUrl.pathname)) {
    return;
  }

  if (request.mode === 'navigate') {
    const shellUrl = new URL('./index.html', self.registration.scope).href;

    event.respondWith(
      caches.match(shellUrl).then(cached => cached || fetch(request))
    );

    event.waitUntil(
      fetch(shellUrl)
        .then(response => {
          if (!response.ok) throw new Error('Shell refresh failed');
          return caches.open(CACHE_NAME)
            .then(cache => cache.put(shellUrl, response));
        })
        .catch(() => undefined)
    );
    return;
  }

  const refreshPromise = fetch(request)
    .then(response => {
      if (response.ok) {
        return caches.open(CACHE_NAME)
          .then(cache => cache.put(request, response.clone()));
      }
      return undefined;
    })
    .catch(() => undefined);

  event.waitUntil(refreshPromise);

  event.respondWith((async () => {
    const cached = await caches.match(request);
    if (cached) return cached;
    return refreshPromise.then(async () => {
      const updated = await caches.match(request);
      return updated || fetch(request);
    });
  })());
});
