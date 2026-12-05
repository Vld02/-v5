const CACHE_NAME = 'dbv5-local-shell-v1';
const SHELL_URLS = [
  './',
  './index.html',
  './styles.css',
  './app.js'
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
        .filter(key => key.startsWith('dbv5-local-shell-') && key !== CACHE_NAME)
        .map(key => caches.delete(key))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;

  const url = new URL(request.url);
  const scopeUrl = new URL(self.registration.scope);

  // Service Worker обслуживает только оболочку этого каталога на GitHub Pages.
  // Запросы к Apps Script и другим доменам не перехватываются.
  if (url.origin !== self.location.origin ||
      !url.pathname.startsWith(scopeUrl.pathname)) {
    return;
  }

  if (request.mode === 'navigate') {
    const shellUrl = new URL('./index.html', self.registration.scope).href;

    event.respondWith(
      caches.match(shellUrl).then(cached => cached || fetch(request))
    );

    // Обновление выполняется в фоне; ответ из локального кэша не задерживается.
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

  // Register background refresh synchronously during fetch event dispatch.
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

    // First request for a resource: use the already-started network request.
    return refreshPromise.then(async () => {
      const updated = await caches.match(request);
      return updated || fetch(request);
    });
  })());
});
