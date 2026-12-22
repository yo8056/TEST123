// 以實際發布路徑區分同一個 GitHub Pages 網域下的不同網站。
const scopeURL = new URL(self.registration.scope);
const prefix = 'jian-rizi:' + scopeURL.pathname + ':';
const cacheName = prefix + 'v1';
const pages = ['index.html', 'lunch.html'];
const assets = [
  ...pages, 'manifest.webmanifest', 'icons/icon-192.png',
  'icons/icon-512.png', 'icons/apple-touch-icon.png'
];
const urlFor = file => new URL(file, scopeURL).href;

self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const cache = await caches.open(cacheName);
    await cache.addAll(assets.map(file => new Request(urlFor(file), { cache: 'reload' })));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(key => key.startsWith(prefix) && key !== cacheName)
      .map(key => caches.delete(key)));
    await self.clients.claim();
  })());
});

// 網頁優先使用最新內容。離線時只回傳對應網頁的快取，首頁與午餐輪盤分開。
async function respond(request, file) {
  const cache = await caches.open(cacheName);
  const key = urlFor(file);
  if (!pages.includes(file)) {
    const cached = await cache.match(key);
    if (cached) return cached;
  }
  let response;
  try {
    response = await fetch(request, { cache: 'no-cache' });
  } catch {
    return (await cache.match(key)) || Response.error();
  }
  if (response.status >= 500) return (await cache.match(key)) || response;
  if (response.status === 200 && !response.redirected) {
    // 儲存空間不足時仍可顯示已下載的頁面。
    await cache.put(key, response.clone()).catch(() => {});
  }
  return response;
}

self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;
  const url = new URL(request.url);
  if (url.origin !== scopeURL.origin || !url.pathname.startsWith(scopeURL.pathname)) return;
  const file = url.pathname.slice(scopeURL.pathname.length) || 'index.html';
  if (assets.includes(file)) event.respondWith(respond(request, file));
});
