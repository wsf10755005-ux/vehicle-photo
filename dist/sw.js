/* 僅快取這個靜態工具本身。Google 後端、存取金鑰、Word 與照片不進入快取。 */
const CACHE_NAME = 'vehicle-photo-static-v6-20261204';
const BASE = new URL('./', self.location.href);
const STATIC_FILES = ['./', './index.html', './styles.css?v=6', './ui.js?v=6', './main.js?v=6', './word-engine.js?v=6', './data.js?v=6', './demo.js', './config.js?v=6', './manifest.webmanifest', './icons.svg', './icon-180.png', './icon-192.png', './icon-512.png', './vendor/jszip.min.js', './vendor/docx-preview.min.js', './repair/', './repair/index.html', './repair/repair.css?v=1', './repair/engine.js?v=1', './repair/main.js?v=1'];
const STATIC_URLS = new Set(STATIC_FILES.map(path => new URL(path, BASE).href));
self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE_NAME).then(cache => cache.addAll(STATIC_FILES.map(path => new Request(new URL(path, BASE).href, {cache:'reload'})))));
});
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys().then(names => Promise.all(names.filter(name => name.startsWith('vehicle-photo-static-') && name !== CACHE_NAME).map(name => caches.delete(name)))).then(() => self.clients.claim()));
});
self.addEventListener('message', event => {
  if (event.data && event.data.type === 'SKIP_WAITING') self.skipWaiting();
});
self.addEventListener('fetch', event => {
  const request = event.request;
  const url = new URL(request.url);
  if (request.method !== 'GET' || url.origin !== BASE.origin || !STATIC_URLS.has(url.href)) return;
  event.respondWith(fetch(request, {cache:'no-cache'}).then(response => {
    if (response.ok && response.type === 'basic') {
      const copy = response.clone();
      event.waitUntil(caches.open(CACHE_NAME).then(cache => cache.put(request, copy)));
    }
    return response;
  }).catch(async () => (await caches.match(request)) || new Response('目前離線，請連線後重新開啟。', { status: 503, headers: { 'Content-Type': 'text/plain; charset=utf-8' } })));
});
