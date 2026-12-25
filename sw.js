/* Wira Apps — cache aset OCR (model PaddleOCR, vendor, jsdelivr) biar scan berikutnya instan */
const CACHE = 'wira-assets-v1';

self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    const names = await caches.keys();
    await Promise.all(names.filter(n => n.startsWith('wira-assets-') && n !== CACHE).map(n => caches.delete(n)));
    await self.clients.claim();
  })());
});

function isOcrAsset(url) {
  if (url.origin === self.location.origin) {
    return /\/(vendor|assets)\//.test(url.pathname);
  }
  return url.hostname === 'cdn.jsdelivr.net';
}

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET') return;
  let url;
  try { url = new URL(req.url); } catch (e) { return; }
  if (req.mode === 'navigate') {
    event.respondWith(fetch(req).catch(() => caches.match(req)));
    return;
  }
  if (!isOcrAsset(url)) return;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const hit = await cache.match(req);
    if (hit) return hit;
    const res = await fetch(req);
    if (res && (res.ok || res.type === 'opaque')) cache.put(req, res.clone());
    return res;
  })());
});
