// 沒有網路時也能打開頁面；只快取本站檔案
const C = 'yuli-1', F = ['./', 'huninn.woff2'];
self.addEventListener('install', e => e.waitUntil(caches.open(C).then(c => c.addAll(F)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n.startsWith('yuli-') && n !== C).map(n => caches.delete(n)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  const page = e.request.mode === 'navigate', key = page ? './' : e.request;
  e.respondWith(fetch(e.request).then(r => {
    if (r.ok && (page || u.pathname.endsWith('huninn.woff2'))) { const x = r.clone(); caches.open(C).then(c => c.put(key, x)); }
    return r;
  }).catch(() => caches.match(key).then(r => r || Response.error())));
});
