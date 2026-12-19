/* Rheem Partner Portal – offline cache (v2).
   Pages come from the network when online. On a slow connection the saved copy is shown after a few seconds,
   but the download keeps going in the background and the saved copy is updated, so the next visit shows the new version. */
const CACHE = 'rheem-portal-v2';
const CORE = ['./', 'index.html', 'config.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => Promise.all(CORE.map(u => c.add(new Request(u, { cache: 'reload' })).catch(() => null))))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const req = e.request; const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;
  const isPage = req.mode === 'navigate' || /\/(index\.html|config\.js)?$/.test(url.pathname);
  if (isPage) {
    const key = req.mode === 'navigate' ? 'index.html' : req;
    // network download is never aborted: when it finishes, the saved copy is refreshed
    const net = fetch(req, { cache: 'no-cache' }).then(async res => { if (res.ok) { const c = await caches.open(CACHE); await c.put(key, res.clone()); } return res; });
    e.waitUntil(net.catch(() => null));
    e.respondWith((async () => {
      const cached = await caches.match(key);
      if (!cached) { try { return await net; } catch (_) { return (await caches.match('./')) || Response.error(); } }
      const slow = new Promise(r => setTimeout(() => r(null), 8000));
      try { const res = await Promise.race([net, slow]); return (res && res.ok) ? res : cached; } catch (_) { return cached; }
    })());
    return;
  }
  e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(res => { if (res.ok) caches.open(CACHE).then(c => c.put(req, res.clone())); return res; })));
});
