// Opens fast and works offline. The page itself always tries the internet first, so updates arrive at once.
const C = 'muhasabah-3';
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n.startsWith('muhasabah-') && n !== C).map(n => caches.delete(n)))).then(() => self.clients.claim())));
const net = async r => { const x = await fetch(r); if (x.ok) (await caches.open(C)).put(r.mode === 'navigate' ? './' : r, x.clone()); return x; };
self.addEventListener('fetch', e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET' || u.origin !== location.origin || u.pathname.endsWith('.gs')) return;
  if (r.mode === 'navigate') {
    e.respondWith((async () => {
      const old = await caches.match('./'), n = net(r);
      if (!old) return n;
      n.catch(() => {});
      return Promise.race([n.catch(() => old), new Promise(ok => setTimeout(() => ok(old), 3000))]);
    })());
  } else e.respondWith(caches.match(r).then(x => x || net(r)));
});
