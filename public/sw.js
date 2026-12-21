const CACHE = 'kk-growth-record-__BUILD_ID__';
const root = self.registration.scope;
self.addEventListener('install', event => event.waitUntil((async () => {
  const response = await fetch(root + 'index.html', { cache: 'no-store' });
  if (!response.ok) throw new Error('无法加载应用入口');
  const html = await response.clone().text();
  const assets = [...html.matchAll(/(?:src|href)="([^"]+\.(?:js|css))"/g)].map(m => m[1]);
  if (!assets.length) throw new Error('缺少应用资源');
  const cache = await caches.open(CACHE);
  const files = [...assets, 'manifest.webmanifest', 'icon.svg', 'icon-192.png', 'icon-512.png', 'hills.svg', 'sprout.svg'];
  await cache.addAll(files.map(file => new Request(new URL(file, root), { cache: 'reload' })));
  await cache.put(root, response);
  await self.skipWaiting();
})()));
self.addEventListener('activate', event => event.waitUntil((async () => {
  const keys = await caches.keys();
  await Promise.all(keys.filter(k => k.startsWith('kk-growth-record-') && k !== CACHE).map(k => caches.delete(k)));
  await self.clients.claim();
})()));
self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET' || !req.url.startsWith(root)) return;
  if (req.mode === 'navigate') {
    event.respondWith(fetch(req, { cache: 'no-cache' }).then(r => r.ok ? r : caches.match(root)).catch(() => caches.match(root)));
  } else {
    event.respondWith(caches.match(req, { ignoreVary: true }).then(hit => hit || fetch(req)));
  }
});
