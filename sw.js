/* Rules Hub service worker.
 * Сторінка — network-first: правила й таймінг міняються щодня, тож свіже
 * важливіше за миттєвість. Кеш лишається запасним варіантом без мережі.
 * Запити до Apps Script не кешуємо взагалі: там чат і голосування.
 */
const CACHE = 'rules-hub-v2';
const SHELL = ['./', './index.html', './manifest.webmanifest',
  './assets/icons/icon-192.png', './assets/icons/icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.hostname.endsWith('script.google.com') || url.hostname.endsWith('docs.google.com')) return;
  if (url.origin !== self.location.origin) return;

  e.respondWith(
    fetch(req, {cache: 'no-cache'})
      .then(res => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE).then(c => c.put(req, copy));
        }
        return res;
      })
      .catch(() => caches.match(req).then(hit => hit || caches.match('./index.html')))
  );
});
