const CACHE = 'talabat-v17';
const API = 'https://script.google.com/macros/s/AKfycbwNq99VigZgj14eMTH13K0C5MLkWkkBxWBj_HW8GmaO1exz82D51cmEtZuIdc0osLQQ/exec';
const FILES = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  if (u.pathname.endsWith('version.json')) return; // always from network
  // network first (revalidate with server), fall back to cache when offline
  e.respondWith(fetch(e.request.url, { cache: 'no-cache', credentials: 'same-origin' })
    .then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); } return r; })
    .catch(() => caches.match(e.request).then(r => r || caches.match('./index.html'))));
});
// number of pending orders on the app icon, refreshed in the background when Android allows it
self.addEventListener('periodicsync', e => {
  if (e.tag !== 'badge') return;
  e.waitUntil(fetch(API, { method: 'POST', body: JSON.stringify({ action: 'list' }) })
    .then(r => r.json())
    .then(j => {
      const n = (j.items || []).filter(x => x.kind !== 'need' && String(x.done) !== 'true').length;
      if (!self.navigator.setAppBadge) return;
      return n ? self.navigator.setAppBadge(n) : self.navigator.clearAppBadge();
    }).catch(() => {}));
});
