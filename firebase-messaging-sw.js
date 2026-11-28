/* Service worker: makes the app installable/offline-capable and shows push notifications. */
importScripts('config.js');
const CACHE = 'mallepu-nets-v8';
const SHELL = ['./', 'index.html', 'config.js', 'manifest.json', 'icon-192.png', 'icon-512.png', 'admin/', 'admin/index.html', 'admin/manifest.json', 'admin/admin-192.png', 'upi-qr.png'];

self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// App files: network first, fall back to cache when offline. API calls (other domains) are never cached.
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  e.respondWith(fetch(e.request).then(r => { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); return r; })
    .catch(() => caches.match(e.request).then(r => r || caches.match('index.html'))));
});

function show(data) {
  data = data || {};
  return self.registration.showNotification(data.title || 'Cricket Net', {
    body: data.body || '', icon: 'icon-192.png', badge: 'icon-192.png', vibrate: [120, 60, 120], data: { link: data.link || './' }
  });
}

const fb = self.CN_CONFIG && self.CN_CONFIG.firebase;
if (fb && fb.apiKey) {
  importScripts('https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js',
                'https://www.gstatic.com/firebasejs/10.12.2/firebase-messaging-compat.js');
  firebase.initializeApp(fb);
  firebase.messaging().onBackgroundMessage(payload => show(payload.data));
}

self.addEventListener('notificationclick', e => {
  e.notification.close();
  const link = (e.notification.data && e.notification.data.link) || './';
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(list => {
    for (const c of list) { if ('focus' in c) { c.navigate(link); return c.focus(); } }
    return self.clients.openWindow(link);
  }));
});
