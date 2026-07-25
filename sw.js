// sw.js — Service Worker لمهارة
// يجمع: كاش الصفحات + أوفلاين + Push Notifications

const CACHE_NAME = 'mahara-v1.3';
const OFFLINE_URL = 'offline.html';

const PRECACHE_URLS = [
    './', 'index.html', 'offline.html', 'settings.html',
    'feedback.html', 'register.html', 'offers.html', 'booking.html',
    'track.html', 'my-bookings.html', 'my-account.html',
    'client-account.html', 'worker-details.html',
    'mahara-settings.js', 'manifest.json',
];

// ══ Install ══
self.addEventListener('install', e => {
    e.waitUntil(
        caches.open(CACHE_NAME).then(cache =>
            cache.addAll(PRECACHE_URLS.map(url => new Request(url, { cache: 'reload' })))
                 .catch(err => console.log('[SW] precache skip:', err))
        ).then(() => self.skipWaiting())
    );
});

// ══ Activate ══
self.addEventListener('activate', e => {
    e.waitUntil(
        caches.keys()
              .then(keys => Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))))
              .then(() => self.clients.claim())
    );
});

// ══ Fetch — Cache First + Offline Fallback ══
self.addEventListener('fetch', e => {
    if (!e.request.url.startsWith('http')) return;
    if (e.request.method !== 'GET') return;
    if (e.request.url.includes('script.google.com') || e.request.url.includes('onesignal')) return;

    e.respondWith(
        caches.match(e.request).then(cached => {
            if (cached) return cached;
            return fetch(e.request.clone()).then(response => {
                if (response && response.status === 200 && response.type === 'basic') {
                    caches.open(CACHE_NAME).then(cache => cache.put(e.request, response.clone()));
                }
                return response;
            }).catch(() => {
                if (e.request.headers.get('accept')?.includes('text/html')) {
                    return caches.match(OFFLINE_URL);
                }
            });
        })
    );
});

// ══ Push Notification ══
self.addEventListener('push', e => {
    let data = {};
    try { data = e.data ? e.data.json() : {}; }
    catch { data = { title: 'مهارة', body: e.data ? e.data.text() : 'إشعار جديد' }; }

    const title   = data.title || '🔔 مهارة';
    const options = {
        body:    data.body    || 'لديك إشعار جديد',
        icon:    data.icon    || 'icon-192.png',
        badge:   'icon-192.png',
        dir:     'rtl', lang: 'ar',
        vibrate: [200, 100, 200],
        tag:     data.tag || 'mahara-notif',
        data:    { url: data.url || './' },
        actions: data.actions || []
    };
    e.waitUntil(self.registration.showNotification(title, options));
});

// ══ Notification Click ══
self.addEventListener('notificationclick', e => {
    e.notification.close();
    const url = e.notification.data?.url || './';
    e.waitUntil(
        clients.matchAll({ type: 'window', includeUncontrolled: true }).then(list => {
            for (const client of list) {
                if (client.url.includes('mahara') && 'focus' in client) return client.focus();
            }
            if (clients.openWindow) return clients.openWindow(url);
        })
    );
});

// ══ Message ══
self.addEventListener('message', e => {
    if (e.data === 'skipWaiting') self.skipWaiting();
    if (e.data === 'clearCache')  caches.delete(CACHE_NAME);
});
