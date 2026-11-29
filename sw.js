const CACHE_NAME = 'right-youth-app-v10.211';
const ASSETS_TO_CACHE = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png',
  './badge-96.png',
  './firebase-app-compat.js',
  './firebase-auth-compat.js',
  './firebase-firestore-compat.js'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS_TO_CACHE))
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      )
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;

  const url = new URL(event.request.url);
  // 외부 API(Firebase Auth, Firestore, FCM, CDN 등)는 가로채지 않고 직접 통신
  if (url.origin !== self.location.origin) return;

  const isHtml =
    event.request.mode === 'navigate' ||
    (event.request.headers.get('accept') || '').includes('text/html') ||
    url.pathname.endsWith('/') ||
    url.pathname.endsWith('/index.html');

  // HTML(앱 본체)은 항상 최신 버전 우선 확인 (Network-First)
  if (isHtml) {
    event.respondWith(
      fetch(new Request(event.request.url, { cache: 'no-store' }))
        .then((response) => {
          if (response && response.status === 200) {
            const responseClone = response.clone();
            caches.open(CACHE_NAME).then((cache) => {
              cache.put(event.request, responseClone);
            });
          }
          return response;
        })
        .catch(() => caches.match(event.request))
    );
    return;
  }

  // Firebase 로컬 SDK·아이콘·manifest 등 정적 파일은 캐시 우선 즉시 로드 + 백그라운드 갱신 (Cache-First)
  event.respondWith(
    caches.match(event.request).then((cached) => {
      const networkFetch = fetch(event.request)
        .then((response) => {
          if (response && response.status === 200) {
            const responseClone = response.clone();
            caches.open(CACHE_NAME).then((cache) => {
              cache.put(event.request, responseClone);
            });
          }
          return response;
        })
        .catch(() => cached);

      return cached || networkFetch;
    })
  );
});

// 백그라운드 웹 푸시(FCM HTTP v1) 수신 처리 (앱이 완전히 닫혀 있어도 OS 알림 표시)
self.addEventListener('push', (event) => {
  let payload = {};
  try {
    if (event.data) payload = event.data.json();
  } catch (e1) {
    try {
      payload = { notification: { title: '라이트 청년부', body: event.data ? event.data.text() : '' } };
    } catch (e2) {}
  }

  const notif = (payload && payload.notification && typeof payload.notification === 'object') ? payload.notification : {};
  const data = (payload && payload.data && typeof payload.data === 'object') ? payload.data : {};
  const title = String(notif.title || data.title || '라이트 청년부').trim();
  const body = String(notif.body || data.body || '새 알림이 도착했습니다.').trim();
  const tag = String(notif.tag || data.tag || ('right-youth-push-' + Date.now())).trim();
  const route = String(data.route || 'home').trim() || 'home';
  const baseTargetUrl = String(data.url || './').trim() || './';
  let openUrl = baseTargetUrl;
  try {
    const u = new URL(baseTargetUrl, self.location.href);
    if (route && route !== 'home') u.searchParams.set('push_route', route);
    openUrl = u.href;
  } catch (e3) {}

  event.waitUntil(
    self.registration.showNotification(title, {
      body,
      icon: './icon-192.png?v=311',
      badge: './badge-96.png?v=311',
      tag,
      renotify: true,
      data: { url: openUrl, route, kind: String(data.kind || '') }
    })
  );
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const nData = (event.notification && event.notification.data) ? event.notification.data : {};
  const targetUrl = nData.url ? String(nData.url) : './';
  const route = nData.route ? String(nData.route) : 'home';
  event.waitUntil(
    clients.matchAll({ type: 'window', includeUncontrolled: true }).then((clientList) => {
      for (const client of clientList) {
        if ('focus' in client) {
          try { client.postMessage({ type: 'PUSH_NAVIGATE', route }); } catch (e) {}
          return client.focus();
        }
      }
      if (clients.openWindow) return clients.openWindow(targetUrl);
    })
  );
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});
