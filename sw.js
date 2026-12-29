// 앱 설치와 오프라인 화면용. 항상 최신 파일을 먼저 받고, 연결이 없을 때만 저장본을 씁니다.
const CACHE = 'edream-v1';
const FILES = ['./', 'index.html', 'admin.html', 'config.js', 'img/logo.png', 'img/m_image.jpg'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  // 상담 데이터(외부 서버)는 저장하지 않습니다.
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(fetch(req).then(res => {
    if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return res;
  }).catch(() => caches.match(req, { ignoreSearch: true })));
});
