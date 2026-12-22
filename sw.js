/**
 * 여행 일정 앱 — 서비스 워커 (오프라인에서도 앱이 열리도록)
 * · 앱 파일: 인터넷이 되면 최신 파일, 안 되면 저장해 둔 파일
 * · 엑셀 도구(cdnjs): 한 번 받으면 저장해 두고 사용
 * · 구글 시트 저장(POST)·환율 조회는 건드리지 않음
 * 앱을 고친 뒤에는 CACHE 이름의 날짜를 바꾸면 옛 저장분이 정리됩니다.
 */
const CACHE = 'travel-2026-12-22';
const ASSETS = ['./', './index.html', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const put = res => { if (res && res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); } return res; };

  if (url.origin === self.location.origin) {
    // 앱 파일: 네트워크 우선 → 실패 시 저장본
    e.respondWith(fetch(req).then(put).catch(() => caches.match(req, { ignoreSearch: true }).then(m => m || caches.match('./index.html'))));
  } else if (url.hostname === 'cdnjs.cloudflare.com') {
    // 엑셀 도구: 저장본 우선
    e.respondWith(caches.match(req).then(m => m || fetch(req).then(put)));
  }
});
