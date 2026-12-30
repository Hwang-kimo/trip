/**
 * 여행 일정 앱 — 서비스 워커 (빠른 실행 + 오프라인)
 * · 앱 파일: 저장본으로 즉시 열고, 뒤에서 최신 파일을 받아 둠 → 바뀌었으면 화면에 [새로고침] 알림
 * · 엑셀 도구(cdnjs): 한 번 받으면 저장해 두고 사용
 * · 구글 시트 저장(POST)·환율 조회는 건드리지 않음
 * 앱을 고친 뒤에는 CACHE 이름의 날짜를 바꾸면 옛 저장분이 정리됩니다.
 */
const CACHE = 'travel-2026-12-30';
const ASSETS = ['./', './index.html', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'];

self.addEventListener('install', e => {
  // 브라우저 HTTP 캐시를 거치지 않고 새로 받아 저장
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS.map(u => new Request(u, { cache: 'reload' })))));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

/** 화면(index.html)이 바뀌었으면 열린 창에 알림 (막 열리는 창은 아직 못 받을 수 있어, 창이 물어보면 다시 알려 줌) */
let PENDING = false;
async function notifyIfChanged(oldRes, newRes) {
  if (!oldRes || !newRes) return;
  const [a, b] = await Promise.all([oldRes.text(), newRes.text()]);
  if (a === b) return;
  PENDING = true;
  (await self.clients.matchAll({ type: 'window' })).forEach(c => c.postMessage('app-updated'));
}
self.addEventListener('message', e => { if (e.data === 'ask-update' && PENDING) { PENDING = false; e.source.postMessage('app-updated'); } });

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  if (url.origin === self.location.origin) {
    const isPage = req.mode === 'navigate' || /\/(index\.html)?$/.test(url.pathname);
    const key = isPage ? './index.html' : req;
    e.respondWith((async () => {
      const cache = await caches.open(CACHE);
      const hit = await cache.match(key, { ignoreSearch: true });
      const old = hit && isPage ? hit.clone() : null;          // 화면에 보낸 뒤에는 복제할 수 없으므로 먼저 복제
      const net = fetch(req, { cache: 'no-cache' }).then(async res => {
        if (res && res.ok && res.type === 'basic') {
          if (old) await notifyIfChanged(old, res.clone());
          await cache.put(key, res.clone());
        }
        return res;
      });
      if (hit) { e.waitUntil(net.catch(() => {})); return hit; }      // 저장본 즉시 → 뒤에서 갱신
      return net.catch(async () => (await cache.match('./index.html')) || Response.error());
    })());
  } else if (url.hostname === 'cdnjs.cloudflare.com') {
    // 엑셀 도구: 저장본 우선
    e.respondWith(caches.match(req).then(m => m || fetch(req).then(res => { if (res && res.ok) { const c = res.clone(); caches.open(CACHE).then(x => x.put(req, c)); } return res; })));
  }
});
