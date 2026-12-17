/* 오프라인 저장용 서비스 워커.
   앱에서 '지금 저장'을 눌러야 등록되고, 그 뒤로는 저장해 둔 파일을 인터넷 없이도 보여 줍니다.
   AI에게 보내는 요청(POST)은 저장하지 않고 그대로 통과시킵니다. */
const CACHE = 'bikkeut-offline-v1';

self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));

self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET' || new URL(r.url).origin !== location.origin) return;
  e.respondWith(
    fetch(r).then(res => {
      if (res && res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(r, copy)); }
      return res;
    }).catch(() => caches.match(r, { ignoreSearch: true }).then(m => m || caches.match('index.html')))
  );
});
