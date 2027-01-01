// 電波がなくても、電波が弱くても、画面がすぐ開くように、画面のファイルを端末にしまっておく。
// 開くときは、しまってあるものをすぐ出す(待ち時間なし)。新しいものは裏で取ってしまっておき、次に開いたときに出る。
const CACHE = 'tango-v3';
const FILES = ['./', 'index.html', 'manifest.webmanifest', 'icon-180.png', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // データ(Apps Script)はさわらない
  const page = e.request.mode === 'navigate';
  const key = page ? './' : e.request;
  const net = fetch(e.request, { cache: 'no-cache' }).then(r => {
    if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(key, copy)); }
    return r;
  });
  const cached = caches.match(key, { ignoreSearch: true }).then(r => r || (page ? caches.match('index.html') : null));
  e.respondWith(cached.then(r => r || net));
  e.waitUntil(net.catch(() => {}));
});
