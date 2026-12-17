/* 旅程規劃 service worker：HTML 網路優先（不拿舊版），靜態檔快取優先，離線可開啟看本機資料 */
var CACHE = 'trip-planner-v3';
var ASSETS = ['./', 'index.html', 'manifest.json', 'icon-192.png', 'icon-512.png',
  'ledger.html', 'ledger-manifest.json', 'icon-ledger-192.png', 'icon-ledger-512.png'];

self.addEventListener('install', function (e) {
  e.waitUntil(
    caches.open(CACHE).then(function (c) { return c.addAll(ASSETS); })
      .then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.filter(function (k) { return k !== CACHE; })
        .map(function (k) { return caches.delete(k); }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var url = new URL(req.url);
  if (url.origin !== self.location.origin) return; // 同步 API、天氣、圖片走網路，不快取

  var isHtml = req.mode === 'navigate' ||
    url.pathname.endsWith('/') || url.pathname.endsWith('.html');
  if (isHtml) {
    // 網路優先：有網路拿最新版並更新快取，離線用快取開啟
    e.respondWith(
      fetch(req).then(function (res) {
        var copy = res.clone();
        caches.open(CACHE).then(function (c) { c.put(url.pathname, copy); });
        return res;
      }).catch(function () {
        return caches.match(url.pathname, { ignoreSearch: true });
      })
    );
    return;
  }
  // 靜態檔（圖示、manifest）快取優先
  e.respondWith(
    caches.match(req, { ignoreSearch: true }).then(function (hit) {
      return hit || fetch(req).then(function (res) {
        var copy = res.clone();
        caches.open(CACHE).then(function (c) { c.put(req, copy); });
        return res;
      });
    })
  );
});
