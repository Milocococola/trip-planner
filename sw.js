/* 旅程規劃 service worker：HTML 網路優先但逾時回退快取（離線/弱網不黑屏等），
   靜態檔快取優先，離線可開啟看本機資料 */
var CACHE = 'trip-planner-v4';
var ASSETS = ['./', 'index.html', 'manifest.json', 'icon-192.png', 'icon-512.png',
  'ledger.html', 'ledger-manifest.json', 'icon-ledger-192.png', 'icon-ledger-512.png'];
var HTML_TIMEOUT_MS = 1500;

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
    // 網路優先：1.5 秒內拿到最新版就用並更新快取；
    // 逾時/失敗且有快取就先用快取開啟（新版由 app 內版本檢查接手），
    // 網路請求在背景繼續、完成後仍更新快取，下次開啟就是新版。
    var network = fetch(req).then(function (res) {
      var copy = res.clone();
      caches.open(CACHE).then(function (c) { c.put(url.pathname, copy); });
      return res;
    });
    e.waitUntil(network.catch(function () {}));
    e.respondWith(
      caches.match(url.pathname, { ignoreSearch: true }).then(function (hit) {
        if (!hit) return network;
        return Promise.race([
          network,
          new Promise(function (resolve) {
            setTimeout(function () { resolve(hit); }, HTML_TIMEOUT_MS);
          })
        ]).catch(function () { return hit; });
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
