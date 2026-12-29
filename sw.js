/* SI-MONA — Service Worker. Aset statis: cache dulu + segarkan di latar. Navigasi: jaringan dulu, cadangan offline.
   Permintaan ke Google Apps Script (API) TIDAK PERNAH di-cache. Naikkan VERSI setiap rilis. */
var VERSI = 'simona-v2.5.0';
var ASET = ['./', './index.html', './css/style.css?v=2.5.0', './js/config.js?v=2.5.0', './js/charts.js?v=2.5.0', './js/parser.js?v=2.5.0', './js/sibuk-kas.js?v=2.5.0', './js/sibuk-impor.js?v=2.5.0', './js/sibuk-unduh.js?v=2.5.0', './js/sibuk.js?v=2.5.0', './js/app.js?v=2.5.0', './manifest.json', './icons/icon-192.png', './icons/icon-512.png', './icons/favicon-32.png', './img/gedung.jpg', './img/logo-terang.png', './img/logo-gelap.png'];
self.addEventListener('install', function (e) { e.waitUntil(caches.open(VERSI).then(function (c) { return c.addAll(ASET); }).then(function () { return self.skipWaiting(); })); });
self.addEventListener('activate', function (e) { e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k !== VERSI; }).map(function (k) { return caches.delete(k); })); }).then(function () { return self.clients.claim(); })); });
self.addEventListener('fetch', function (e) {
  var req = e.request, url = new URL(req.url);
  if (req.method !== 'GET') return;                                                     // POST ke API langsung ke jaringan
  if (/script\.google(usercontent)?\.com$/.test(url.hostname)) return;                  // API GAS tidak pernah di-cache
  if (url.pathname.indexOf('/js/config.js') >= 0) { e.respondWith(fetch(req).catch(function () { return caches.match(req, { ignoreSearch: true }); })); return; }
  if (req.mode === 'navigate') { e.respondWith(fetch(req).then(function (r) { var c = r.clone(); caches.open(VERSI).then(function (ca) { ca.put('./index.html', c); }); return r; }).catch(function () { return caches.match('./index.html'); })); return; }
  e.respondWith(caches.open(VERSI).then(function (c) {
    return c.match(req).then(function (hit) {
      var jar = fetch(req).then(function (r) { if (r && (r.ok || r.type === 'opaque')) c.put(req, r.clone()); return r; }).catch(function () { return hit; });
      return hit || jar;
    });
  }));
});
