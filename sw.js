var CACHE = 'crm-pompa-asad-v2';
var ASET = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'og-image.png'];
self.addEventListener('install', function(e) {
  e.waitUntil(caches.open(CACHE).then(function(c) { return c.addAll(ASET); }).then(function() { return self.skipWaiting(); }));
});
self.addEventListener('activate', function(e) {
  e.waitUntil(caches.keys().then(function(keys) {
    return Promise.all(keys.filter(function(k) { return k !== CACHE; }).map(function(k) { return caches.delete(k); }));
  }).then(function() { return self.clients.claim(); }));
});
self.addEventListener('fetch', function(e) {
  if (e.request.method !== 'GET') return;
  var url = new URL(e.request.url);
  var statis = /\.(png|webmanifest)$/.test(url.pathname);
  if (statis) {
    // ikon/manifest: cache dulu (seketika), segarkan di belakang
    e.respondWith(caches.match(e.request).then(function(cached) {
      var segar = fetch(e.request).then(function(r) {
        var salin = r.clone();
        caches.open(CACHE).then(function(c) { c.put(e.request, salin); });
        return r;
      }).catch(function() { return cached; });
      return cached || segar;
    }));
    return;
  }
  e.respondWith(fetch(e.request).then(function(r) {
    var salin = r.clone();
    caches.open(CACHE).then(function(c) { c.put(e.request, salin); });
    return r;
  }).catch(function() { return caches.match(e.request); }));
});
