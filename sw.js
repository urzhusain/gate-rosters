/* Security Control: speeds up opening the app on phones. Keeps the app page, settings file and images on the device.
 * The page and config.js are fetched fresh from the network first (falls back to the saved copy if the network is slow or off).
 * Backend calls (script.google.com) are never touched here. */
var V = 'sc-shell-v1';
self.addEventListener('install', function (e) {
  self.skipWaiting();
  e.waitUntil(caches.open(V).then(function (c) {
    return Promise.all(['supervisor/', 'supervisor/config.js', 'config.js', 'assets/logo-white.png', 'assets/icon-180.png'].map(function (u) { return c.add(new Request(u, { cache: 'reload' })).catch(function () {}); }));
  }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k !== V; }).map(function (k) { return caches.delete(k); })); }).then(function () { return self.clients.claim(); }));
});
function networkFirst(req, ms) {
  return caches.open(V).then(function (c) {
    return new Promise(function (resolve) {
      var done = false, timer = setTimeout(function () { c.match(req, { ignoreSearch: true }).then(function (m) { if (m && !done) { done = true; resolve(m); } }); }, ms);
      fetch(req, { cache: 'no-cache' }).then(function (r) {
        clearTimeout(timer);
        if (r && r.ok) { c.put(req, r.clone()); }
        if (!done) { done = true; resolve(r); }
      }).catch(function () {
        clearTimeout(timer);
        c.match(req, { ignoreSearch: true }).then(function (m) { if (!done) { done = true; resolve(m || Response.error()); } });
      });
    });
  });
}
function cacheFirst(req) {
  return caches.open(V).then(function (c) {
    return c.match(req, { ignoreSearch: true }).then(function (m) {
      if (m) return m;
      return fetch(req).then(function (r) { if (r && r.ok) c.put(req, r.clone()); return r; });
    });
  });
}
function swr(req) {
  return caches.open(V).then(function (c) {
    return c.match(req).then(function (m) {
      var f = fetch(req).then(function (r) { if (r && (r.ok || r.type === 'opaque')) c.put(req, r.clone()); return r; }).catch(function () { return m; });
      return m || f;
    });
  });
}
self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var u = new URL(req.url);
  if (u.hostname === 'fonts.googleapis.com' || u.hostname === 'fonts.gstatic.com') { e.respondWith(swr(req)); return; }
  if (u.origin !== self.location.origin) return;
  var p = u.pathname;
  if (/\/gate-rosters\/assets\//.test(p)) { e.respondWith(cacheFirst(req)); return; }
  if (/\/gate-rosters\/(supervisor\/(index\.html|config\.js)?|config\.js)$/.test(p)) { e.respondWith(networkFirst(req, 2500)); return; }
});
