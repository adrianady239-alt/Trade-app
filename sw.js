/* Trade App — service worker.
   Scopul: aplicația pornește și fără internet.
   Strategie: pagina se ia din rețea când se poate (ca să primești versiunile noi)
   și din memorie când nu se poate. Restul fișierelor: din memorie, actualizate în fundal. */
var C = "tradeapp-v1";

self.addEventListener("install", function (e) {
  self.skipWaiting();
  e.waitUntil(
    caches.open(C).then(function (c) {
      return c.addAll(["./", "./index.html"]).catch(function () { return null; });
    })
  );
});

self.addEventListener("activate", function (e) {
  e.waitUntil(
    caches.keys().then(function (ks) {
      return Promise.all(ks.map(function (k) { return k === C ? null : caches.delete(k); }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener("message", function (e) {
  if (e.data === "skipWaiting") self.skipWaiting();
});

function esteDocument(req) {
  return req.mode === "navigate" ||
    (req.headers.get("accept") || "").indexOf("text/html") >= 0;
}

self.addEventListener("fetch", function (e) {
  var req = e.request;
  if (req.method !== "GET") return;

  var url;
  try { url = new URL(req.url); } catch (err) { return; }
  /* Google Sheets și cititorul de text nu se țin niciodată în memorie */
  if (url.origin !== self.location.origin) return;

  if (esteDocument(req)) {
    e.respondWith(
      fetch(req).then(function (r) {
        if (r && r.ok) {
          var copie = r.clone();
          caches.open(C).then(function (c) { c.put("./index.html", copie); });
        }
        return r;
      }).catch(function () {
        return caches.match("./index.html").then(function (r) {
          return r || caches.match("./") || new Response(
            "<meta charset=utf-8><body style=\"background:#0A0E15;color:#EDF3FA;font:16px -apple-system,sans-serif;padding:28px\">" +
            "<h2>Trade App</h2><p>Nu am internet și nu am încă o copie salvată. " +
            "Deschide aplicația o dată cu internet și după aia merge și offline.</p>",
            { headers: { "Content-Type": "text/html; charset=utf-8" } });
        });
      })
    );
    return;
  }

  e.respondWith(
    caches.match(req).then(function (hit) {
      var net = fetch(req).then(function (r) {
        if (r && r.ok && r.type === "basic") {
          var copie = r.clone();
          caches.open(C).then(function (c) { c.put(req, copie); });
        }
        return r;
      }).catch(function () { return hit; });
      return hit || net;
    })
  );
});
