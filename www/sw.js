// Offline support. Pages: network first (so updates arrive on the next open), cache as fallback.
const C = "rrj-v2";
const SHELL = ["./", "./index.html", "./manifest.webmanifest", "./icon-192.png", "./icon-512.png"];
self.addEventListener("install", e => { e.waitUntil(caches.open(C).then(c => c.addAll(SHELL))); self.skipWaiting(); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== C).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener("fetch", e => {
  const r = e.request;
  if (r.method !== "GET" || new URL(r.url).origin !== location.origin) return;
  const fresh = r.mode === "navigate" || /\.(html|json)$/.test(new URL(r.url).pathname) || new URL(r.url).pathname.endsWith("/");
  if (fresh) {
    e.respondWith((async () => {
      const c = await caches.open(C);
      try {
        const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 5000);
        const res = await fetch(r, { signal: ctl.signal, cache: "no-store" }); clearTimeout(t);
        if (res.ok) c.put(r, res.clone());
        return res;
      } catch (err) {
        return (await c.match(r)) || (await c.match("./index.html")) || Response.error();
      }
    })());
    return;
  }
  e.respondWith(caches.open(C).then(async c => (await c.match(r)) || fetch(r).then(res => { if (res.ok) c.put(r, res.clone()); return res; })));
});
