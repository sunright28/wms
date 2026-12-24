// 棧板排板 PWA 離線快取：本機頁面/JS 預快取，CDN 執行時快取，Supabase API 永不快取。
const CACHE = "wms-pallet-v2-20261224";
const PRECACHE = ["./pallet_planning.html", "./pallet-planning.js", "./auth-guard.js",
  "./supabase-config.js", "./wms-version.js", "./pallet-manifest.webmanifest", "./pallet-icon.svg"];
self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(PRECACHE)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== "GET" || url.hostname.endsWith(".supabase.co")) return; // API/Auth/Storage 直連
  if (e.request.mode === "navigate") {
    e.respondWith(fetch(e.request).then((r) => {
      const copy = r.clone();
      caches.open(CACHE).then((c) => c.put("./pallet_planning.html", copy));
      return r;
    }).catch(() => caches.match("./pallet_planning.html")));
    return;
  }
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request).then((r) => {
    if (r.ok || r.type === "opaque") { const copy = r.clone(); caches.open(CACHE).then((c) => c.put(e.request, copy)); }
    return r;
  })));
});
