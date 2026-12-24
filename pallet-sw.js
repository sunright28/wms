// 棧板排板 PWA 離線快取：只快取排板頁本身，登入頁(index)等其他頁面不攔截、不寫入排板快取。
// v3 修復：v2 的 navigate 處理攔截所有頁面導覽，並把回應覆寫進 pallet_planning.html 快取，
// 使用者登入後快取被登入頁污染，斷網重開排板頁就變成登入畫面。
const CACHE = "wms-pallet-v3-20261224";
const PAGE = "./pallet_planning.html";
const PRECACHE = [PAGE, "./pallet-planning.js", "./auth-guard.js",
  "./supabase-config.js", "./wms-version.js", "./pallet-manifest.webmanifest", "./pallet-icon.svg"];
self.addEventListener("install", (e) => {
  // cache:"reload" 繞過 HTTP 快取，確保預快取抓到的是最新排板頁
  e.waitUntil(caches.open(CACHE)
    .then((c) => c.addAll(PRECACHE.map((u) => new Request(u, { cache: "reload" }))))
    .then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  // 刪除舊版快取（含已被登入頁污染的 v2）
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== "GET" || url.hostname.endsWith(".supabase.co")) return; // API/Auth/Storage 直連
  if (e.request.mode === "navigate") {
    // 只處理排板頁導覽；登入頁等其他頁面完全不攔截
    if (!url.pathname.endsWith("/pallet_planning.html")) return;
    e.respondWith(fetch(e.request).then((r) => {
      if (r.ok) { const copy = r.clone(); caches.open(CACHE).then((c) => c.put(PAGE, copy)); }
      return r;
    }).catch(() => caches.match(PAGE)));
    return;
  }
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request).then((r) => {
    if (r.ok || r.type === "opaque") { const copy = r.clone(); caches.open(CACHE).then((c) => c.put(e.request, copy)); }
    return r;
  })));
});
