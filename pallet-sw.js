// 棧板排板 PWA 離線快取：只快取排板頁本身，登入頁(index)等其他頁面不攔截、不寫入排板快取。
// v4 修復 iPhone Safari 斷網開不了（2026-12-24）：
//  1) 預快取改逐檔容錯：舊版 cache.addAll 任一檔失敗整批安裝失敗，SW 永不啟用，
//     斷網導覽沒人攔截，Safari 直接顯示「尚未連接網際網路」。
//  2) 預快取加入 CDN（Tailwind/xlsx/FontAwesome/Google字型CSS）：舊版只靠執行時快取，
//     首次載入時 SW 尚未接管，CDN 沒進快取，離線開頁也會缺樣式/缺 xlsx。
//  3) 導覽改快取優先+背景更新：斷網（尤其連著無外網的 Wi-Fi）不等 fetch 逾時，立即開頁。
const CACHE = "wms-pallet-v5-20261224";
const PAGE = "./pallet_planning.html";
const PRECACHE = [PAGE, "./pallet-planning.js", "./auth-guard.js",
  "./supabase-config.js", "./wms-version.js", "./pallet-manifest.webmanifest", "./pallet-icon.svg",
  "https://cdn.jsdelivr.net/npm/@tailwindcss/browser@4.1.12",
  "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",
  "https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css",
  "https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700;900&display=swap"];
self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => Promise.all(PRECACHE.map((u) =>
    fetch(new Request(u, { cache: "reload" })).then((r) => {
      if (r.ok || r.type === "opaque") return c.put(u, r);
    }).catch(() => {})
  ))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== "GET" || url.hostname.endsWith(".supabase.co")) return;
  if (e.request.mode === "navigate") {
    if (!url.pathname.endsWith("/pallet_planning.html")) return;
    e.respondWith(caches.match(PAGE).then((hit) => {
      const update = fetch(e.request).then((r) => {
        if (r.ok) { const copy = r.clone(); caches.open(CACHE).then((c) => c.put(PAGE, copy)); }
        return r;
      });
      if (hit) { e.waitUntil(update.catch(() => {})); return hit; }
      return update;
    }));
    return;
  }
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request).then((r) => {
    if (r.ok || r.type === "opaque") { const copy = r.clone(); caches.open(CACHE).then((c) => c.put(e.request, copy)); }
    return r;
  })));
});
