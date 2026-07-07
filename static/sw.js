// 缺失回報系統 Service Worker - 離線快取
// 策略: 快取優先、背景更新 (stale-while-revalidate)
// 頁面永遠秒開，有網路時在背景默默更新快取，下次開啟就是新版
const CACHE_NAME = "defect-app-v2";
const CACHED_URLS = ["/", "/static/manifest.json", "/static/icon-192.png"];

self.addEventListener("install", (e) => {
  e.waitUntil(
    caches.open(CACHE_NAME).then(cache => cache.addAll(CACHED_URLS))
  );
  self.skipWaiting();
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== "GET") return;

  // API 請求走網路，3秒逾時，不快取（前端有離線暫存機制）
  if (url.pathname.startsWith("/api/")) {
    e.respondWith(fetchWithTimeout(e.request, 3000));
    return;
  }

  // 頁面/靜態資源: 有快取就立刻回，背景更新
  e.respondWith(
    caches.match(e.request, { ignoreSearch: true }).then(cached => {
      const fetchAndUpdate = fetchWithTimeout(e.request, 5000)
        .then(res => {
          if (res && res.ok) {
            const clone = res.clone();
            caches.open(CACHE_NAME).then(cache => cache.put(e.request, clone));
          }
          return res;
        })
        .catch(() => cached); // 網路失敗時退回快取

      return cached || fetchAndUpdate;
    })
  );
});

function fetchWithTimeout(request, ms) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error("timeout")), ms);
    fetch(request).then(res => { clearTimeout(timer); resolve(res); },
                        err => { clearTimeout(timer); reject(err); });
  });
}
