// 美吉樂收銀｜離線快取
// 讓瀏覽器把收銀頁（和商品管理頁、QR Code 套件）存一份在電腦裡。
// 有網路時一律抓最新版（更新 GitHub 後馬上生效），斷網或 4 秒沒回應才用存好的版本。
// 雲端後端（script.google.com）和顧客點餐頁不經過這裡。
const CACHE = "meijile-pos-v1";

self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", e => e.waitUntil(self.clients.claim()));

function cacheable(url) {
  if (url.origin === self.location.origin) return /\/(pos|products)\.html$/.test(url.pathname);
  return url.hostname === "cdnjs.cloudflare.com";
}

function networkFirst(req) {
  return new Promise(resolve => {
    let done = false;
    const finish = r => { if (!done && r) { done = true; resolve(r); } };
    const fromCache = () => caches.match(req, {ignoreSearch: true});
    // 4 秒沒回應（網路很慢）就先用存好的版本
    const timer = setTimeout(() => fromCache().then(finish), 4000);
    fetch(req).then(r => {
      if (r && (r.ok || r.type === "opaque")) {
        const copy = r.clone();
        caches.open(CACHE).then(c => c.put(req, copy));
      }
      clearTimeout(timer);
      finish(r);
    }).catch(() => {
      clearTimeout(timer);
      fromCache().then(r => { finish(r || Response.error()); });
    });
  });
}

self.addEventListener("fetch", e => {
  if (e.request.method !== "GET") return;
  const url = new URL(e.request.url);
  if (!cacheable(url)) return;
  e.respondWith(networkFirst(e.request));
});
