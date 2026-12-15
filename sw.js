const CACHE = "vong-det-v3";
 
const SHELL = [
  "./",
  "./index.html",
  "./style.css",
  "./app.js",
  "./data.json",
  "./manifest.webmanifest",
  "./icon.svg"
];
 
const XLSX_CDN =
  "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
 
const XLSX_LOCAL = new URL(
  "./xlsx.full.min.js",
  self.registration.scope
).href;
 
// Cai dat va tai thu vien Excel
self.addEventListener("install", event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
 
    await cache.addAll(SHELL);
 
    try {
      const response = await fetch(XLSX_CDN, {
        mode: "cors",
        cache: "no-cache"
      });
 
      if (response.ok) {
        await cache.put(XLSX_LOCAL, response);
      }
    } catch (error) {
      console.log("Chua tai duoc thu vien Excel:", error);
    }
 
    await self.skipWaiting();
  })());
});
 
// Kich hoat phien ban moi
self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
 
    await Promise.all(
      keys
        .filter(key => key !== CACHE)
        .map(key => caches.delete(key))
    );
 
    await self.clients.claim();
  })());
});
 
// Xu ly tai trang va thu vien Excel
self.addEventListener("fetch", event => {
  const request = event.request;
 
  if (request.method !== "GET") return;
 
  const url = new URL(request.url);
 
  if (
    url.origin === self.location.origin &&
    url.pathname.endsWith("/xlsx.full.min.js")
  ) {
    event.respondWith((async () => {
      const cached = await caches.match(XLSX_LOCAL);
 
      if (cached) return cached;
 
      try {
        const response = await fetch(XLSX_CDN, {
          mode: "cors"
        });
 
        if (response.ok) {
          const cache = await caches.open(CACHE);
          await cache.put(XLSX_LOCAL, response.clone());
        }
 
        return response;
      } catch (error) {
        return new Response(
          "Khong tai duoc thu vien Excel. Hay ket noi Internet va tai lai ung dung.",
          { status: 503 }
        );
      }
    })());
 
    return;
  }
 
  event.respondWith(
    caches.match(request).then(cached => {
      if (cached) return cached;
 
      return fetch(request).then(response => {
        if (url.origin === self.location.origin) {
          const copy = response.clone();
 
          caches.open(CACHE).then(cache => {
            cache.put(request, copy);
          });
        }
 
        return response;
      }).catch(() => caches.match("./index.html"));
    })
  );
});

