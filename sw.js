const CACHE="vong-det-v6";
const SHELL=["./","./index.html","./style.css","./app.js","./data.json","./manifest.webmanifest","./icon.svg"];
const XLSX_CDN="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
const XLSX_ALT="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
const XLSX_LOCAL=new URL("./xlsx.full.min.js",self.registration.scope).href;

async function getXlsx(){
 const cache=await caches.open(CACHE);
 const saved=await cache.match(XLSX_LOCAL);
 if(saved)return saved;
 for(const url of [XLSX_CDN,XLSX_ALT]){
  try{
   const response=await fetch(url,{mode:"cors",cache:"no-cache"});
   if(response.ok){
    await cache.put(XLSX_LOCAL,response.clone());
    return response;
   }
  }catch(err){}
 }
 return new Response("Excel library unavailable. Connect to the Internet and reload.",{status:503,headers:{"Content-Type":"text/plain; charset=utf-8"}});
}
self.addEventListener("install",event=>event.waitUntil((async()=>{
 const cache=await caches.open(CACHE);
 await cache.addAll(SHELL);
 try{await getXlsx();}catch(err){}
 await self.skipWaiting();
})()));
self.addEventListener("activate",event=>event.waitUntil((async()=>{
 const keys=await caches.keys();
 await Promise.all(keys.filter(k=>k!==CACHE).map(k=>caches.delete(k)));
 await self.clients.claim();
})()));
self.addEventListener("fetch",event=>{
 const request=event.request;
 if(request.method!=="GET")return;
 const url=new URL(request.url);
 if(url.origin===self.location.origin && url.pathname.endsWith("/xlsx.full.min.js")){
  event.respondWith(getXlsx());
  return;
 }
 event.respondWith(caches.match(request).then(cached=>cached||fetch(request).then(response=>{
  if(url.origin===self.location.origin && response.ok){
   const copy=response.clone();
   caches.open(CACHE).then(cache=>cache.put(request,copy));
  }
  return response;
 }).catch(()=>caches.match("./index.html"))));
});
