// Hanya aset statis; API Google tidak pernah di-cache. Jaringan dulu, cache bila offline.
const V='slik-v1';
self.addEventListener('install',e=>{e.waitUntil(caches.open(V).then(c=>c.addAll(['./','./index.html','./manifest.json'])));self.skipWaiting()});
self.addEventListener('fetch',e=>{if(e.request.method!=='GET'||new URL(e.request.url).origin!==location.origin)return;
  e.respondWith(fetch(e.request).then(r=>{const s=r.clone();caches.open(V).then(c=>c.put(e.request,s));return r}).catch(()=>caches.match(e.request)))});
