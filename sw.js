const CACHE='staff-rnr-v12';
const FILES=['./','./index.html','./index_staff_rnr.html','./manifest.json','./icon-192.png','./icon-512.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILES)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('staff-rnr-')&&x!==CACHE).map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
// 온라인이면 최신 화면, 오프라인이면 저장본. 구글 서버(GAS) 요청은 건드리지 않음
self.addEventListener('fetch',e=>{const r=e.request;if(r.method!=='GET'||new URL(r.url).origin!==location.origin)return;
e.respondWith(fetch(r).then(res=>{if(res.ok){const c=res.clone();caches.open(CACHE).then(x=>x.put(r,c))}return res}).catch(()=>caches.match(r,{ignoreSearch:true})))});
