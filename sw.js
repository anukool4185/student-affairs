const CACHE='student-sys-v18';
const ASSETS=['./','./index.html','./manifest.json','./icon-192.png','./icon-512.png','./icon-maskable-192.png','./icon-maskable-512.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(ASSETS)).catch(()=>{}));self.skipWaiting();});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==CACHE).map(x=>caches.delete(x)))));self.clients.claim();});
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method!=='GET'||u.origin!==location.origin)return; // API (Apps Script) ไม่แคช
  // เปิดหน้าเว็บ: ขอไฟล์ล่าสุดเสมอ (ไม่ใช้สำเนาเก่าของเบราว์เซอร์) เพื่อให้เปิดแอปแล้วได้เวอร์ชันใหม่ทันที
  const req=e.request.mode==='navigate'?fetch(e.request.url,{cache:'no-cache'}):fetch(e.request);
  e.respondWith(req.then(r=>{const cp=r.clone();caches.open(CACHE).then(c=>c.put(e.request,cp));return r;}).catch(()=>caches.match(e.request)));
});
