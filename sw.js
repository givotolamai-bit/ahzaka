// Keeps the app page on the phone so it opens fast; data always comes fresh from the maintenance sheet.
const V='ahz-3';
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(V).then(c=>c.addAll(['./','manifest.json','icon-192.png','farm.webp'])))});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('ahz-')&&x!==V).map(x=>caches.delete(x)))).then(()=>clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==location.origin)return;
e.respondWith(fetch(e.request).then(n=>{if(n.ok){const k=n.clone();caches.open(V).then(c=>c.put(e.request,k))}return n}).catch(()=>caches.match(e.request,{ignoreSearch:true}).then(r=>r||caches.match('./'))))});

self.addEventListener('push',e=>e.waitUntil((async()=>{
  const r=await caches.match('who',{cacheName:'who'}).catch(()=>null),m=r&&await r.text()==='m';
  await self.registration.showNotification(m?'עדכון מהעובד':'มีงานซ่อมใหม่',{body:m?'יש דיווח חדש על משימת אחזקה':'משימת אחזקה חדשה',icon:'icon-192.png',badge:'icon-192.png',tag:'ahz',renotify:true,dir:m?'rtl':'ltr',vibrate:[200,100,200]});
})()));
self.addEventListener('notificationclick',e=>{e.notification.close();e.waitUntil(clients.matchAll({type:'window',includeUncontrolled:true}).then(l=>{const c=l.find(x=>x.url.startsWith(self.registration.scope));return c?c.focus():clients.openWindow('./')}))});
