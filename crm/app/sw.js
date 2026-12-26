// Сторінка завжди береться з мережі, дані не кешуються. Кеш потрібен лише без інтернету.
const C='lk-crm-1';
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.add('./')));self.skipWaiting();});
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
self.addEventListener('fetch',e=>{if(e.request.mode==='navigate')e.respondWith(fetch(e.request).then(r=>{const x=r.clone();caches.open(C).then(c=>c.put('./',x));return r;}).catch(()=>caches.match('./')));});
