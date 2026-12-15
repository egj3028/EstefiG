const C='estefig-v1',F=['./','index.html','manifest.webmanifest'];
self.addEventListener('install',e=>e.waitUntil(caches.open(C).then(c=>c.addAll(F))));
self.addEventListener('fetch',e=>{if(e.request.url.includes('script.google'))return;
e.respondWith(fetch(e.request).catch(()=>caches.match(e.request)));});
