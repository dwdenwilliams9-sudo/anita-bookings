/* App shell only: client records never pass through this cache. */
const C='vital-bookings-30',F=['./','index.html','core.js','files.js','app.js','app.css','logo.png','logo-vital.png','manifest.webmanifest','icon-192.png','vendor/exceljs.min.js','vendor/jspdf.umd.min.js','vendor/fonts.js','offline.html'];
/* Each version is stored whole and served from the device first, so the app opens at once with no, or bad, internet. */
self.addEventListener('install',e=>e.waitUntil(caches.open(C).then(c=>c.addAll(F.map(f=>new Request(f,{cache:'reload'})))).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('vital-bookings')&&x!==C).map(x=>caches.delete(x)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==location.origin)return;
e.respondWith(caches.open(C).then(c=>c.match(e.request,{ignoreSearch:true}).then(r=>r||fetch(e.request).catch(()=>e.request.mode==='navigate'?c.match('index.html'):Response.error()))))});
