/* App shell only: client records never pass through this cache. */
const C='vital-bookings-42',F=['./','index.html','core.js','files.js','bank.js','app.js','app.css','logo.png','logo-vital.png','manifest.webmanifest','anita-icon-192.png','vendor/exceljs.min.js','vendor/jspdf.umd.min.js','vendor/fonts.js','vendor/pdf.min.js','vendor/pdf.worker.min.js','offline.html','how-to.html'];
/* Each version is stored whole and served from the device first, so the app opens at once with no, or bad, internet. */
// Offline store of this app only. It is kept in this app's own database, not in the shared browser cache:
// all apps on this web address share that cache, and another app's update could empty it.
const DBN = 'offline ' + new URL(self.registration.scope).pathname;
const db = () => new Promise((ok, no) => { const r = indexedDB.open(DBN, 1); r.onupgradeneeded = () => r.result.createObjectStore('f'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
const tx = async (mode, fn) => { const d = await db(); try { return await new Promise((ok, no) => { const t = d.transaction('f', mode), q = fn(t.objectStore('f')); t.oncomplete = () => ok(q && q.result); t.onerror = t.onabort = () => no(t.error); }); } finally { d.close(); } };
const getF = k => tx('readonly', s => s.get(k)).catch(() => undefined), keysF = () => tx('readonly', s => s.getAllKeys()).catch(() => []);
const asRes = f => new Response(f.b, { headers: { 'Content-Type': f.t || 'application/octet-stream' } });
async function putF(k, res) { const e = res.headers.get('etag') || '', t = res.headers.get('content-type') || ''; if (e) { const old = await getF(k); if (old && old.e === e) return; } const b = await res.arrayBuffer(); await tx('readwrite', s => s.put({ b, t, e }, k)); }
const within = (p, ms) => Promise.race([p, new Promise((_, no) => setTimeout(() => no(new Error('slow')), ms))]);
const P0=C+' ',keyOf=u=>P0+u.pathname.replace(/\/$/,'/index.html'),at=f=>new URL(f,self.registration.scope);
const save=async f=>{const r=await fetch(at(f).href,{cache:'reload'});if(!r.ok)throw new Error(f);await putF(keyOf(at(f)),r)};
const heal=async()=>{const h=new Set(await keysF());await Promise.all(F.filter(f=>f!=='./'&&!h.has(keyOf(at(f)))).map(save))};
self.addEventListener('install',e=>e.waitUntil(Promise.all(F.filter(f=>f!=='./').map(save)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(keysF().then(ks=>tx('readwrite',s=>{ks.filter(k=>!String(k).startsWith(P0)).forEach(k=>s.delete(k))})).then(()=>caches.keys()).then(k=>Promise.all(k.filter(x=>x.startsWith('vital-bookings')).map(x=>caches.delete(x)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==location.origin||/\.(mp4|pdf)$/.test(u.pathname))return; // the video and guide always come straight from the web

e.respondWith((async()=>{const nav=e.request.mode==='navigate';if(nav)e.waitUntil(heal().catch(()=>{}));const f=await getF(keyOf(u))||(nav&&await getF(keyOf(at('index.html'))));return f?asRes(f):fetch(e.request)})())});
