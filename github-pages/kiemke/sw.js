const ZX='https://cdn.jsdelivr.net/npm/@zxing/browser@0.1.5/umd/zxing-browser.min.js';
const FILES=['./','camera-core.js','kiemke.js'];
self.addEventListener('install',e=>e.waitUntil(caches.open('kk-v1').then(async c=>{await c.addAll(FILES);await c.put(ZX,await fetch(ZX,{mode:'no-cors'}))})));
self.addEventListener('fetch',e=>{
  const u=e.request.url;
  if(u===ZX)return e.respondWith(caches.match(u).then(r=>r||fetch(e.request)));
  if(e.request.method!=='GET'||!u.startsWith(self.registration.scope))return;
  e.respondWith(fetch(e.request).then(r=>{if(r.ok){const x=r.clone();caches.open('kk-v1').then(c=>c.put(e.request,x))}return r}).catch(()=>caches.match(e.request,{ignoreSearch:true})));
});
