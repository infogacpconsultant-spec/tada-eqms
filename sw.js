/* TADA eQMS service worker: app works offline after first visit.
   Farm data is NOT stored here; it stays in the browser's localStorage on each device. */
const VER='tada-eqms-v7';
const CORE=['./','./index.html','./manifest.webmanifest','./i18n.js','./icons/icon-192.png','./icons/icon-512.png','./icons/icon-maskable-512.png','./icons/apple-touch-icon.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(VER).then(c=>c.addAll(CORE)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==VER).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
const timeout=(p,ms)=>new Promise((ok,no)=>{const t=setTimeout(()=>no(new Error('timeout')),ms);p.then(r=>{clearTimeout(t);ok(r)},e=>{clearTimeout(t);no(e)})});
self.addEventListener('fetch',e=>{
  const r=e.request;if(r.method!=='GET')return;
  const u=new URL(r.url);
  // App page: network first (get updates when online), fall back to cache when offline or slow
  if(r.mode==='navigate'||(u.origin===location.origin&&/\/(index\.html)?$/.test(u.pathname))){
    e.respondWith(timeout(fetch(r),5000).then(res=>{if(res.ok){const c=res.clone();caches.open(VER).then(x=>x.put('./index.html',c))}return res})
      .catch(()=>caches.match('./index.html',{ignoreSearch:true}).then(x=>x||caches.match('./'))));return}
  // Own files and Google Fonts: cache first, refresh in background
  if(u.origin===location.origin||/fonts\.(googleapis|gstatic)\.com$/.test(u.hostname)){
    e.respondWith(caches.match(r).then(hit=>{const net=fetch(r).then(res=>{if(res&&(res.ok||res.type==='opaque')){const c=res.clone();caches.open(VER).then(x=>x.put(r,c))}return res}).catch(()=>hit);return hit||net}));
  }
});
