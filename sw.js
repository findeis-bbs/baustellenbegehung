const V='begehung-v6';
const SHELL=['./','index.html','sync.js','manifest.webmanifest','logo.png','vendor/jspdf.umd.min.js','vendor/msal-browser.min.js','icon-180.png','icon-192.png','icon-512.png','fonts/Barlow-400-latin-ext.woff2','fonts/Barlow-400-latin.woff2','fonts/Barlow-500-latin-ext.woff2','fonts/Barlow-500-latin.woff2','fonts/Barlow-600-latin-ext.woff2','fonts/Barlow-600-latin.woff2','fonts/BarlowCondensed-600-latin-ext.woff2','fonts/BarlowCondensed-600-latin.woff2','fonts/BarlowCondensed-700-latin-ext.woff2','fonts/BarlowCondensed-700-latin.woff2','fonts/fonts.css'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(V).then(c=>c.addAll(SHELL.map(u=>new Request(u,{cache:'reload'})))).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==V).map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
// Nur die App selbst wird zwischengespeichert. Anmeldung und Microsoft-Daten gehen nie durch den Cache.
self.addEventListener('fetch',e=>{
  const r=e.request;if(r.method!=='GET')return;
  const u=new URL(r.url);
  if(u.origin!==self.location.origin)return;
  e.respondWith(caches.open(V).then(async c=>{
    const hit=await c.match(r,{ignoreSearch:true});
    const net=fetch(r.url,{cache:'no-cache'}).then(res=>{if(res&&(res.ok||res.type==='opaque'))c.put(r,res.clone());return res}).catch(()=>hit);
    return hit||net;
  }));
});
