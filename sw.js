// Keeps the app itself on the device so that it opens without internet. Lecture data is not handled here.
const CACHE='lecture-map-2',FILES=['./','ai.js','manifest.webmanifest','icon-180.png','icon-192.png','icon-512.png'];
const FONTS=['https://fonts.googleapis.com','https://fonts.gstatic.com'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILES)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(n=>n.startsWith('lecture-map-')&&n!==CACHE).map(n=>caches.delete(n)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method!=='GET'||(u.origin!==location.origin&&!FONTS.includes(u.origin)))return;
  const key=e.request.mode==='navigate'?'./':e.request;
  // Open from the saved copy at once, and refresh that copy in the background.
  const fresh=fetch(e.request).then(async r=>{if(r.ok)await(await caches.open(CACHE)).put(key,r.clone());return r});
  e.waitUntil(fresh.catch(()=>{}));
  e.respondWith(caches.match(key).then(hit=>hit||fresh));
});
