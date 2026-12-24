// Opens the app with no signal. The newest version always wins when online.
const C='home-rounds';
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(c=>c.add('./')))});
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
self.addEventListener('fetch',e=>{const q=e.request,u=new URL(q.url);if(q.method!=='GET')return;
 if(/^fonts\./.test(u.hostname))return e.respondWith(caches.open(C).then(async c=>await c.match(q)||fetch(q).then(r=>{if(r.ok)c.put(q,r.clone());return r})));
 if(u.origin!==location.origin)return;
 e.respondWith(caches.open(C).then(async c=>{const net=fetch(q).then(r=>{if(r.ok)c.put(q,r.clone());return r}),old=await c.match(q,{ignoreSearch:true})||(q.mode==='navigate'?await c.match('./'):null);
  if(!old)return net;net.catch(()=>{});return Promise.race([net.catch(()=>old),new Promise(f=>setTimeout(()=>f(old),2500))])}))});
