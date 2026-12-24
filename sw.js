const version='minha-saude-v13';
const assets=['./','./index.html','./manifest.json','./icon.svg','./app.css'];
self.addEventListener('install',e=>e.waitUntil((async()=>{
  const cache=await caches.open(version);
  await cache.addAll(assets.map(x=>new Request(x,{cache:'reload'})));
})()));
self.addEventListener('activate',e=>e.waitUntil((async()=>{
  for(const k of await caches.keys())if(/^minha-saude-v\d+$/.test(k)&&k!==version)await caches.delete(k);
  await self.clients.claim();
})()));
self.addEventListener('fetch',e=>{
  const r=e.request;
  const url=new URL(r.url);
  if(r.mode==="navigate"&&url.search&&assets.slice(0,2).some(a=>new URL(a,self.registration.scope).href===url.origin+url.pathname)){
    e.respondWith(fetch(r).catch(()=>caches.open(version).then(c=>c.match("./index.html"))));return;
  }
  if(r.method!=='GET'||!(assets.some(a=>new URL(a,self.registration.scope).href===r.url)))return;
  e.respondWith(caches.open(version).then(async c=>(await c.match(r))||fetch(r)));
});
