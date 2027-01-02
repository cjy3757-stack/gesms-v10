const CACHE='gesms-v12:'+self.registration.scope+':20270102-1';
const STATIC=['./','./attendance-index.json','./index.html','./year-context.js','./version.js','./data.js','./service-data.js','./office-data.js','./prayer-static-data.js','./office-excel.js','./prayer-excel-v10.8.js','./jszip.min.js','./member-excel.js','./stats-v10.7.3.js','./finance-data.js','./manifest.webmanifest','./logo.png','./icon-192.png','./icon-512.png','./years/2027/service-data.js','./years/2027/office-data.js','./years/2027/prayer-static-data.js','./years/2027/finance-data.js','./years/2027/GESMS_군우명단.xlsx','./years/2027/기도_식사_전도_봉사일정.xlsx'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(STATIC)));self.skipWaiting()});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k!==CACHE&&(k.startsWith('gesms-v12:'+self.registration.scope+':')||(self.registration.scope.endsWith('/gesms-v10/')&&k==='gesms-v11-2-3-clean-20260906'))).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET'||!e.request.url.startsWith(self.registration.scope))return;
  e.respondWith((async()=>{
    const c=await caches.open(CACHE);
    try{
      const r=await fetch(e.request,{cache:'no-store'});
      if(r.ok)await c.put(e.request,r.clone());
      return r;
    }catch(err){
      return await c.match(e.request,{ignoreSearch:true})||(e.request.mode==='navigate'?await c.match('./index.html'):null)||new Response('',{status:503});
    }
  })());
});
