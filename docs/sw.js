const V='cr-v13',SHELL=['./','index.html','engine.js','more.js','reader.js','case.js','laws.js','kbmatch.js','finder.js','desk.js','desk.css','kb/index.json','kb/finder_eval.json','mt-worker.js','manifest.json','icon180.png','https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js'];
// 只快取本站與程式庫 CDN；翻譯模型由翻譯程式自己的快取管理（不重複存）。這個網站不會把契約內容送出去。
const OK=u=>u.origin===location.origin||/^(cdnjs\.cloudflare\.com|cdn\.jsdelivr\.net)$/.test(u.hostname);
self.addEventListener('install',e=>{e.waitUntil(caches.open(V).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==V&&/^cr-/.test(k)).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{if(e.request.method!=='GET')return;const u=new URL(e.request.url);if(!OK(u))return;e.respondWith(fetch(e.request).then(r=>{if(r.ok){const c=r.clone();caches.open(V).then(x=>x.put(e.request,c))}return r}).catch(()=>caches.match(e.request,{ignoreSearch:true})))});
