const C='sales-test-v382-1';
const ASSETS=['.','index.html','admin.html','manifest.webmanifest','icon.svg','icon-192.png','icon-v3.png','form-trong.xlsx','css/fonts.css','js/xlsx.full.min.js','js/pdf-lib.min.js','js/fontkit.min.js','ctv/hakuhodo.xlsx.b64','ctv/tt-27.pdf.b64','ctv/pl27.pdf.b64','ctv/bs.pdf.b64','fonts/LiberationSerif-Regular.ttf.b64','fonts/LiberationSerif-Bold.ttf.b64'];
self.addEventListener('install',e=>e.waitUntil(caches.open(C).then(c=>c.addAll(ASSETS)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==C).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{
 const u=new URL(e.request.url);
 if(e.request.method!=='GET'||u.origin!==location.origin)return;
 e.respondWith(fetch(e.request).then(r=>{const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp));return r}).catch(()=>caches.match(e.request)));
});
