var C='records-root-14';
var FILES=['./','index.html','manifest.json','icon-192.png','icon-512.png','lib/xlsx.mini.min.js','lib/jszip.min.js','lib/jsqr.js','lib/htmltoimage.js','lib/jspdf.js',
'fonts/alexandria-arabic-600-normal.woff2','fonts/alexandria-arabic-800-normal.woff2','fonts/alexandria-arabic-900-normal.woff2',
'fonts/alexandria-latin-600-normal.woff2','fonts/alexandria-latin-800-normal.woff2','fonts/alexandria-latin-900-normal.woff2'];
self.addEventListener('install',function(e){e.waitUntil(caches.open(C).then(function(c){return c.addAll(FILES.map(function(u){return new Request(u,{cache:'reload'});}));}).then(function(){return self.skipWaiting();}));});
self.addEventListener('activate',function(e){e.waitUntil(caches.keys().then(function(ks){return Promise.all(ks.filter(function(k){return k.indexOf('records-root-')===0&&k!==C;}).map(function(k){return caches.delete(k);}));}).then(function(){return self.clients.claim();}));});
self.addEventListener('fetch',function(e){
  var r=e.request;if(r.method!=='GET')return;
  var u=new URL(r.url);if(u.origin!==location.origin)return;
  if(r.mode==='navigate'){
    var net=fetch('index.html',{cache:'no-cache'}).then(function(res){if(res.ok){var cp=res.clone();caches.open(C).then(function(c){c.put('index.html',cp);});}return res;});
    e.respondWith(caches.match('index.html').then(function(hit){if(hit){net.catch(function(){});return hit;}return net;}));return;}
  e.respondWith(caches.match(r,{ignoreSearch:true}).then(function(hit){return hit||fetch(r).then(function(res){var cp=res.clone();caches.open(C).then(function(c){c.put(r,cp);});return res;});}));
});
