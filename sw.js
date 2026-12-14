// sw.js — offline app shell
// HTML は「ネット優先」（更新がすぐ届く）、オフライン時だけキャッシュを使う。その他は cache-first。
var CACHE='pqa-sr-v5';
var SHELL=['./','./index.html','./manifest.json','./Lapangan.html','./RS.html','./Coppice.html','./icon-192.png'];
self.addEventListener('install',function(e){
  e.waitUntil(caches.open(CACHE).then(function(c){ return c.addAll(SHELL); }).then(function(){ return self.skipWaiting(); }));
});
self.addEventListener('activate',function(e){
  e.waitUntil(caches.keys().then(function(ks){ return Promise.all(ks.map(function(k){ if(k!==CACHE) return caches.delete(k); })); }).then(function(){ return self.clients.claim(); }));
});
self.addEventListener('fetch',function(e){
  var req=e.request;
  if(req.method!=='GET') return;                 // GASへのPOSTは絶対に触らない
  var url=new URL(req.url);
  if(url.origin!==location.origin) return;        // GAS等の別ドメインは素通し
  var isHtml=req.mode==='navigate' || /\.html?$/.test(url.pathname) || /\/$/.test(url.pathname);
  if(isHtml){
    e.respondWith(
      fetch(req).then(function(res){ var copy=res.clone(); caches.open(CACHE).then(function(c){ c.put(req,copy); }); return res; })
                .catch(function(){ return caches.match(req,{ignoreSearch:true}).then(function(hit){ return hit || caches.match('./index.html'); }); })
    );
    return;
  }
  e.respondWith(
    caches.match(req).then(function(hit){
      if(hit) return hit;
      return fetch(req).then(function(res){ var copy=res.clone(); caches.open(CACHE).then(function(c){ c.put(req,copy); }); return res; })
                       .catch(function(){ return caches.match('./index.html'); });
    })
  );
});
