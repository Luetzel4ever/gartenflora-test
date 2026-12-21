'use strict';
// Cache only the public program files. Never store Microsoft/Graph requests,
// OAuth tokens, OneDrive responses or user photographs in Cache Storage.
const CACHE='gartenflora-test-shell-0.0.2';
const PREFIX='gartenflora-test-shell-';
const scope=new URL(self.registration.scope);
const fileNames=['index.html','app.js','style.css','msal-browser.min.js','manifest.webmanifest','icon-192.png','icon-512.png'];
const appFiles=new Set(fileNames.map(p=>new URL(p,scope).href));
const indexURL=new URL('index.html',scope).href;
self.addEventListener('install',event=>{
 event.waitUntil(caches.open(CACHE).then(cache=>cache.addAll([...appFiles].map(url=>new Request(url,{cache:'reload',credentials:'same-origin'})))));
});
self.addEventListener('activate',event=>{
 event.waitUntil((async()=>{
  await Promise.all((await caches.keys()).filter(key=>key.startsWith(PREFIX)&&key!==CACHE).map(key=>caches.delete(key)));
  await self.clients.claim();
 })());
});
self.addEventListener('fetch',event=>{
 const req=event.request,url=new URL(req.url);
 if(req.method!=='GET'||url.origin!==scope.origin||url.search)return;
 const navigation=req.mode==='navigate'&&(url.href===scope.href||url.href===indexURL);
 if(!navigation&&!appFiles.has(url.href))return;
 const key=navigation?indexURL:url.href;
 event.respondWith((async()=>{
  const cache=await caches.open(CACHE);
  return await cache.match(key)||fetch(req);
 })());
});
