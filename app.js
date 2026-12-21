'use strict';
const CLIENT='c06ed286-0243-48df-894b-3cf48c4b28c1', REDIRECT='https://luetzel4ever.github.io/gartenflora-test/', SCOPES=['Files.ReadWrite.AppFolder','User.Read'];
const GRAPH='https://graph.microsoft.com/v1.0', FOLDER='Gartenflora-Cloudtest-20261221-c06ed286', MARK='GARTENFLORA_TEST_V1';
const $=id=>document.getElementById(id), uid=()=>crypto.randomUUID(), iso=()=>new Date().toISOString();
const labels={auth:'Microsoft-Anmeldung',folder:'Separater App-Testordner',local:'Zehn Pflanzen lokal speichern und lesen',cloud:'Pflanzen in OneDrive speichern und zurücklesen',offline:'Lokale Änderung bei pausierter Verbindung',sync:'Ausstehende Änderung synchronisieren',image:'24-MB-Testbild lokal erzeugen',original:'Original hochladen und SHA-256 prüfen',thumb:'Vorschau hochladen und SHA-256 prüfen'};
let db, state, auth, authInit, account, folder, busy=false, paused=false, auto=true, logs=[], checks={}, imageURL;
const defaultState=()=>({plants:[],base:null,pending:null,dirty:false,owner:null,updated:null,offlineEdit:false,checks:{},logs:[],paused:false,auto:true});
function dbOpen(){return new Promise((res,rej)=>{let r=indexedDB.open('gartenflora-cloudtest-v1',1);r.onupgradeneeded=()=>r.result.createObjectStore('store');r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error);});}
function get(key){return new Promise((res,rej)=>{let r=db.transaction('store').objectStore('store').get(key);r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error);});}
function put(key,value){return new Promise((res,rej)=>{let t=db.transaction('store','readwrite');t.objectStore('store').put(value,key);t.oncomplete=()=>res();t.onerror=()=>rej(t.error);t.onabort=()=>rej(t.error);});}
async function save(){state.checks=checks;state.logs=logs;state.paused=paused;state.auto=auto;await put('state',state);}
function record(k,status,detail){checks[k]={status,detail,time:iso()};addLog(labels[k]+': '+detail);renderChecks();}
function addLog(msg){logs.push(new Date().toLocaleTimeString('de-CH')+' '+msg);logs=logs.slice(-150);$('log').textContent=logs.join('\n');}
function safeError(e){return String(e?.message||e||'Unbekannter Fehler').replace(/https?:\/\/[^\s]+/g,'[Adresse entfernt]').replace(/Bearer\s+\S+/gi,'[Token entfernt]').slice(0,360);}
function notify(msg){$('notice').textContent=msg;}
function pill(id,text,type=''){$(id).textContent=text;$(id).className='pill '+type;}
function online(){return navigator.onLine&&!paused;}
function controls(){for(const id of ['login','logout','folder','seed','sync','generate','upload','offline','auto'])$(id).disabled=busy;
 $('folder').disabled=busy||!account||!online();$('sync').disabled=busy||!account||!online();$('upload').disabled=busy||!account||!online();$('logout').disabled=busy||!account;
 $('login').disabled=busy||!online();document.querySelectorAll('.plant input').forEach(x=>x.disabled=busy);}
function renderStatus(){pill('network',online()?'Online':paused?'Offline-Test':'Kein Internet',online()?'ok':'bad');
 pill('authStatus',account?'Angemeldet':'Offen',account?'ok':'');
 $('account').textContent=account?'Mit Microsoft angemeldet.':'Noch nicht angemeldet.';
 $('count').textContent=state.plants.length;
 $('syncStatus').textContent=!state.plants.length?'Noch keine Testpflanzen.':state.dirty?'Änderungen lokal gespeichert – Abgleich offen.':state.base?'Letzter abgeglichener Testbestand.':'Nur lokal gespeichert.';
 controls();}
function renderPlants(){let list=$('plants');list.replaceChildren();for(const p of state.plants){let div=document.createElement('div');div.className='plant';let title=document.createElement('strong');title.textContent=p.name;let caption=document.createElement('small');caption.textContent=p.id+' · Fiktiver Datensatz';let inp=document.createElement('input');inp.value=p.note;inp.maxLength=300;inp.setAttribute('aria-label','Testnotiz '+p.name);inp.addEventListener('change',async()=>{if(busy)return;if(state.pending){inp.value=p.note;notify('Ein Upload ist noch nicht bestätigt. Bitte zuerst synchronisieren.');return;}try{p.note=inp.value;state.dirty=true;state.pending=null;state.updated=iso();if(!online()){state.offlineEdit=true;record('offline','ok','Notiz offline lokal gespeichert.');}await save();renderStatus();schedule();}catch(e){notify('Speichern fehlgeschlagen: '+safeError(e));}});div.append(title,caption,inp);list.append(div);}renderStatus();}
function renderChecks(){let el=$('checks');el.replaceChildren();for(const [k,label] of Object.entries(labels)){let row=document.createElement('div');row.className='check';let text=document.createElement('div');text.textContent=label;let c=checks[k];if(c){let note=document.createElement('p');note.className='note';note.textContent=c.detail;text.append(note);}let badge=document.createElement('span');badge.className='pill '+(c?.status||'');badge.textContent=c?.status==='ok'?'Bestanden':c?.status==='bad'?'Fehler':'Offen';row.append(text,badge);el.append(row);}}
async function action(fn,key){if(busy)return;busy=true;controls();notify('');try{await fn();}catch(e){let msg=safeError(e);if(key)record(key,'bad',msg);else addLog('Fehler: '+msg);notify(msg);}finally{try{await save();}catch(e){notify('Lokaler Speicherfehler: '+safeError(e));}busy=false;renderStatus();}}
const hash=async data=>Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',data instanceof Blob?await data.arrayBuffer():data))).map(x=>x.toString(16).padStart(2,'0')).join('');
async function initAuth(){if(auth)return auth;if(authInit)return authInit;authInit=(async()=>{if(!window.msal){await new Promise((resolve,reject)=>{let s=document.createElement('script');s.src='./msal-browser.min.js';s.onload=resolve;s.onerror=()=>{s.remove();reject(new Error('Microsoft-Anmeldebibliothek fehlt. Testprogramm mit Internet neu starten.'));};document.head.append(s);});}
 const instance=new msal.PublicClientApplication({auth:{clientId:CLIENT,authority:'https://login.microsoftonline.com/consumers',redirectUri:REDIRECT,navigateToLoginRequestUrl:false},cache:{cacheLocation:'sessionStorage'}});
 await instance.initialize();let result=await instance.handleRedirectPromise();account=result?.account||instance.getAllAccounts()[0]||null; if(account){instance.setActiveAccount(account);record('auth','ok','Microsoft-Anmeldung bestätigt.');}auth=instance;return auth;})();try{return await authInit;}finally{authInit=null;}}
async function token(){if(!online())throw new Error('Cloud-Zugriff pausiert oder kein Internet.');if(!account)throw new Error('Bitte zuerst mit Microsoft anmelden.');try{return (await auth.acquireTokenSilent({scopes:SCOPES,account})).accessToken;}catch(e){throw new Error('Microsoft verlangt eine erneute Anmeldung. Klicke auf «Mit Microsoft anmelden». '+(e.errorCode||''));}}
async function graph(path,opts={}){if(!path.startsWith('/'))throw new Error('Ungültiger Graph-Pfad.');const t=await token();let headers={Authorization:'Bearer '+t,...opts.headers};let r=await fetch(GRAPH+path,{...opts,headers,cache:'no-store'});if(!r.ok){let detail='';try{let j=await r.json();detail=j.error?.code||'';}catch{}let e=new Error('OneDrive: HTTP '+r.status+(detail?' ('+detail+')':'')+'.');e.status=r.status;throw e;}return r.status===204?null:r.json();}
const enc=encodeURIComponent;
const item=id=>'/me/drive/items/'+enc(id);
async function list(id){let path=item(id)+'/children?$top=200&$select=id,name,folder,size,eTag';let result=[];while(path){let j=await graph(path);result.push(...j.value);let next=j['@odata.nextLink'];if(next&&!next.startsWith(GRAPH+'/'))throw new Error('Unbekannte Seitenadresse.');path=next?next.slice(GRAPH.length):null;}return result;}
async function getFolder(){if(state.owner&&state.owner!==account?.homeAccountId)throw new Error('Dieser lokale Testbestand gehört zu einem anderen Konto. Bitte im bisherigen Konto anmelden oder anderes Browserprofil verwenden.');
 if(folder)return folder;
 let root=await graph('/me/drive/special/approot');if(!root.id)throw new Error('App-Ordner fehlt.');
 let found=(await list(root.id)).find(x=>x.name===FOLDER);
 if(found&&!found.folder)throw new Error('Testordnername ist belegt. Keine Datei wird verändert.');
 if(!found){try{found=await graph(item(root.id)+'/children',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name:FOLDER,folder:{},'@microsoft.graph.conflictBehavior':'fail'})});}catch(e){if(e.status!==409)throw e;found=(await list(root.id)).find(x=>x.name===FOLDER&&x.folder);if(!found)throw e;}}
 folder=found.id;state.owner=account.homeAccountId;record('folder','ok','Separater Testordner gefunden oder erstellt.');await save();return folder;}
async function download(id){let j=await graph(item(id));let url=j['@microsoft.graph.downloadUrl'];if(!url||!url.startsWith('https://'))throw new Error('OneDrive liefert keine sichere Downloadadresse.');let r=await fetch(url,{cache:'no-store',referrerPolicy:'no-referrer'});if(!r.ok)throw new Error('Dateiabruf fehlgeschlagen: HTTP '+r.status);return r.blob();}
async function uploadNew(name,blob){if(!/^gf-test-[a-z0-9-]+\.(json|bmp|jpg)$/.test(name))throw new Error('Ungültiger Testdateiname.');let f=await getFolder();
 if((await list(f)).some(x=>x.name===name))throw new Error('Testdatei existiert bereits; kein Überschreiben.');
 let j=await graph(item(f)+':/'+enc(name)+':/content?%40microsoft.graph.conflictBehavior=fail',{method:'PUT',headers:{'Content-Type':blob.type||'application/octet-stream'},body:blob});
 let back=await download(j.id);if(await hash(blob)!==await hash(back))throw new Error('Prüfsumme stimmt nicht überein.');return j;}
const DEMO=['Test-Agave','Test-Aloe','Test-Kaktus','Test-Hauswurz','Test-Rose','Test-Lavendel','Test-Oleander','Test-Crassula','Test-Echeveria','Test-Strauch'];
function snapshotValid(s){return s?.marker===MARK&&typeof s.rev==='string'&&Array.isArray(s.plants)&&s.plants.length===10&&s.plants.every(p=>typeof p.id==='string'&&typeof p.name==='string'&&typeof p.note==='string');}
async function remoteSnapshots(){let f=await getFolder(), entries=(await list(f)).filter(x=>/^gf-test-snapshot-[a-f0-9-]+\.json$/.test(x.name));let all=[];for(let e of entries){if(e.size>100000)throw new Error('Unerwartet grosse Testdatei.');let s=JSON.parse(await (await download(e.id)).text());if(!snapshotValid(s)||e.name!=='gf-test-snapshot-'+s.rev+'.json')throw new Error('Unbekannte Testdatei. Abgleich gestoppt.');all.push(s);}let parents=new Set(all.map(s=>s.parent).filter(Boolean));let heads=all.filter(s=>!parents.has(s.rev));if(heads.length>1)throw new Error('Mehrere widersprüchliche Cloud-Versionen gefunden. Keine Version überschrieben.');return {all,head:heads[0]||null};}
async function sync(){let {all,head}=await remoteSnapshots();
 if(state.pending&&all.some(s=>s.rev===state.pending)){let sent=all.find(s=>s.rev===state.pending);if(JSON.stringify(sent.plants)===JSON.stringify(state.plants)){state.base=sent.rev;state.dirty=false;state.pending=null;}else throw new Error('Unklarer lokaler Uploadzustand. Abgleich gestoppt.');}
 if(!state.dirty){if(head){state.plants=head.plants;state.base=head.rev;state.updated=head.time;record('cloud','ok','10 Testpflanzen aus OneDrive abgerufen.');}else if(state.base)throw new Error('Cloud-Testbestand fehlt. Lokale Daten bleiben erhalten.');else{notify('Noch kein Testbestand in OneDrive gefunden. Prüfe das Microsoft-Konto, bevor du neue Testpflanzen erstellst.');return;}await save();renderPlants();return;}
 if((head?.rev||null)!==state.base)throw new Error('Cloud-Version hat sich inzwischen geändert. Lokale Änderungen bleiben erhalten; kein Überschreiben.');
 if(state.plants.length!==10)throw new Error('Zuerst zehn Testpflanzen erstellen.');let rev=state.pending||uid();state.pending=rev;await save();let snap={marker:MARK,rev,parent:state.base,time:iso(),plants:state.plants};
 await uploadNew('gf-test-snapshot-'+rev+'.json',new Blob([JSON.stringify(snap)],{type:'application/json'}));
 let after=await remoteSnapshots();if(after.head?.rev!==rev)throw new Error('Andere Cloud-Version entdeckt. Lokaler Stand bleibt erhalten.');
 state.base=rev;state.pending=null;state.dirty=false;record('cloud','ok','10 Testpflanzen gespeichert und bytegleich zurückgelesen.');if(state.offlineEdit){record('sync','ok','Offline-Änderung erfolgreich in OneDrive gespeichert.');state.offlineEdit=false;}await save();renderPlants();notify('Testbestand erfolgreich abgeglichen.');}
let timer;function schedule(){clearTimeout(timer);if(auto&&online()&&account&&state.dirty)timer=setTimeout(()=>{if(!busy)action(sync,'cloud');else schedule();},3000);}
function bmp(){const w=4000,h=2000,b=new ArrayBuffer(54+w*h*3),v=new DataView(b),a=new Uint8Array(b);v.setUint16(0,0x4d42,true);v.setUint32(2,b.byteLength,true);v.setUint32(10,54,true);v.setUint32(14,40,true);v.setInt32(18,w,true);v.setInt32(22,h,true);v.setUint16(26,1,true);v.setUint16(28,24,true);v.setUint32(34,w*h*3,true);for(let y=0;y<h;y++)for(let x=0;x<w;x++){let i=54+(y*w+x)*3,d=Math.hypot((x-w/2)/1.8,y-h/2),f=(Math.sin(Math.atan2(y-h/2,x-w/2)*14+d*.012)+1)/2;a[i]=d<800?35+f*85:190;a[i+1]=d<800?80+f*130:220;a[i+2]=d<800?30+f*65:225;}return new Blob([b],{type:'image/bmp'});}
async function generate(){let original=bmp(), im=await createImageBitmap(original), c=document.createElement('canvas');c.width=320;c.height=160;c.getContext('2d').drawImage(im,0,0,320,160);im.close();let thumb=await new Promise(res=>c.toBlob(res,'image/jpeg',.85));if(!thumb)throw Error('Vorschau konnte nicht erzeugt werden.');let photo={id:uid(),original,thumb,hash:await hash(original),thumbHash:await hash(thumb)};await put('photo',photo);let saved=await get('photo');if(await hash(saved.original)!==photo.hash||await hash(saved.thumb)!==photo.thumbHash)throw Error('Lokales Bild ist beschädigt.');record('image','ok','24’000’054 Bytes und Vorschau lokal geprüft.');showPhoto(saved);}
function showPhoto(p){if(!p)return;if(imageURL)URL.revokeObjectURL(imageURL);imageURL=URL.createObjectURL(p.thumb);$('previewImg').src=imageURL;$('preview').hidden=false;$('imageInfo').textContent='Original: '+p.original.size.toLocaleString('de-CH')+' Bytes · Vorschau: '+p.thumb.size.toLocaleString('de-CH')+' Bytes · 320 × 160 Pixel';pill('imageStatus','Lokal bereit','ok');}
async function uploadPhoto(){const p=await get('photo');if(!p)throw Error('Zuerst Testbild erzeugen.');let unique=uid();await uploadNew('gf-test-original-'+unique+'.bmp',p.original);record('original','ok','Original hochgeladen und SHA-256 identisch.');try{await uploadNew('gf-test-vorschau-'+unique+'.jpg',p.thumb);record('thumb','ok','Vorschau hochgeladen und SHA-256 identisch.');}catch(e){record('thumb','bad',safeError(e));notify('Original geprüft; Vorschau fehlgeschlagen: '+safeError(e));return;}pill('imageStatus','Cloud geprüft','ok');}
async function boot(){db=await dbOpen();state=await get('state')||defaultState();checks=state.checks||{};logs=state.logs||[];paused=!!state.paused;auto=state.auto!==false;$('offline').checked=paused;$('auto').checked=auto;renderChecks();$('log').textContent=logs.join('\n');renderPlants();showPhoto(await get('photo'));
 $('login').onclick=()=>action(async()=>{await initAuth();await auth.loginRedirect({scopes:SCOPES,prompt:'select_account'});},'auth');
 $('logout').onclick=()=>action(async()=>{await auth.logoutRedirect({account,postLogoutRedirectUri:REDIRECT});});
 $('folder').onclick=()=>action(getFolder,'folder');
 $('seed').onclick=()=>action(async()=>{if(state.plants.length){notify('Die Testpflanzen sind bereits vorhanden.');return;}state.plants=DEMO.map((name,i)=>({id:'TEST-'+String(i+1).padStart(2,'0'),name,note:'Testnotiz'}));state.dirty=true;state.pending=null;state.updated=iso();await save();let read=await get('state');if(JSON.stringify(read.plants)!==JSON.stringify(state.plants))throw Error('Lokaler Lesetest fehlgeschlagen.');record('local','ok','10 fiktive Datensätze lokal geschrieben und gelesen.');renderPlants();schedule();},'local');
 $('sync').onclick=()=>action(sync,'cloud');$('generate').onclick=()=>action(generate,'image');$('upload').onclick=()=>action(uploadPhoto,'original');
 $('offline').onchange=async()=>{paused=$('offline').checked;await save();renderStatus();if(!paused)schedule();};
 $('auto').onchange=async()=>{auto=$('auto').checked;await save();schedule();};
 $('report').onclick=()=>{let report={app:'Gartenflora Cloud-Test 0.0.2 (Web)',time:iso(),checks,log:logs,plantCount:state.plants.length,pending:state.dirty,limits:'Nur Testversion mit fiktiven Daten. Einzelne Prüfungen dokumentieren keine vollständige Abnahme. Gerätewechsel, Konflikte, Wiederherstellung, Ausgabeschutz und Dauerbetrieb separat prüfen.'};let a=document.createElement('a');a.href=URL.createObjectURL(new Blob([JSON.stringify(report,null,2)],{type:'application/json'}));a.download='Gartenflora_Testbericht.json';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000);};
 window.addEventListener('online',async()=>{renderStatus();if(!account&&!paused){try{await initAuth();await save();}catch(e){addLog('Bitte bei Microsoft anmelden: '+safeError(e));}}renderStatus();schedule();});window.addEventListener('offline',renderStatus);
 setInterval(()=>{if(auto&&online()&&account&&!busy)action(sync,'cloud');},300000);
 if(location.hash||online()){try{await initAuth();await save();}catch(e){if(location.hash){record('auth','bad',safeError(e));await save();}else addLog('Anmeldung noch nicht bereit: '+safeError(e));}}
 renderStatus();schedule();
}
async function prepareOffline(){
 const status=$('offlineAppStatus');
 if(!('serviceWorker' in navigator)||!window.isSecureContext){status.textContent='Offline-Start nicht verfügbar. Öffne die HTTPS-Adresse.';return;}
 const refresh=async()=>{
  try{
   if(!navigator.serviceWorker.controller)return;
   const cache=await caches.open('gartenflora-test-shell-0.0.2');
   const files=['index.html','app.js','style.css','msal-browser.min.js','manifest.webmanifest','icon-192.png','icon-512.png'];
   const matches=await Promise.all(files.map(p=>cache.match(new URL(p,document.baseURI))));
   status.textContent=matches.every(Boolean)?'App-Dateien offline bereit. Testpflanzen zuerst synchronisieren.':'App-Dateien noch nicht vollständig offline bereit.';
  }catch{status.textContent='Offline-Dateien konnten nicht geprüft werden.';}
 };
 try{
  navigator.serviceWorker.addEventListener('controllerchange',refresh);
  await navigator.serviceWorker.register('./sw.js');
  await refresh();
 }catch(e){status.textContent='Offline-Start konnte nicht eingerichtet werden.';}
}
boot().catch(e=>notify('Start fehlgeschlagen: '+safeError(e)));
prepareOffline();
