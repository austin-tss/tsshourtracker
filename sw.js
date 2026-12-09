// TSS Hour Tracker service worker: push notifications only (no page caching)
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
self.addEventListener('push',e=>{let d={};try{d=e.data?e.data.json():{};}catch(x){d={body:e.data?e.data.text():''};}
 const o={body:d.body||'',icon:'/icon-192.png',data:{url:d.url||'https://tss.vnxt.app/'}};if(d.tag)o.tag=d.tag;
 e.waitUntil(self.registration.showNotification(d.title||'TSS Hour Tracker',o));});
self.addEventListener('notificationclick',e=>{e.notification.close();let u='https://tss.vnxt.app/';try{const x=new URL(((e.notification.data||{}).url)||u);if(x.origin==='https://tss.vnxt.app')u=x.href;}catch(_){}
 e.waitUntil(self.clients.matchAll({type:'window',includeUncontrolled:true}).then(async ws=>{for(const w of ws){if(w.url.indexOf('https://tss.vnxt.app')===0&&'focus' in w){try{w.postMessage({type:'tss-open',url:u});}catch(_){}return w.focus();}}return self.clients.openWindow(u);}));});
