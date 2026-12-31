/* o app mudou para /minha-vida/: este se desliga sozinho */
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(self.registration.unregister().then(()=>self.clients.matchAll({type:'window'})).then(l=>l.forEach(c=>c.navigate(c.url)))));
