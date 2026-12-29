/* Permite abrir la app sin señal. Solo guarda los archivos de la app, nunca datos de clientes. */
const CACHE = 'dca-v6';
const SHELL = ['./', 'index.html', 'oficina.html', 'msal-browser.min.js', 'config.js', 'cloud.js', 'manifest.webmanifest', 'manifest-oficina.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-crm-192.png', 'icon-crm-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); } return r; })
    .catch(() => caches.match(e.request, {ignoreSearch: true}).then(r => r || caches.match('index.html'))));
});
// al tocar el aviso de una actividad, abre (o trae al frente) la app
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = (e.notification.data && e.notification.data.url) || './';
  e.waitUntil(self.clients.matchAll({type: 'window', includeUncontrolled: true}).then(cs => {
    const c = cs.find(x => x.url.split('#')[0] === url.split('#')[0]) || cs[0];
    return c ? c.focus() : self.clients.openWindow(url);
  }));
});
