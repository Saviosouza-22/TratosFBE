// Tratos FBE — service worker: o app abre mesmo sem sinal; os dados vêm sempre do servidor.
const CACHE = 'tratos-fbe-v15';
const ARQS = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './apple-touch-icon.png', './dashboard.html', './conferencia.html', './planilha.js'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARQS))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;   // API do Google passa direto
  e.respondWith(fetch(e.request).then(r => {                              // rede primeiro: sempre a versão nova
    const c = r.clone(); caches.open(CACHE).then(ca => ca.put(e.request, c)); return r;
  }).catch(() => caches.match(e.request).then(r => r || caches.match('./index.html'))));
});
