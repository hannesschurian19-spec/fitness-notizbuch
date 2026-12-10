// Service Worker: App offline verfÃ¼gbar machen
const VERSION = 'fn-v22';
const SHELL = ['./', 'index.html', 'style.css', 'app.js', 'manifest.webmanifest', 'icon.svg', 'icon-192.png', 'icon-512.png'];
const XLSX_CDN = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => Promise.all([
    c.addAll(SHELL.map(u => new Request(u, { cache: 'no-cache' }))),
    fetch(XLSX_CDN, { mode: 'no-cors' }).then(r => c.put(XLSX_CDN, r)),
  ])));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)))));
  self.clients.claim();
});

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);
  if (url.href === XLSX_CDN) {
    e.respondWith(caches.match(XLSX_CDN).then(r => r || fetch(e.request)));
    return;
  }
  if (url.origin !== location.origin) return;
  // Netzwerk zuerst (fÃ¼r Updates), sonst Cache
  e.respondWith(
    fetch(new Request(e.request.url, { cache: 'no-cache', credentials: 'same-origin' })).then(res => { // am HTTP-Cache vorbei
      if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(e.request, copy)); }
      return res;
    }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./')))
  );
});
