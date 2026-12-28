const CACHE = 'vcc-movil-v14';
const ASSETS = [
  './',
  './index.html',
  './css/styles.css',
  './js/db.js',
  './js/personal.js',
  './js/catalogs.js',
  './js/docx.js',
  './js/vco-docx.js',
  './js/app.js',
  './vendor/jszip.min.js',
  './vendor/qrcode.min.js',
  './assets/plantilla-vcc.docx',
  './assets/plantilla-vco.docx',
  './data/personal-seed.json',
  './data/art-seed.json',
  './data/actividades-seed.json',
  './data/procedimientos-seed.json',
  './manifest.webmanifest',
  './icons/icon.svg',
  './icons/icon-192.png',
  './icons/icon-512.png'
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);
  // Las consultas opcionales a MyG no se cachean
  if (url.origin !== self.location.origin) return;
  e.respondWith(
    caches.match(e.request).then(hit => hit || fetch(e.request).then(res => {
      if (res && res.ok) {
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(e.request, copy));
      }
      return res;
    }).catch(() => caches.match('./index.html')))
  );
});
