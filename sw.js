// Cambia este número cada vez que publiques cambios, para que el teléfono tome la versión nueva.
const CACHE = 'cablea-v5';
const APP = ['./', './index.html', './app.css?v=5', './app.js?v=5', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/maskable-512.png'];
// Librerías para el PDF y el Excel: se guardan al instalar para que funcionen sin conexión.
const LIBS = [
  'https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js'
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(async c => {
    // cache:'reload' evita copiar una versión vieja que el navegador tenga guardada.
    await c.addAll(APP.map(u => new Request(u, { cache: 'reload' })));
    // Si una librería no baja (sin internet), la app igual se instala; se guardará la primera vez que se use.
    await Promise.all(LIBS.map(u => c.add(new Request(u, { mode: 'cors' })).catch(() => {})));
  }).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const mismo = url.origin === location.origin;
  // Página y código propio: primero internet (siempre lo más nuevo); sin conexión, la última copia guardada.
  if (req.mode === 'navigate' || (mismo && /\.(js|css|webmanifest)$/.test(url.pathname))) {
    const clave = req.mode === 'navigate' ? './index.html' : url.pathname + url.search;
    // 'no-cache' pregunta siempre al servidor si hay versión nueva (GitHub Pages guarda los archivos 10 minutos).
    e.respondWith(fetch(req.mode === 'navigate' ? req.url : req, { cache: 'no-cache' })
      .then(res => { if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(clave, copy)); } return res; })
      .catch(() => caches.match(clave).then(hit => hit || caches.match('./index.html'))));
    return;
  }
  // Íconos, fuentes y librerías (versiones fijas): primero la copia guardada.
  if (!mismo && !url.host.includes('fonts.g') && url.host !== 'cdnjs.cloudflare.com') return;
  e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(res => {
    if (res.ok || res.type === 'opaque') { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return res;
  })));
});
