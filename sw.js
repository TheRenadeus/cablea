// Cambia este número cada vez que publiques cambios, para que el teléfono tome la versión nueva.
const CACHE = 'cablea-v10';
const APP = ['./', './index.html', './app.css?v=10', './catalog.js?v=10','./app.js?v=10', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/maskable-512.png'];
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
    const nav = req.mode === 'navigate';
    const clave = nav ? './index.html' : url.pathname + url.search;
    // 'no-cache' pregunta siempre al servidor si hay versión nueva (GitHub Pages guarda los archivos 10 minutos).
    // El archivo se descarga completo antes de entregarlo: si la conexión se corta a mitad, se usa la copia guardada.
    const red = fetch(nav ? req.url : req, { cache: 'no-cache' }).then(async res => {
      if (!res.ok) throw new Error(res.status);
      const out = new Response(await res.blob(), { status: res.status, statusText: res.statusText, headers: res.headers });
      caches.open(CACHE).then(c => c.put(clave, out.clone()));
      return out;
    });
    red.catch(() => {});
    // Con mala señal no se espera más de 5 segundos: se abre la copia guardada y la nueva queda para la próxima vez.
    const espera = new Promise((_, no) => setTimeout(no, 5000));
    e.respondWith(Promise.race([red, espera]).catch(async () =>
      (await caches.match(clave)) || (nav && await caches.match('./index.html')) || red));
    return;
  }
  // Íconos, fuentes y librerías (versiones fijas): primero la copia guardada.
  if (!mismo && !url.host.includes('fonts.g') && url.host !== 'cdnjs.cloudflare.com') return;
  e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(res => {
    if (res.ok || res.type === 'opaque') { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return res;
  })));
});
