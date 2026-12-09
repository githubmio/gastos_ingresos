/* Service worker de Gastos e Ingresos: permite abrir la app sin conexión.
   - La app (index.html, manifest, iconos): primero red, y si no hay conexión, la copia guardada.
     Así cada vez que subas una versión nueva a GitHub, el móvil la recibe en cuanto tenga red.
   - Librerías (ECharts, SheetJS, en la carpeta lib/) y fuentes de Google: primero la copia guardada.
   - Google (inicio de sesión y Drive) nunca se guarda en caché.
   Cambia VERSION si alguna vez necesitas forzar que se borre la caché antigua. */
const VERSION = 'cuentas-v3';  // súbelo junto con APP_VERSION de index.html
const APP = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-maskable-512.png', './apple-touch-icon.png', './lib/echarts.min.js', './lib/xlsx.full.min.js'];
const CDN = /^https:\/\/(fonts\.googleapis\.com|fonts\.gstatic\.com)\//;
const LIB = /\/lib\/[^/]+\.js$/;

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(APP)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // Librerías y fuentes: caché primero
  if (CDN.test(req.url) || (url.origin === self.location.origin && LIB.test(url.pathname))) {
    e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(res => {
      if (res.ok || res.type === 'opaque') { const copy = res.clone(); caches.open(VERSION).then(c => c.put(req, copy)); }
      return res;
    })));
    return;
  }

  // Archivos de la propia app: red primero, caché si no hay conexión
  if (url.origin === self.location.origin) {
    e.respondWith(fetch(req).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(req, copy)); }
      return res;
    }).catch(() => caches.match(req, { ignoreSearch: true })
      .then(hit => hit || (req.mode === 'navigate' ? caches.match('./index.html') : undefined))
      .then(hit => hit || Response.error())));
  }
  // Todo lo demás (Google Identity, API de Drive) va directo a la red.
});
