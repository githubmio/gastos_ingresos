/* Service worker de Cuentas: permite abrir la app sin conexión.
   - La app (index.html, manifest, iconos): primero red, y si no hay conexión, la copia guardada.
     Así cada vez que subas una versión nueva a GitHub, el móvil la recibe en cuanto tenga red.
   - Librerías y fuentes de CDN (ECharts, SheetJS, Google Fonts): primero la copia guardada.
   - Google (inicio de sesión y Drive) nunca se guarda en caché.
   Cambia VERSION si alguna vez necesitas forzar que se borre la caché antigua. */
const VERSION = 'cuentas-v1';
const APP = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-maskable-512.png', './apple-touch-icon.png'];
const CDN = /^https:\/\/(cdnjs\.cloudflare\.com|fonts\.googleapis\.com|fonts\.gstatic\.com)\//;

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
  if (CDN.test(req.url)) {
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
