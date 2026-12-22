const VERSION = 'hidro-5846180abd4a';
const FILES = ['./', './index.html', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(VERSION).then((c) => c.addAll(FILES.map((f) => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Primero la red (para tener siempre la última versión), y si no hay internet, el caché.
// 'no-cache': siempre pregunta a la web si hay algo nuevo (si no cambió, la respuesta es mínima),
// así una versión publicada llega al celular apenas se abre la app, sin esperar 10 minutos.
// Con señal floja no se espera para siempre: a los 3 segundos abre lo guardado y lo nuevo se sigue bajando atrás
// (si había una versión nueva, la app avisa arriba con "Actualizar").
const WAIT = 3000;
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);
  if (url.origin !== location.origin) return;
  if (url.pathname.endsWith('/sw.js')) return; // la app lo lee para ver si hay versión nueva: siempre de la web, sin guardarlo
  const saved = () => caches.match(e.request, { ignoreSearch: true }).then((r) => r || caches.match('./index.html'));
  const net = fetch(e.request, { cache: 'no-cache' }).then((res) => {
    if (res.ok) { const copy = res.clone(); e.waitUntil(caches.open(VERSION).then((c) => c.put(e.request, copy)).catch(() => {})); }
    return res;
  });
  const slow = new Promise((ok) => setTimeout(ok, WAIT)).then(() => caches.match(e.request, { ignoreSearch: true })).then((r) => r || net);
  e.waitUntil(net.catch(() => {}));
  e.respondWith(Promise.race([net.catch(() => saved().then((r) => r || Response.error())), slow.catch(() => net)]));
});

// Al tocar un aviso, abre la app (o la trae al frente si ya estaba abierta).
self.addEventListener('notificationclick', (e) => {
  e.notification.close();
  e.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true })
      .then((list) => (list.length ? list[0].focus() : self.clients.openWindow('./')))
  );
});
