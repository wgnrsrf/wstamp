// ==========================================================
// Service Worker - deixa o app abrir SEM INTERNET
// Sempre que alterar o app, aumente o número da versão abaixo.
// ==========================================================
const CACHE = 'inspex-v2.0.0';

const ARQUIVOS = [
  './',
  './index.html',
  './logo.png',
  './manifest.webmanifest',
  './icon-192.png',
  './icon-512.png',
  './apple-touch-icon.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(caches.open(CACHE).then((c) => c.addAll(ARQUIVOS)));
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((nomes) => Promise.all(nomes.filter((n) => n !== CACHE).map((n) => caches.delete(n))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  // Só cuida dos arquivos do próprio app. Envio para o Google passa direto.
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;

  event.respondWith(
    caches.match(req, { ignoreSearch: true }).then((emCache) => {
      // Atualiza o cache em segundo plano quando houver internet
      const daRede = fetch(req)
        .then((resp) => {
          if (resp && resp.ok) {
            const copia = resp.clone();
            caches.open(CACHE).then((c) => c.put(req, copia));
          }
          return resp;
        })
        .catch(() => null);

      if (emCache) return emCache;
      return daRede.then((resp) => resp || (req.mode === 'navigate' ? caches.match('./index.html') : Response.error()));
    })
  );
});
