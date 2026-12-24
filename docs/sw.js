/* Guarda o app no aparelho para abrir sem internet.
   Os pedidos ficam no localStorage do app; aqui só guardamos as telas, fotos e fontes. */
const VERSAO = 'tomates-v6-2';
const ARQUIVOS = [
  './',
  'index.html',
  'manifest.webmanifest',
  'img/banner.jpg',
  'img/bandeja.jpg',
  'img/granel.jpg',
  'img/caixa.jpg',
  'img/icone-192.png',
  'img/icone-512.png'
];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(VERSAO).then(function (c) { return c.addAll(ARQUIVOS); }));
  self.skipWaiting();
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (nomes) {
      return Promise.all(nomes.filter(function (n) { return n !== VERSAO; }).map(function (n) { return caches.delete(n); }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // A API da planilha nunca passa pelo cache
  if (url.hostname.endsWith('script.google.com') || url.hostname.endsWith('googleusercontent.com')) return;

  // Fontes do Google: usa a cópia guardada e atualiza por trás
  if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') {
    e.respondWith(caches.open(VERSAO).then(function (c) {
      return c.match(req).then(function (guardado) {
        const rede = fetch(req).then(function (r) { c.put(req, r.clone()); return r; }).catch(function () { return guardado; });
        return guardado || rede;
      });
    }));
    return;
  }

  if (url.origin !== self.location.origin) return;

  // Página do app: tenta a internet primeiro (para pegar atualizações), senão usa a guardada
  if (req.mode === 'navigate' || url.pathname.endsWith('/') || url.pathname.endsWith('index.html')) {
    e.respondWith(
      fetch(req).then(function (r) {
        const copia = r.clone();
        caches.open(VERSAO).then(function (c) { c.put('index.html', copia); });
        return r;
      }).catch(function () { return caches.match('index.html'); })
    );
    return;
  }

  // Fotos e ícones: cópia guardada primeiro
  e.respondWith(caches.match(req).then(function (g) { return g || fetch(req); }));
});
