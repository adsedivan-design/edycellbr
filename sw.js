/* EDY CELL BR — Service Worker (PWA)
 * Guarda em cache os arquivos do site para abrir rápido e funcionar
 * offline. As chamadas ao Apps Script (getProducts, pedidos, etc.)
 * NUNCA vão para o cache: sempre vão à rede, para o preço e o pedido
 * estarem sempre atualizados. */
var VERSAO_CACHE = "edycell-v1";
var ARQUIVOS_CACHE = [
  "/",
  "/index.html",
  "/manifest.webmanifest",
  "/icon-192.png",
  "/icon-512.png",
  "/fotos/logo.png"
];

self.addEventListener("install", function (evento) {
  evento.waitUntil(
    caches.open(VERSAO_CACHE).then(function (cache) {
      return cache.addAll(ARQUIVOS_CACHE);
    }).catch(function () { /* sem cache: o site continua normal */ })
  );
  self.skipWaiting();
});

self.addEventListener("activate", function (evento) {
  evento.waitUntil(
    caches.keys().then(function (nomes) {
      return Promise.all(nomes.map(function (nome) {
        if (nome !== VERSAO_CACHE) { return caches.delete(nome); }
      }));
    })
  );
  self.clients.claim();
});

function ehAppsScript(url) {
  return url.indexOf("script.google.com") !== -1
    || url.indexOf("script.googleusercontent.com") !== -1
    || url.indexOf("action=getProducts") !== -1
    || url.indexOf("action=getConfig") !== -1
    || url.indexOf("action=getPages") !== -1;
}

self.addEventListener("fetch", function (evento) {
  var req = evento.request;
  if (req.method !== "GET") { return; }
  var url = req.url;
  // Apps Script: sempre rede, nunca cache.
  if (ehAppsScript(url)) { return; }
  // Só arquivos do próprio site vão para o cache.
  if (new URL(url).origin !== self.location.origin) { return; }
  evento.respondWith(
    caches.match(req).then(function (resposta) {
      if (resposta) { return resposta; }
      return fetch(req).then(function (respRede) {
        if (respRede && respRede.ok) {
          var copia = respRede.clone();
          caches.open(VERSAO_CACHE).then(function (cache) {
            cache.put(req, copia);
          });
        }
        return respRede;
      }).catch(function () {
        // Sem rede e sem cache: mostra a página inicial se for navegação.
        if (req.mode === "navigate") {
          return caches.match("/index.html");
        }
      });
    })
  );
});
