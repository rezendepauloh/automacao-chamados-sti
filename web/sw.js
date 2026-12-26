/**
 * Service Worker PWA Offline — Sistema Bancada STI
 * - Cache-first para App Shell e bibliotecas vendored em /vendor/ (Zero CDN)
 * - Network-first com fallback offline para leituras GET em /api/v1/*
 * - Nunca faz cache de /api/auth/*, /health, /openapi.json, /docs ou rotas de descriptografia
 * - Suporta limpeza de CACHE_API sob comando de logout via postMessage
 */

const CACHE_STATIC = "bancada-static-v35";
const CACHE_API = "bancada-api-v1";

const APP_SHELL = [
  "/",
  "/index.html",
  "/manifest.webmanifest",
  "/icon.svg",
  "/css/app.css",
  "/js/app.js",
  "/js/api.js",
  "/js/offline-db.js",
  "/js/crypto-vault.js",
  "/js/format.js",
  "/js/components/sidebar.js",
  "/js/components/kpi-cards.js",
  "/js/components/calendar.js",
  "/js/components/gojs-diagrams.js",
  "/js/components/pagination.js",
  "/js/components/live-log-accordion.js",
  "/js/views/visao_geral.js",
  "/js/views/chamados.js",
  "/js/views/ramais.js",
  "/js/views/faqs.js",
  "/js/views/escalas.js",
  "/js/views/plantoes.js",
  "/js/views/ferias.js",
  "/js/views/viagens.js",
  "/js/views/calendario_geral.js",
  "/js/views/portarias.js",
  "/js/views/mapas.js",
  "/js/views/doacoes.js",
  "/js/views/garantia.js",
  "/js/views/notificacoes.js",
  "/js/views/fiscalizacao.js",
  "/js/views/oxe.js",
  "/js/views/sccm.js",
  "/js/views/impressoras.js",
  "/js/views/active_directory.js",
  "/js/views/infra_cache.js",
  "/js/views/operacoes.js",
  "/js/views/modulos_extra.js",
  "/js/views/cofre.js",
];

// Bibliotecas JS externas vendored baixadas via scripts/download_libs.py / 00-iniciar.sh (gitignored)
const VENDOR_ASSETS = [
  "/vendor/fullcalendar/index.global.min.js",
  "/vendor/fullcalendar/pt-br.global.min.js",
  "/vendor/marked/marked.min.js",
  "/vendor/dompurify/purify.min.js",
  "/vendor/leaflet/leaflet.css",
  "/vendor/leaflet/leaflet.js",
  "/vendor/gojs/go.js",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches
      .open(CACHE_STATIC)
      .then(async (cache) => {
        await cache.addAll(APP_SHELL);
        if (VENDOR_ASSETS.length > 0) {
          await Promise.allSettled(VENDOR_ASSETS.map((url) => cache.add(url)));
        }
      })
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  const keep = new Set([CACHE_STATIC, CACHE_API]);
  event.waitUntil(
    caches
      .keys()
      .then((keys) => Promise.all(keys.filter((k) => !keep.has(k)).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("message", (event) => {
  if (!event.data) return;
  if (event.data.type === "CLEAR_API_CACHE") {
    event.waitUntil(caches.delete(CACHE_API));
  } else if (event.data.type === "SKIP_WAITING") {
    self.skipWaiting();
  }
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  // Nunca intercepta autenticação, health, OpenAPI, cofre do servidor ou revelação de segredos
  if (
    url.pathname === "/health" ||
    url.pathname === "/openapi.json" ||
    url.pathname === "/docs" ||
    url.pathname.startsWith("/api/auth/") ||
    url.pathname.startsWith("/api/v1/senhas") ||
    url.pathname.includes("/reveal")
  ) {
    return;
  }

  // 1. Assets vendored (/vendor/) -> Cache-First
  if (url.pathname.startsWith("/vendor/")) {
    event.respondWith(
      caches.match(req).then(
        (cached) =>
          cached ||
          fetch(req).then((resp) => {
            if (resp.ok) {
              const clone = resp.clone();
              caches.open(CACHE_STATIC).then((cache) => cache.put(req, clone));
            }
            return resp;
          })
      )
    );
    return;
  }

  // 2. Leituras GET da API -> Network-First com fallback offline para Cache API
  if (url.pathname.startsWith("/api/")) {
    event.respondWith(
      fetch(req)
        .then((resp) => {
          if (resp.ok) {
            const clone = resp.clone();
            caches.open(CACHE_API).then((cache) => cache.put(req, clone));
          }
          return resp;
        })
        .catch(async () => {
          const cached = await caches.match(req);
          if (cached) return cached;
          return new Response(
            JSON.stringify({ detail: "Offline e sem snapshot em cache para este endpoint." }),
            { status: 503, headers: { "Content-Type": "application/json", "X-Offline-Cache": "miss" } }
          );
        })
    );
    return;
  }

  // 3. App Shell (HTML, CSS, JS, ícones) -> Cache-First com atualização em background
  event.respondWith(
    caches.match(req).then((cached) => {
      const networkFetch = fetch(req)
        .then((resp) => {
          if (resp.ok) {
            const clone = resp.clone();
            caches.open(CACHE_STATIC).then((cache) => cache.put(req, clone));
          }
          return resp;
        })
        .catch(() => cached || caches.match("/index.html"));

      return cached || networkFetch;
    })
  );
});
