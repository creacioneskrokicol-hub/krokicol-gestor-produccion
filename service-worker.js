const CACHE_NAME = "krokicol-pwa-v65";
const APP_SHELL = [
  "./",
  "./index.html",
  "./styles.css",
  "./app.js",
  "./manifest.webmanifest",
  "./icons/icon.svg",
  "./templates/FORMATOS%20BASE.xlsx",
  "./templates/01_PROGRAMACI_N.xlsx",
  "./templates/02_1-CAPELLADA.xlsx",
  "./templates/03_2_CORREAS.xlsx",
  "./templates/04_3_PLANTA.xlsx",
  "./templates/05_4_PEGUE_1.xlsx",
  "./templates/06_5_L_NEA.xlsx",
  "./templates/07_6_EMPAQUE.xlsx",
  "./templates/08_REGISTROS_OPERARIOS.xlsx"
];

self.addEventListener("install", event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => cache.addAll(APP_SHELL))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(key => key !== CACHE_NAME).map(key => caches.delete(key))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", event => {
  const request = event.request;
  if (request.method !== "GET") return;

  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;

  // Caché primero: la interfaz abre de inmediato en móviles.
  // La versión publicada se consulta en segundo plano y queda lista
  // para la siguiente carga, sin bloquear la pantalla actual.
  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    const cached = await cache.match(request);

    const updateCache = fetch(request, { cache: "no-store" })
      .then(response => {
        if (response && response.ok) {
          return cache.put(request, response.clone()).then(() => response);
        }
        return response;
      });

    if (cached) {
      event.waitUntil(updateCache.catch(() => {}));
      return cached;
    }

    try {
      const response = await updateCache;
      return response;
    } catch (error) {
      if (request.mode === "navigate") {
        const fallback = await cache.match("./index.html");
        if (fallback) return fallback;
        return new Response("La aplicación no está disponible sin conexión.", { status: 503 });
      }
      return new Response("", { status: 503, statusText: "Offline" });
    }
  })());
});
