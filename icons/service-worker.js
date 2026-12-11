const CACHE_NAME = "krokicol-pwa-v81-icons";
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

  // Primero intenta obtener la versión publicada; usa caché solo sin conexión.
  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    try {
      const response = await fetch(request, { cache: "no-store" });
      if (response && response.ok) {
        await cache.put(request, response.clone());
      }
      return response;
    } catch (error) {
      const cached = await cache.match(request);
      if (cached) return cached;
      if (request.mode === "navigate") {
        return (await cache.match("./index.html")) ||
          new Response("La aplicación no está disponible sin conexión.", { status: 503 });
      }
      return new Response("", { status: 503, statusText: "Offline" });
    }
  })());
});
