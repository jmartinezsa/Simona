// Guarda la app en el teléfono para que abra sin internet.
// Primero intenta la red (así llegan solas las actualizaciones) y, si no hay, usa la copia guardada.
const CACHE = "simona-app-v2.7.2";
const ARCHIVOS = [
  "./", "./index.html", "./app.js", "./config.js", "./manifest.webmanifest",
  "./juego.js", "./palabras.js", "./tarta.js", "./deporte.js", "./bascula.js",
  "./icon-192.png", "./icon-512.png", "./icon-maskable-512.png", "./datos_app_ejemplo.json",
  "https://cdn.jsdelivr.net/npm/@azure/msal-browser@3/lib/msal-browser.min.js"
];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(
    ARCHIVOS.map(u => c.add(u).catch(() => null))
  )).then(() => self.skipWaiting()));
});

self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(
    ks.filter(k => k !== CACHE).map(k => caches.delete(k))
  )).then(() => self.clients.claim()));
});

self.addEventListener("fetch", e => {
  const url = new URL(e.request.url);
  if (e.request.method !== "GET") return;
  // Nada de Microsoft (inicio de sesión, OneDrive) pasa por la caché.
  if (url.hostname.endsWith("microsoft.com") || url.hostname.endsWith("microsoftonline.com") ||
      url.hostname.endsWith("live.com") || url.hostname.endsWith("live.net") ||
      url.hostname.endsWith("sharepoint.com") || url.hostname.endsWith("1drv.com")) return;
  e.respondWith(
    fetch(e.request).then(r => {
      if (r && r.ok) { const copia = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copia)); }
      return r;
    }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match("./index.html")))
  );
});
