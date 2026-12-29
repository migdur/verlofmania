// Offline: de app zelf uit de cache, nieuwe versie bij de volgende start. Verhoog VERSION bij elke wijziging.
const VERSION = "verlofmania-24";
const FILES = ["./", "index.html", "style.css", "app.js", "plan.js", "drive.js", "manifest.webmanifest", "icon.svg", "icon-192.png", "icon-512.png",
  "icons.js", "vendor/exceljs.min.js", "sjabloon-2027.xlsx"];

// cache: "reload": niet de kopie die de browser zelf nog 10 minuten bewaart (GitHub Pages), anders kan een nieuwe versie de oude bestanden opslaan
self.addEventListener("install", (e) => e.waitUntil(caches.open(VERSION).then((c) => c.addAll(FILES.map((f) => new Request(f, { cache: "reload" })))).then(() => self.skipWaiting())));
self.addEventListener("activate", (e) => e.waitUntil(
  caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener("fetch", (e) => {
  if (e.request.method === "GET") e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request)));
});
