const CACHE_NAME = "sip-porprov-v3";
const ASSETS = ["./", "./index.html", "./manifest.json", "./assets/logo-koni-sidoarjo.jpg"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE_NAME).then(c => c.addAll(ASSETS)));
});

self.addEventListener("fetch", e => {
  if (e.request.method !== "GET") return;
  e.respondWith(caches.match(e.request).then(res => res || fetch(e.request)));
});
