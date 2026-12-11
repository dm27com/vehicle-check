// Offline support: caches the app so it opens with no signal.
// When you change any app file, bump CACHE so phones pick up the new version.
const CACHE = "vehicle-check-v1.9.3";
const FILES = [
  "./", "./index.html", "./style.css", "./app.js", "./data.js", "./fleet.js", "./config.js",
  "./manifest.webmanifest", "./icons/icon-192.png", "./icons/icon-512.png", "./icons/icon-180.png", "./icons/logo.png", "./icons/lbh-logo.png", "./icons/vehicle.png", "./icons/dm27fleet-panel.webp", "./icons/hero.webp",
  "./supervisor/", "./supervisor/index.html", "./supervisor/manifest.webmanifest",
  "./workshop/", "./workshop/index.html", "./workshop/workshop.js", "./workshop/workshop.css", "./workshop/manifest.webmanifest",
  "./invoices/", "./invoices/index.html", "./invoices/invoices.js", "./invoices/invoices.css", "./invoices/manifest.webmanifest"
];

self.addEventListener("install", e => {
  // cache: "reload" so a new version never stores stale copies from the browser's HTTP cache
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES.map(f => new Request(f, { cache: "reload" })))).then(() => self.skipWaiting()));
});

self.addEventListener("activate", e => {
  e.waitUntil(
    caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return; // never cache the database calls
  // Network first (so updates arrive), but fall back to the cache after 4 s
  // or when offline, so a weak signal never leaves the driver staring at a blank screen.
  const home = /\/workshop\//.test(url.pathname) ? "./workshop/index.html" : /\/invoices\//.test(url.pathname) ? "./invoices/index.html" : "./index.html";   // each app falls back to its own page
  const fromCache = () => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match(home));
  const network = fetch(req, { cache: "no-cache" }).then(res => {   // always revalidate with GitHub when online
    if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return res;
  });
  const timeout = new Promise(resolve => setTimeout(resolve, 4000)).then(fromCache);
  e.respondWith(
    Promise.race([network.catch(fromCache), timeout]).then(r => r || network.catch(fromCache))
  );
});
