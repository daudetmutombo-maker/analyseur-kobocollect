/* Service worker de l'Analyseur KoboCollect.
   Stratégie : fichiers statiques (icônes, manifeste) en cache d'abord,
   navigation réseau d'abord — Streamlit reste la source de vérité,
   aucune page applicative n'est servie depuis le cache. */
const CACHE = "analyseur-kobo-v1";
const ASSETS = [
  "./manifest.webmanifest",
  "./icon-192.png",
  "./icon-512.png",
  "./apple-touch-icon.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE).then((cache) => cache.addAll(ASSETS)).then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((cles) =>
      Promise.all(cles.filter((c) => c !== CACHE).map((c) => caches.delete(c)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const url = new URL(event.request.url);
  const estStatique = ASSETS.some((a) => url.pathname.endsWith(a.replace("./", "/")));
  if (estStatique) {
    event.respondWith(
      caches.match(event.request).then((enCache) =>
        enCache || fetch(event.request).then((reponse) => {
          const copie = reponse.clone();
          caches.open(CACHE).then((cache) => cache.put(event.request, copie));
          return reponse;
        })
      )
    );
  }
  // Autres requêtes : comportement réseau par défaut (rien à intercepter).
});
