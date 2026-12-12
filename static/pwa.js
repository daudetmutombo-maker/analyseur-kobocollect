/* Enregistrement du service worker PWA (chargé par app.py via une balise
   script). Silencieux en cas d'échec : l'application fonctionne sans PWA. */
(function () {
  if (!("serviceWorker" in navigator)) return;
  window.addEventListener("load", function () {
    navigator.serviceWorker
      .register("app/static/sw.js", { scope: "app/static/" })
      .catch(function () { /* installation PWA optionnelle */ });
  });
})();
