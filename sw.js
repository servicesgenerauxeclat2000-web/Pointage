/*
 * Pointage Eclat 2000 – mémoire hors ligne de l'appli.
 * À chaque modification de l'appli, augmentez le numéro de VERSION ci-dessous
 * (eclat-v2, eclat-v3…) pour que les téléphones prennent la nouvelle version.
 */
const VERSION = 'eclat-v1';
const FICHIERS = ['./', './index.html', './config.js', './manifest.webmanifest', './icon-192.png', './icon-512.png'];
const LECTEUR_QR = 'https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js';

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FICHIERS).then(() => c.add(LECTEUR_QR).catch(() => {}))));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(cles => Promise.all(cles.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const appli = url.origin === self.location.origin;
  if (!appli && req.url !== LECTEUR_QR) return;   // Google (envois) : jamais mis en mémoire

  // Mémoire d'abord (fonctionne sans réseau), puis mise à jour discrète en arrière-plan
  e.respondWith(caches.open(VERSION).then(async c => {
    const enMemoire = await c.match(req, { ignoreSearch: appli }) ||
      (req.mode === 'navigate' ? await c.match('./index.html') : undefined);
    const reseau = fetch(req).then(rep => {
      if (rep && rep.ok) c.put(appli ? url.pathname : req, rep.clone());
      return rep;
    }).catch(() => undefined);
    if (enMemoire) { e.waitUntil(reseau); return enMemoire; }
    const rep = await reseau;
    return rep || new Response('Hors ligne', { status: 503, headers: { 'Content-Type': 'text/plain; charset=utf-8' } });
  }));
});
