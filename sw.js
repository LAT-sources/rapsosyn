/* ═══════════════════════════════════════════════════════════
   RAPSOSYN – Service Worker (v2)
   - Pages et fichiers locaux : réseau d'abord (toujours à jour), cache en secours hors-ligne
   - RAPSORD (GitHub / jsDelivr / proxy) : jamais mis en cache ici
   - Bibliothèques CDN versionnées : cache d'abord
   ═══════════════════════════════════════════════════════════ */

const CACHE_NAME = 'rapsosyn-v2';   // changer ce nom force le nettoyage de tous les anciens caches
const SYNC_TAG   = 'rapsosyn-sync';

const LOCAL_FILES = ['/', '/index.html', '/canevas_temp.html', '/manifest.json'];
const CDN_FILES = [
  'https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700;800&family=JetBrains+Mono:wght@400;500&display=swap',
  'https://www.gstatic.com/firebasejs/9.22.0/firebase-app-compat.js',
  'https://www.gstatic.com/firebasejs/9.22.0/firebase-database-compat.js',
  'https://www.gstatic.com/firebasejs/9.22.0/firebase-auth-compat.js',
  'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js'
];

// Sources qui doivent toujours venir du réseau (contenu modifié sur GitHub)
function isNetworkOnly(url) {
  return url.hostname === 'raw.githubusercontent.com' ||
         url.hostname === 'api.allorigins.win' ||
         (url.hostname === 'cdn.jsdelivr.net' && url.pathname.startsWith('/gh/'));
}

// Clé de cache sans paramètres (?ts=…) pour ne pas empiler des copies
function cacheKey(url) { return url.origin + url.pathname; }

/* ── Installation ── */
self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(async cache => {
      await Promise.allSettled(LOCAL_FILES.map(u => cache.add(new Request(u, { cache: 'reload' }))));
      await Promise.allSettled(CDN_FILES.map(u => cache.add(u)));
    }).then(() => self.skipWaiting())
  );
});

/* ── Activation : suppression des anciens caches ── */
self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

/* ── Fetch ── */
self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // Temps réel Firebase / auth : on ne touche à rien
  if (url.hostname.includes('firebasedatabase.app') ||
      (url.hostname.includes('googleapis.com') && url.pathname.includes('/identitytoolkit'))) return;

  // RAPSORD & co : réseau uniquement (jamais de copie périmée)
  if (isNetworkOnly(url)) return;

  // Fichiers du site : réseau d'abord (en contournant le cache HTTP), cache en secours
  if (url.origin === self.location.origin) {
    event.respondWith(
      fetch(req, { cache: 'no-store' })
        .then(res => {
          if (res && res.status === 200 && res.type === 'basic') {
            const copy = res.clone();
            caches.open(CACHE_NAME).then(c => c.put(cacheKey(url), copy));
          }
          return res;
        })
        .catch(async () => {
          const hit = await caches.match(cacheKey(url));
          if (hit) return hit;
          if (req.mode === 'navigate') return caches.match('/index.html');
          return Response.error();
        })
    );
    return;
  }

  // Bibliothèques externes (URL versionnées) : cache d'abord
  event.respondWith(
    caches.match(req).then(cached => {
      if (cached) return cached;
      return fetch(req).then(res => {
        if (res && res.status === 200) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then(c => c.put(req, copy));
        }
        return res;
      });
    })
  );
});

/* ── Background Sync ── */
self.addEventListener('sync', event => {
  if (event.tag === SYNC_TAG) event.waitUntil(notifyClientsToSync());
});

async function notifyClientsToSync() {
  const clients = await self.clients.matchAll({ type: 'window' });
  clients.forEach(c => c.postMessage({ type: 'sw_sync_trigger' }));
}

/* ── Messages depuis les pages ── */
self.addEventListener('message', event => {
  const t = event.data && event.data.type;
  if (t === 'sw_skip_waiting') self.skipWaiting();
  if (t === 'sw_clear_cache') {
    event.waitUntil(caches.keys().then(keys => Promise.all(keys.map(k => caches.delete(k)))).then(() =>
      event.source && event.source.postMessage({ type: 'sw_cache_cleared' })));
  }
});
