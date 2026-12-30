// Service worker : met l'application en cache pour l'usage hors ligne.
const CACHE = 'atelier-v2';
const SHELL = ['./', 'index.html', 'styles.css', 'manifest.webmanifest', 'icons/icon.svg', 'icons/icon-192.png',
  'js/app.js', 'js/ui.js', 'js/store.js', 'js/sync.js', 'js/word.js', 'js/docx-io.js', 'js/slides.js', 'js/pptx-io.js', 'js/sheet.js', 'js/formula.js'];
const LIB_HOSTS = ['cdn.jsdelivr.net', 'cdn.sheetjs.com'];

self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  if (LIB_HOSTS.includes(url.hostname)) {
    // Bibliothèques d'import/export : versions figées, le cache suffit.
    e.respondWith(caches.open(CACHE).then(async c => (await c.match(e.request)) || fetch(e.request).then(r => { if (r.ok || r.type === 'opaque') c.put(e.request, r.clone()); return r; })));
  } else if (url.origin === location.origin) {
    // Application : réponse immédiate depuis le cache, mise à jour en arrière-plan.
    e.respondWith(caches.open(CACHE).then(async c => {
      const hit = await c.match(e.request, { ignoreSearch: true });
      const net = fetch(e.request).then(r => { if (r.ok) c.put(e.request, r.clone()); return r; }).catch(() => hit);
      return hit || net;
    }));
  }
});
