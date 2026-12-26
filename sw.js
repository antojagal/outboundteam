const CACHE_NAME = 'otb-pwa-v539';
self.addEventListener('install', e => {
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  let url;
  try { url = new URL(e.request.url); } catch (err) { return; }
  // Jangan paksa no-store pada API eksternal (Firebase, Supabase, GitHub API, CDN, dll.)
  if (url.origin !== self.location.origin) return;
  const p = url.pathname || '';
  const isAppShell = p === '/' || p.endsWith('.html') || p.endsWith('manifest.json') || p.endsWith('sw.js');
  if (!isAppShell) return;
  e.respondWith(
    fetch(e.request, { cache: 'no-store' }).catch(() => caches.match(e.request))
  );
});
