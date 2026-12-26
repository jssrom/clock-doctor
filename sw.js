/*
 * Lets the page open with no internet after the first visit, and lets Android hand it a file
 * from another app. It keeps the page itself and nothing of the person's, except a shared file
 * for the moment between the two apps.
 */
const KEEP = 'clockdoctor-1', FILES = ['./', 'app.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png'];
addEventListener('install', e => { e.waitUntil(caches.open(KEEP).then(c => c.addAll(FILES)).then(() => skipWaiting())); });
addEventListener('activate', e => { e.waitUntil(caches.keys().then(all => Promise.all(all.filter(k => k !== KEEP && k !== 'clockdoctor-shared').map(k => caches.delete(k)))).then(() => clients.claim())); });
addEventListener('fetch', e => {
  const url = new URL(e.request.url), home = new URL('./', location);
  if (url.origin !== location.origin) return;
  if (e.request.method === 'POST' && url.pathname === home.pathname + 'share') {
    e.respondWith((async () => {
      const c = await caches.open('clockdoctor-shared'), files = (await e.request.formData()).getAll('files');
      await Promise.all(files.map((f, i) => c.put('shared/' + i, new Response(f, { headers: { 'x-name': encodeURIComponent(f.name || 'shared') } }))));
      return Response.redirect('./?shared', 303);
    })());
    return;
  }
  if (e.request.method !== 'GET') return;
  // The newest page when there is internet, the kept one when there is none.
  const page = e.request.mode === 'navigate' && (url.pathname === home.pathname || url.pathname === home.pathname + 'index.html');
  if (page) e.respondWith(fetch(e.request).then(r => { if (r.ok) { const copy = r.clone(); e.waitUntil(caches.open(KEEP).then(c => c.put('./', copy))); } return r; }).catch(() => caches.match('./', { ignoreSearch: true })));
  else if (FILES.some(f => new URL(f, home).pathname === url.pathname)) e.respondWith(caches.match(url.pathname).then(r => r || fetch(e.request)));
});
