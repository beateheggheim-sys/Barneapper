// Lar appen åpnes uten dekning. Nettet brukes først, lageret bare når nettet svikter.
const C = 'mat-1', FILER = ['./', 'skann/zxing.js', 'skann/zxing_reader.wasm', '../icons/mat.png'];
self.addEventListener('install', e => { self.skipWaiting(); e.waitUntil(caches.open(C).then(c => c.addAll(FILER))); });
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x.startsWith('mat-') && x !== C).map(x => caches.delete(x)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || u.searchParams.has('v')) return;
  const nokkel = e.request.mode === 'navigate' ? new URL('./', self.registration.scope).href : e.request;
  e.respondWith((async () => {
    const c = await caches.open(C), lagret = await c.match(nokkel);
    if (lagret && u.pathname.includes('/skann/')) return lagret;
    const nett = (e.request.mode === 'navigate' ? fetch(nokkel, { cache: 'no-cache' }) : fetch(e.request)).then(r => { if (r.ok) c.put(nokkel, r.clone()); return r; });
    if (!lagret) return nett;
    nett.catch(() => {});
    return Promise.race([nett.catch(() => lagret), new Promise(r => setTimeout(() => r(lagret), 4000))]);
  })());
});
