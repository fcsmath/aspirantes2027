/* Portal Aspirantes 2027 — service worker
 * - deixa o portal instalável e abrindo rápido (guarda a "casca" do site)
 * - recebe as notificações: o aviso chega sem texto; aqui buscamos o texto na API
 */
const AMB = /aspirantes2027-dev/.test(self.location.pathname) ? 'dev' : 'prod';
const VERSAO = 'asp27-' + AMB + '-v1.1';
const CASCA = ['./', 'index.html', 'logo-320.webp', 'wallpaper.webp', 'manifest.webmanifest', 'icones/icone-192.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(VERSAO).then((c) => c.addAll(CASCA)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((ks) => Promise.all(ks.filter((k) => k.startsWith('asp27-' + AMB + '-') && k !== VERSAO).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Só arquivos do próprio site: rede primeiro, cópia guardada se estiver sem internet.
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  e.respondWith(
    fetch(e.request)
      .then((r) => {
        if (r.ok) { const copia = r.clone(); caches.open(VERSAO).then((c) => c.put(e.request, copia)); }
        return r;
      })
      .catch(() => caches.match(e.request, { ignoreSearch: true }).then((r) => r || caches.match('index.html')))
  );
});

async function lerCfg() {
  try {
    const r = await (await caches.open('asp27-cfg')).match(AMB === 'dev' ? 'cfg-dev' : 'cfg-prod');
    return r ? r.json() : null;
  } catch (e) { return null; }
}
async function ultimoMostrado(valor) {
  const c = await caches.open('asp27-cfg');
  if (valor !== undefined) return c.put('ultimo-' + AMB, new Response(String(valor)));
  const r = await c.match('ultimo-' + AMB);
  return r ? parseInt(await r.text(), 10) || 0 : 0;
}

self.addEventListener('push', (e) => {
  e.waitUntil((async () => {
    const icon = 'icones/icone-192.png', badge = 'icones/badge-96.png';
    let lista = [];
    try {
      const cfg = await lerCfg();
      if (cfg && cfg.api) {
        const r = await fetch(`${cfg.api}?senha=${encodeURIComponent(cfg.senha)}&notificacoes=1&t=${Date.now()}`);
        const j = await r.json();
        lista = (j && j.notificacoes) || [];
      }
    } catch (err) {}

    const visto = await ultimoMostrado();
    let novas = lista.filter((n) => n.id > visto).slice(0, 3);
    if (!novas.length && lista.length) novas = [lista[0]];
    if (!novas.length) {
      return self.registration.showNotification('Aspirantes 2027', { body: 'Tem novidade no portal.', icon, badge, tag: 'asp27' });
    }
    await ultimoMostrado(Math.max(visto, ...novas.map((n) => n.id)));
    await Promise.all(novas.reverse().map((n) =>
      self.registration.showNotification(n.titulo, { body: n.corpo, icon, badge, tag: 'asp27-' + n.id, data: { url: n.url } })
    ));
  })());
});

self.addEventListener('notificationclick', (e) => {
  e.notification.close();
  const alvo = (e.notification.data && e.notification.data.url) || './';
  e.waitUntil((async () => {
    const abas = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    for (const c of abas) {
      if (c.url.startsWith(new URL('./', self.location).href)) { await c.focus(); return; }
    }
    await self.clients.openWindow(alvo);
  })());
});
