/* 営業受注アプリ Service Worker（電波がなくても開けるようにする）
 * - 画面（eigyo-juchu.html）：まずネットから取り直す（cache:'reload'）。4秒で返らない・圏外なら保存済みを出す
 *   → 古い版が残り続ける問題（内職アプリ v1）を起こさない
 * - 部品（jsdelivr の版指定URL）：中身が変わらないので、保存済みを優先
 * - 保管サーバ（script.google.com）への送信には触らない
 */
const VER = '2026-12-13-1';
const CACHE = 'eigyo-juchu-' + VER;
const PAGE = new URL('eigyo-juchu.html', self.registration.scope.replace(/eigyo-juchu\.html.*$/, '')).href;
const LIBS = [
  'https://cdn.jsdelivr.net/npm/@azure/msal-browser@3.27.0/lib/msal-browser.min.js',
  'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
  'https://cdn.jsdelivr.net/npm/encoding-japanese@2.2.0/encoding.min.js',
  'https://cdn.jsdelivr.net/npm/@zxing/library@0.21.3/umd/index.min.js',
  'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js',
  'https://cdn.jsdelivr.net/npm/jspdf@2.5.2/dist/jspdf.umd.min.js'
];

self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const c = await caches.open(CACHE);
    await Promise.all([PAGE].concat(LIBS).map(async u => {
      try { const r = await fetch(new Request(u, { cache: 'reload', mode: u === PAGE ? 'same-origin' : 'cors' })); if (r.ok) await c.put(u, r); } catch (_) {}
    }));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k.startsWith('eigyo-juchu-') && k !== CACHE) await caches.delete(k);
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin === self.location.origin && url.pathname.endsWith('/eigyo-juchu.html')) { e.respondWith(page(req)); return; }
  if (LIBS.includes(req.url)) { e.respondWith(lib(req)); return; }
});

async function page(req) {
  const c = await caches.open(CACHE);
  const net = fetch(req.url, { cache: 'reload', credentials: 'same-origin' }).then(async r => {
    if (r.ok) await c.put(PAGE, r.clone());
    return r;
  });
  const timeout = new Promise(res => setTimeout(() => res(null), 4000));
  try {
    const r = await Promise.race([net, timeout]);
    if (r) return r;
  } catch (_) { /* 圏外 */ }
  const hit = await c.match(PAGE);
  if (hit) { net.catch(() => {}); return hit; }
  return net;   // 保存が無ければネットを待つ
}

async function lib(req) {
  const c = await caches.open(CACHE);
  const hit = await c.match(req.url);
  if (hit) return hit;
  const r = await fetch(req);
  if (r.ok) await c.put(req.url, r.clone());
  return r;
}
