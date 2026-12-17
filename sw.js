/* Sổ hiện trường – service worker: giữ ứng dụng chạy khi mất mạng và phục vụ ảnh, bản vẽ lưu trên máy. */
const VER = 'sht-1.1.1';
const CORE = [
  './', './index.html', './huong-dan.html', './local.js', './export.js', './manifest.webmanifest',
  './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png', './icons/maskable-512.png',
  './fonts/hanken-grotesk-latin-400-normal.woff2', './fonts/hanken-grotesk-latin-500-normal.woff2', './fonts/hanken-grotesk-latin-600-normal.woff2', './fonts/hanken-grotesk-latin-700-normal.woff2',
  './fonts/hanken-grotesk-latin-ext-400-normal.woff2', './fonts/hanken-grotesk-latin-ext-500-normal.woff2', './fonts/hanken-grotesk-latin-ext-600-normal.woff2', './fonts/hanken-grotesk-latin-ext-700-normal.woff2',
  './fonts/hanken-grotesk-vietnamese-400-normal.woff2', './fonts/hanken-grotesk-vietnamese-500-normal.woff2', './fonts/hanken-grotesk-vietnamese-600-normal.woff2', './fonts/hanken-grotesk-vietnamese-700-normal.woff2',
  './fonts/Tinos-Regular.ttf', './fonts/Tinos-Bold.ttf', './fonts/Tinos-Italic.ttf', './fonts/Tinos-BoldItalic.ttf',
  './lib/pdf.min.js', './lib/pdf.worker.min.js', './lib/pdfmake.min.js', './lib/docx.umd.js'
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VER).then(c => c.addAll(CORE.map(u => new Request(u, {cache: 'reload'})))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== VER) await caches.delete(k);
    await self.clients.claim();
  })());
});
self.addEventListener('message', e => { if (e.data === 'claim') self.clients.claim(); });

function idb() {
  return new Promise((ok, no) => {
    const r = indexedDB.open('sohientruong', 1);
    r.onupgradeneeded = () => { const d = r.result; if (!d.objectStoreNames.contains('docs')) d.createObjectStore('docs', {keyPath: 'k'}); if (!d.objectStoreNames.contains('blobs')) d.createObjectStore('blobs', {keyPath: 'id'}); };
    r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
  });
}
async function blobResponse(id) {
  const d = await idb();
  const rec = await new Promise((ok, no) => { const q = d.transaction('blobs').objectStore('blobs').get(id); q.onsuccess = () => ok(q.result); q.onerror = () => no(q.error); });
  d.close();
  if (!rec) return new Response('', {status: 404});
  return new Response(rec.blob, {headers: {'Content-Type': rec.type || rec.blob.type || 'application/octet-stream', 'Cache-Control': 'no-store'}});
}

self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== 'GET') return;
  const i = u.pathname.indexOf('/_blob/');
  if (i >= 0) { e.respondWith(blobResponse(decodeURIComponent(u.pathname.slice(i + 7)))); return; }
  if (e.request.mode === 'navigate') {
    // trang chính luôn lấy từ bộ nhớ đệm của phiên bản hiện tại; bản mới đến cùng sw.js mới
    e.respondWith((async () => {
      const c = await caches.open(VER);
      const hit = (await c.match(e.request, {ignoreSearch: true})) || (await c.match('./index.html'));
      if (hit) return hit;
      try { return await fetch(e.request); } catch (err) { return Response.error(); }
    })());
    return;
  }
  e.respondWith((async () => {
    const hit = await caches.match(e.request, {ignoreSearch: true});
    if (hit) return hit;
    try { const r = await fetch(e.request); if (r.ok) { const c = await caches.open(VER); c.put(e.request, r.clone()); } return r; }
    catch (err) { return new Response('', {status: 504}); }
  })());
});
