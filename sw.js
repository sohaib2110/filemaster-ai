const VERSION = 'sohaib-v3';
const FILES = ["./", "css/styles.css", "icons/icon-192.png", "icons/icon-512.png", "index.html", "js/app.js", "js/converters.js", "js/i18n.js", "js/pdftext.js", "js/pwa.js", "js/ui.js", "js/util.js", "manifest.webmanifest", "tests/results.json", "vendor/docx/docx.iife.js", "vendor/html2canvas/html2canvas.min.js", "vendor/jspdf/jspdf.umd.min.js", "vendor/jszip/jszip.min.js", "vendor/mammoth/mammoth.browser.min.js", "vendor/pdfjs/pdf.min.mjs", "vendor/pdfjs/pdf.worker.min.mjs", "vendor/pdflib/pdf-lib.min.js", "vendor/pptxgen/pptxgen.bundle.js", "vendor/tessdata/ara.traineddata.gz", "vendor/tessdata/eng.traineddata.gz", "vendor/tesseract/tesseract-core-lstm.wasm.js", "vendor/tesseract/tesseract-core-simd-lstm.wasm.js", "vendor/tesseract/tesseract.min.js", "vendor/tesseract/worker.min.js", "vendor/xlsx/xlsx.full.min.js"];
self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const c = await caches.open(VERSION);
    await c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })));
    self.skipWaiting();
  })());
});
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== VERSION) await caches.delete(k);
    await self.clients.claim();
    const cl = await self.clients.matchAll();
    cl.forEach(c => c.postMessage({ type: 'offline-ready' }));
  })());
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;
  e.respondWith((async () => {
    const hit = await caches.match(req, { ignoreSearch: true });
    if (hit) return hit;
    if (req.mode === 'navigate') { const i = await caches.match('index.html'); if (i) return i; }
    try { return await fetch(req); } catch (err) { return new Response('offline', { status: 503 }); }
  })());
});
