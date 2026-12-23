// =============================================================================
// LMP Invoicing System — sw.js
// Service worker: caches all app shell files for offline support.
// CDN libraries (SheetJS, ExcelJS) are NOT cached — pulled fresh each session.
// =============================================================================

const CACHE = 'lmp-invoicing-v64';
const FILES = [
  './',
  './index.html',
  './poc-app.js',
  './tsr-app.js',
  './tsr-validation-app.js',
  './tsr-order-app.js',
  './tsr-core.js',
  './tsr-planner-app.js',
  './tsr-newpo-app.js',
  './tsr-receiving-app.js',
  './file-sources.js',
  './contractor-deductions.js',
  './ledger-builder.js',
  './contractor-folders.js',
  './contractor-app.js',
  './finance-app.js',
  './acceptance-check-app.js',
  './fac-core.js',
  './fac-check-app.js',
  './styles.css',
  './manifest.json',
  './icon-192.png',
  './icon-512.png',
  './LMP Logo White.png'
];

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  e.respondWith(
    caches.match(e.request).then(r => r || fetch(e.request))
  );
});
