// 서비스 워커: 앱 셸 precache + cmaps/표준 폰트 runtime cache-first.
// 새 배포 때는 VERSION을 올리면 이전 캐시가 정리된다.
const VERSION = 'v2';
const SHELL_CACHE = `trip-shell-${VERSION}`;
const RUNTIME_CACHE = 'trip-runtime-v1';

const SHELL = [
  './', 'index.html', 'style.css', 'app.js', 'db.js', 'util.js', 'pwa.js',
  'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-180.png', 'icons/icon.svg',
  'vendor/pdf.min.mjs', 'vendor/pdf.worker.min.mjs', 'vendor/pptx-preview.umd.js', 'vendor/pdf_viewer.css', 'core.js', 'viewer.js', 'layers.js', 'search.js', 'library.js', 'ui.js', 'backup.js', 'snapshot.js',
  'vendor/fonts/sans-400.woff2', 'vendor/fonts/sans-700.woff2', 'vendor/fonts/serif-700.woff2',
  // 한글 PDF에 자주 쓰이는 cmap
  'vendor/cmaps/UniKS-UCS2-H.bcmap', 'vendor/cmaps/UniKS-UCS2-V.bcmap',
  'vendor/cmaps/UniKS-UTF16-H.bcmap', 'vendor/cmaps/UniKS-UTF16-V.bcmap',
  'vendor/cmaps/KSC-EUC-H.bcmap', 'vendor/cmaps/KSC-EUC-V.bcmap',
  'vendor/cmaps/KSCms-UHC-H.bcmap', 'vendor/cmaps/KSCms-UHC-V.bcmap',
  'vendor/cmaps/Adobe-Korea1-UCS2.bcmap',
];

self.addEventListener('install', (e) => {
  e.waitUntil((async () => {
    const cache = await caches.open(SHELL_CACHE);
    await cache.addAll(SHELL.map((u) => new Request(u, { cache: 'reload' })));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', (e) => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) {
      if (k !== SHELL_CACHE && k !== RUNTIME_CACHE) await caches.delete(k);
    }
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;

  e.respondWith((async () => {
    if (req.mode === 'navigate') {
      const shell = await caches.open(SHELL_CACHE);
      return (await shell.match('index.html')) || fetch(req).catch(() => Response.error());
    }
    const hit = await caches.match(req, { ignoreSearch: true });
    if (hit) return hit;
    try {
      const res = await fetch(req);
      if (res.ok && /\/vendor\/(cmaps|standard_fonts)\//.test(url.pathname)) {
        (await caches.open(RUNTIME_CACHE)).put(req, res.clone());
      }
      return res;
    } catch (err) {
      return Response.error();
    }
  })());
});
