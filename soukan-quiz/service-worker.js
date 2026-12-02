/**
 * Service Worker(オフライン対応)
 * - インストール時に必要な全ファイルを事前キャッシュする
 * - 以後はキャッシュ優先で返すため、圏外でも起動・学習できる
 *
 * ★ アプリや Excel を差し替えたら CACHE_VERSION の数字を上げること
 */
const CACHE_PREFIX = 'soukan-quiz-';
const CACHE_VERSION = 'v1';
const CACHE_NAME = CACHE_PREFIX + CACHE_VERSION;

// すべて相対パス(サブフォルダに公開しても動くようにするため)
const PRECACHE = [
  './',
  './index.html',
  './style.css',
  './app.js',
  './manifest.json',
  './assets/keywords.xlsx',
  './assets/xlsx.mini.min.js',
  './assets/chart.umd.js',
  './assets/apple-touch-icon.png',
  './assets/icon-192.png',
  './assets/icon-512.png',
  './assets/icon-maskable-512.png',
];

self.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    // cache:'reload' でブラウザの HTTP キャッシュを避け、最新版を取り込む
    await cache.addAll(PRECACHE.map((url) => new Request(url, { cache: 'reload' })));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    // このアプリの古いキャッシュだけを削除する
    const keys = await caches.keys();
    await Promise.all(keys
      .filter((k) => k.startsWith(CACHE_PREFIX) && k !== CACHE_NAME)
      .map((k) => caches.delete(k)));
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', (event) => {
  const { request } = event;
  if (request.method !== 'GET') return;
  if (new URL(request.url).origin !== self.location.origin) return;

  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    const cached = await cache.match(request, { ignoreSearch: true });
    if (cached) return cached;
    try {
      return await fetch(request);
    } catch (err) {
      // オフラインで画面遷移した場合はトップ画面を返す
      if (request.mode === 'navigate') {
        const top = await cache.match('./index.html');
        if (top) return top;
      }
      return new Response('オフラインのため取得できません', {
        status: 503,
        headers: { 'Content-Type': 'text/plain; charset=utf-8' },
      });
    }
  })());
});
