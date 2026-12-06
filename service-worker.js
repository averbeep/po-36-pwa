/* Service Worker — Учет электроэнергии ПО-36 */
'use strict';

const VERSION = 'po36-v1.0.0';

const APP_SHELL = [
  './',
  './index.html',
  './styles.css',
  './app.js',
  './manifest.json',
  './template.docx',
  './icons/icon-180.png',
  './icons/icon-192.png',
  './icons/icon-512.png',
];

const CDN = [
  'https://cdnjs.cloudflare.com/ajax/libs/docxtemplater/3.67.6/docxtemplater.min.js',
  'https://cdn.jsdelivr.net/npm/pizzip@3.2.0/dist/pizzip.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/FileSaver.js/2.0.5/FileSaver.min.js',
];

self.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(VERSION);
    // Оболочка приложения — обязательно; CDN — по возможности (офлайн после первого запуска).
    await cache.addAll(APP_SHELL);
    try { await cache.addAll(CDN); } catch (e) { console.warn('CDN не закеширован:', e); }
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)));
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  // Навигация: сеть в приоритете, офлайн — index.html из кеша
  if (req.mode === 'navigate') {
    event.respondWith((async () => {
      try {
        const fresh = await fetch(req);
        const cache = await caches.open(VERSION);
        cache.put('./index.html', fresh.clone()).catch(() => {});
        return fresh;
      } catch {
        const cache = await caches.open(VERSION);
        return (await cache.match('./index.html')) || Response.error();
      }
    })());
    return;
  }

  // Остальное: сначала кеш, затем сеть
  event.respondWith((async () => {
    const cached = await caches.match(req);
    if (cached) return cached;
    try {
      const fresh = await fetch(req);
      if (fresh.ok && (req.url.startsWith(self.location.origin) || CDN.includes(req.url))) {
        const cache = await caches.open(VERSION);
        cache.put(req, fresh.clone()).catch(() => {});
      }
      return fresh;
    } catch {
      return Response.error();
    }
  })());
});