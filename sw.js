const revision = '9e31d3886dd0a4b5';
const paths = ["./index.html", "./style.css", "./app.js", "./manifest.webmanifest", "./icon-192.png", "./icon-512.png", "./apple-touch-icon.png"];

const prefix = 'pocket-table-' + self.registration.scope + '-';
const cacheName = prefix + revision;
const home = new URL('./index.html', self.registration.scope).href;
const assets = paths.map(path => new URL(path, self.registration.scope).href);
self.addEventListener('install', event => {
    event.waitUntil((async () => {
        const cache = await caches.open(cacheName);
        await cache.addAll(assets.map(url => new Request(url, {cache: 'reload'})));
        await self.skipWaiting();
    })());
});
self.addEventListener('activate', event => {
    event.waitUntil((async () => {
        for (const key of await caches.keys()) {
            if (key.startsWith(prefix) && key !== cacheName) await caches.delete(key);
        }
        await self.clients.claim();
    })());
});
self.addEventListener('fetch', event => {
    const {request} = event;
    if (request.method !== 'GET' || !request.url.startsWith(self.registration.scope)) return;
    const url = new URL(request.url);
    url.search = '';
    if (request.mode === 'navigate' && (url.href === home || url.href === self.registration.scope)) {
        event.respondWith(caches.open(cacheName).then(cache => cache.match(home)).then(response => response ?? fetch(request)));
    } else if (assets.includes(url.href)) {
        event.respondWith(caches.open(cacheName).then(cache => cache.match(url.href)).then(response => response ?? fetch(request)));
    }
});
