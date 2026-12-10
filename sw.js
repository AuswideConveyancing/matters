/* Auswide Matter Manager service worker  –  version 2.10.18-pwa  (build.py stamps the version; the cache name changes every release)
   WHAT IT DOES: keeps only the static app shell (index.html, the web-app manifest and the icons) so the installed app opens
   and, if the network is down, still shows the app. index.html is NETWORK-FIRST so a new release arrives promptly.
   WHAT IT NEVER DOES: it never handles, reads or caches anything outside the app's own shell files. Microsoft Graph, SharePoint,
   login.microsoftonline.com, Xero, Hazletts and every other address are not intercepted at all (they go straight to the network),
   so no client data, token or sign-in response can end up in a cache. auth.html, the add-in pages and precedents-pack are not touched either. */
'use strict';
const VERSION = '2.10.18-pwa';
const CACHE_PREFIX = 'awmm-shell-';
const CACHE = CACHE_PREFIX + VERSION;
const SCOPE = self.registration.scope;                      /* e.g. https://auswideconveyancing.github.io/matters/ */
const INDEX = new URL('index.html', SCOPE).href;
const SHELL_FILES = ['index.html', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png', 'icons/favicon-32.png'];
const SHELL = SHELL_FILES.map(p => new URL(p, SCOPE).href);
/* Belt and braces: even if the rules below were ever loosened, these addresses are refused. */
const NEVER = [/(^|\.)graph\.microsoft\.com$/i, /(^|\.)microsoft\.com$/i, /(^|\.)microsoftonline\.com$/i, /(^|\.)microsoftonline-p\.com$/i, /(^|\.)live\.com$/i,
  /(^|\.)sharepoint\.com$/i, /(^|\.)office\.com$/i, /(^|\.)office365\.com$/i, /(^|\.)office\.net$/i, /(^|\.)xero\.com$/i, /(^|\.)hazlett\.com\.au$/i, /(^|\.)infotrack\.com\.au$/i, /(^|\.)pleasesign\.com\.au$/i];
const AUTH_PARAMS = /[?&#](code|state|id_token|access_token|error|error_description|client_info|session_state)=/i;
function neverCache(url) {
  if (url.origin !== self.location.origin) return true;       /* anything not from our own site */
  if (NEVER.some(re => re.test(url.hostname))) return true;
  if (AUTH_PARAMS.test(url.search + url.hash)) return true;   /* sign-in / OAuth return URLs */
  return false;
}
function isShellFile(url) { return SHELL.includes(url.origin + url.pathname); }
function isAppPage(request, url) { return request.mode === 'navigate' && (url.origin + url.pathname === SCOPE || url.origin + url.pathname === INDEX); }

self.addEventListener('install', event => {
  /* No skipWaiting() here: the page shows "Update available – Reload" and asks us to take over (message below). */
  event.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' })))));
});
self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    for (const k of await caches.keys()) if (k.startsWith(CACHE_PREFIX) && k !== CACHE) await caches.delete(k);
    await self.clients.claim();
  })());
});
self.addEventListener('message', event => {
  if (event.data && event.data.type === 'SKIP_WAITING') self.skipWaiting();
  if (event.data && event.data.type === 'GET_VERSION' && event.source) event.source.postMessage({ type: 'VERSION', version: VERSION, cache: CACHE });
});

function withTimeout(promise, ms) { return new Promise((res, rej) => { const t = setTimeout(() => rej(new Error('timeout')), ms); promise.then(v => { clearTimeout(t); res(v); }, e => { clearTimeout(t); rej(e); }); }); }
async function networkFirstIndex(request, url) {
  const cache = await caches.open(CACHE);
  try {
    const res = await withTimeout(fetch(url.search ? request : new Request(INDEX, { cache: 'no-cache' })), 8000);
    if (res && res.ok && res.type === 'basic' && !url.search && !neverCache(url)) cache.put(INDEX, res.clone());
    return res;
  } catch (e) {
    const hit = await cache.match(INDEX);
    if (hit) return hit;
    throw e;
  }
}
async function cacheFirst(request, url) {
  const cache = await caches.open(CACHE);
  const hit = await cache.match(url.origin + url.pathname);
  if (hit) return hit;
  const res = await fetch(request);
  if (res && res.ok && res.type === 'basic') cache.put(url.origin + url.pathname, res.clone());
  return res;
}
self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;                       /* never handle writes */
  const url = new URL(request.url);
  if (request.headers.has('Authorization')) return;           /* never handle authenticated requests */
  if (url.origin !== self.location.origin) return;            /* Graph, SharePoint, login.microsoftonline.com ... go straight to the network */
  if (isAppPage(request, url)) { event.respondWith(networkFirstIndex(request, url)); return; }
  if (isShellFile(url) && !neverCache(url)) { event.respondWith(cacheFirst(request, url)); return; }
  /* everything else (auth.html, add-in pages, precedents-pack, install files ...): not handled */
});
