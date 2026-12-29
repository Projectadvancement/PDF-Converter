import {
  PINNED_CACHE_NAME,
  UPDATE_CHECK_HEADER,
  WEBSITE_CACHE_NAME,
  extractAppShellAssetsFromHtml,
  isInstalledAppRequest,
  urlHasAppParam,
} from './utils/pwaUpdate';

interface WBManifestEntry {
  url: string;
  revision: string | null;
}

interface SWExtendableEvent extends Event {
  waitUntil(promise: Promise<unknown>): void;
}

interface SWFetchEvent extends SWExtendableEvent {
  readonly request: Request;
  readonly clientId: string;
  respondWith(response: Promise<Response> | Response): void;
}

interface SWMessageEvent extends SWExtendableEvent {
  readonly data: unknown;
  readonly ports: readonly MessagePort[];
}

interface SWClient {
  readonly url: string;
}

interface SWGlobalScope {
  readonly location: Location;
  readonly registration: { readonly scope: string };
  readonly clients: {
    claim(): Promise<void>;
    get(id: string): Promise<SWClient | undefined>;
    matchAll(options: { type: 'window'; includeUncontrolled: boolean }): Promise<readonly SWClient[]>;
  };
  readonly __WB_MANIFEST: Array<WBManifestEntry | string>;
  skipWaiting(): Promise<void>;
  addEventListener(type: 'install', listener: (event: SWExtendableEvent) => void): void;
  addEventListener(type: 'activate', listener: (event: SWExtendableEvent) => void): void;
  addEventListener(type: 'fetch', listener: (event: SWFetchEvent) => void): void;
  addEventListener(type: 'message', listener: (event: SWMessageEvent) => void): void;
}

declare const self: SWGlobalScope;

function getManifestAssetUrls(extraUrls: string[] = []): string[] {
  const scope = self.registration.scope;
  const rawManifest = self.__WB_MANIFEST;
  const manifest = Array.isArray(rawManifest) ? rawManifest : [];
  const urls = new Set<string>();

  urls.add(new URL('index.html', scope).href);

  for (const entry of manifest) {
    const rawUrl = typeof entry === 'string' ? entry : entry.url;
    if (!rawUrl) continue;
    try {
      const resolved = new URL(rawUrl, scope);
      if (resolved.origin === self.location.origin) {
        urls.add(resolved.href);
      }
    } catch {
      // Ignore invalid manifest entry
    }
  }

  for (const rawUrl of extraUrls) {
    if (!rawUrl) continue;
    try {
      const resolved = new URL(rawUrl, scope);
      if (resolved.origin === self.location.origin) {
        urls.add(resolved.href);
      }
    } catch {
      // Ignore invalid extra URL
    }
  }

  return Array.from(urls);
}

interface SnapshotEntry {
  url: string;
  body: ArrayBuffer;
  status: number;
  statusText: string;
  headers: Array<[string, string]>;
}

const SNAPSHOT_FETCH_CONCURRENCY = 6;

function toSnapshotHeaders(headers: Headers): Array<[string, string]> {
  const result: Array<[string, string]> = [];
  headers.forEach((value, key) => {
    result.push([key, value]);
  });
  return result;
}

function buildSnapshotResponse(entry: SnapshotEntry): Response {
  return new Response(entry.body, {
    status: entry.status,
    statusText: entry.statusText,
    headers: entry.headers,
  });
}

/** Throws when the connection fails, because a copy with holes in it does not work offline. */
async function fetchFreshForSnapshot(url: string): Promise<SnapshotEntry | null> {
  // Names in assets/ change whenever the content does, so a saved copy is as good as a new one.
  const saved = url.includes('/assets/') ? await caches.match(url) : undefined;
  const resp = saved ?? (await fetch(url, { cache: 'reload' }));
  // The list can name files that a newer version no longer has.
  if (resp.status === 404) return null;
  if (!resp.ok) throw new Error(`Failed to fetch ${url}`);
  return {
    url,
    body: await resp.arrayBuffer(),
    status: resp.status,
    statusText: resp.statusText,
    headers: toSnapshotHeaders(resp.headers),
  };
}

async function fetchSnapshotAssets(urls: string[]): Promise<SnapshotEntry[]> {
  const indexUrl = new URL('index.html', self.registration.scope).href;
  const indexResp = await fetch(indexUrl, { cache: 'reload' });
  if (!indexResp || !indexResp.ok) {
    throw new Error('Failed to fetch app shell index.html');
  }

  const indexBody = await indexResp.arrayBuffer();
  const indexHtml = new TextDecoder().decode(indexBody);
  const discoveredFromHtml = extractAppShellAssetsFromHtml(indexHtml, indexUrl);
  // The page of a version published a moment ago needs files that this worker's list does not have.
  const ownUrls = getManifestAssetUrls();
  if (discoveredFromHtml.some((url) => url.includes('/assets/') && !ownUrls.includes(url))) {
    throw new Error('A newer version was just published');
  }
  const queue = Array.from(new Set([...urls, ...discoveredFromHtml])).filter(
    (u) => u !== indexUrl
  );

  const fetchedEntries: SnapshotEntry[] = [
    {
      url: indexUrl,
      body: indexBody,
      status: indexResp.status,
      statusText: indexResp.statusText,
      headers: toSnapshotHeaders(indexResp.headers),
    },
  ];

  const workerCount = Math.min(SNAPSHOT_FETCH_CONCURRENCY, queue.length);
  await Promise.all(
    Array.from({ length: workerCount }, async () => {
      while (queue.length > 0) {
        const nextUrl = queue.shift();
        if (!nextUrl) continue;
        const entry = await fetchFreshForSnapshot(nextUrl);
        if (entry) {
          fetchedEntries.push(entry);
        }
      }
    })
  );

  return fetchedEntries;
}

async function writeSnapshotToCache(
  cache: Cache,
  fetchedEntries: SnapshotEntry[],
  keepOldFiles = false
): Promise<void> {
  // index.html goes in after the files it needs, and old files go last, so that being cut off
  // halfway leaves the old version working.
  const [index, ...assets] = fetchedEntries;
  await Promise.all(assets.map((entry) => cache.put(entry.url, buildSnapshotResponse(entry))));
  await cache.put(index.url, buildSnapshotResponse(index));

  if (keepOldFiles) return;
  const nextUrlSet = new Set(fetchedEntries.map((e) => e.url));
  const existing = await cache.keys();
  await Promise.all(
    existing
      .filter((req) => !nextUrlSet.has(req.url))
      .map((req) => cache.delete(req))
  );
}

/** Whether another app window is open. It keeps running the old version, so it still needs the old files. */
async function hasOtherAppWindow(): Promise<boolean> {
  const windows = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
  return windows.filter((client) => urlHasAppParam(client.url)).length > 1;
}

self.addEventListener('install', (event) => {
  // Never call self.skipWaiting() automatically so active sessions stay untouched
  event.waitUntil(
    (async () => {
      const urls = getManifestAssetUrls();

      const hasPinned = await caches.has(PINNED_CACHE_NAME);
      const pinnedCache = await caches.open(PINNED_CACHE_NAME);
      const existingPinnedKeys = hasPinned ? await pinnedCache.keys() : [];
      const needsPinnedSnapshot = existingPinnedKeys.length === 0;

      // If this fails, the install fails and the browser tries again on the next visit. The site
      // itself keeps working, but must not claim to be ready for offline use.
      const fetchedEntries = await fetchSnapshotAssets(urls);

      // Snapshot into pinned-app-cache ONLY if it does not exist yet or is empty
      if (needsPinnedSnapshot) {
        await writeSnapshotToCache(pinnedCache, fetchedEntries);
      }

      // Refresh website live cache independently
      const websiteCache = await caches.open(WEBSITE_CACHE_NAME);
      await writeSnapshotToCache(websiteCache, fetchedEntries);
    })()
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    (async () => {
      // Remove legacy caches only; NEVER delete pinned-app-cache or website-live-cache
      const names = await caches.keys();
      await Promise.all(
        names
          .filter((name) => name !== PINNED_CACHE_NAME && name !== WEBSITE_CACHE_NAME)
          .map((name) => caches.delete(name))
      );
      await self.clients.claim();
    })()
  );
});

async function handleInstalledAppRequest(request: Request): Promise<Response> {
  const pinnedCache = await caches.open(PINNED_CACHE_NAME);
  const indexUrl = new URL('index.html', self.registration.scope).href;

  if (request.mode === 'navigate') {
    const cachedNav =
      (await pinnedCache.match(request)) ?? (await pinnedCache.match(indexUrl));
    if (cachedNav) {
      return cachedNav;
    }

    const networkNav = await fetch(request);
    if (networkNav && networkNav.ok && networkNav.type === 'basic') {
      await pinnedCache.put(indexUrl, networkNav.clone());
    }
    return networkNav;
  }

  const cachedAsset = await pinnedCache.match(request);
  if (cachedAsset) {
    return cachedAsset;
  }

  // Only reached on cache miss (e.g. un-manifested dev asset)
  const networkAsset = await fetch(request);
  if (networkAsset && networkAsset.ok && networkAsset.type === 'basic') {
    await pinnedCache.put(request, networkAsset.clone());
  }
  return networkAsset;
}

async function handleWebsiteRequest(request: Request): Promise<Response> {
  const websiteCache = await caches.open(WEBSITE_CACHE_NAME);
  const indexUrl = new URL('index.html', self.registration.scope).href;

  try {
    const networkResp =
      request.mode === 'navigate'
        ? await fetch(request.url, { cache: 'no-cache' })
        : await fetch(request);
    if (networkResp && networkResp.ok && networkResp.type === 'basic') {
      const targetKey = request.mode === 'navigate' ? indexUrl : request;
      await websiteCache.put(targetKey, networkResp.clone());
    }
    return networkResp;
  } catch {
    if (request.mode === 'navigate') {
      const fallback =
        (await websiteCache.match(request)) ?? (await websiteCache.match(indexUrl));
      if (fallback) return fallback;
    } else {
      const cached = await websiteCache.match(request);
      if (cached) return cached;
    }
    return new Response('Offline', { status: 503, statusText: 'Offline' });
  }
}

self.addEventListener('fetch', (event) => {
  const { request } = event;
  if (request.method !== 'GET') return;

  const reqUrl = new URL(request.url);
  if (reqUrl.origin !== self.location.origin) return;

  // An update check goes to the website itself. Left to the browser, because an answer that never
  // comes would keep this worker busy and stop a new version from taking over.
  if (
    request.headers.get(UPDATE_CHECK_HEADER) === '1' ||
    reqUrl.searchParams.has('__sw_check')
  ) {
    return;
  }

  event.respondWith(
    (async () => {
      const client = event.clientId ? await self.clients.get(event.clientId) : undefined;
      const isInstalled = isInstalledAppRequest({
        requestUrl: request.url,
        requestMode: request.mode,
        clientUrl: client?.url,
        referrerUrl: request.referrer,
      });

      if (isInstalled) {
        return handleInstalledAppRequest(request);
      }

      return handleWebsiteRequest(request);
    })()
  );
});

self.addEventListener('message', (event) => {
  const payload = event.data as { type?: string; extraUrls?: string[] } | null;
  if (!payload || typeof payload.type !== 'string') return;

  if (payload.type === 'SKIP_WAITING') {
    void self.skipWaiting();
    return;
  }

  if (payload.type === 'REFRESH_PINNED_CACHE') {
    const replyPort = event.ports?.[0];
    event.waitUntil(
      (async () => {
        try {
          const extra = Array.isArray(payload.extraUrls) ? payload.extraUrls : [];
          const urls = getManifestAssetUrls(extra);
          const pinnedCache = await caches.open(PINNED_CACHE_NAME);
          const fetchedEntries = await fetchSnapshotAssets(urls);
          // Old files that stay behind are removed by the next update.
          await writeSnapshotToCache(pinnedCache, fetchedEntries, await hasOtherAppWindow());
          replyPort?.postMessage({ ok: true });
        } catch (err) {
          replyPort?.postMessage({
            ok: false,
            error: err instanceof Error ? err.message : 'Failed to update pinned cache.',
          });
        }
      })()
    );
  }
});
