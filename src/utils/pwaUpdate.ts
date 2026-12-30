export const OFFLINE_UPDATE_MESSAGE =
  'You are offline — running on your saved local version.';

export const UPDATE_FAILED_MESSAGE =
  'The new version could not be downloaded completely, so you still have the version you had. Check your connection and press Update again.';

export const UPDATE_CHECK_FAILED_MESSAGE =
  'Could not check for a new version. The app still works as before. Check your connection, or try again later.';

export const UP_TO_DATE_MESSAGE = 'You are on the latest version.';

export const PINNED_CACHE_NAME = 'pinned-app-cache';
// Renamed in upload 18: the old 'website-live-cache' can hold a version without an Update button in
// browser tabs, and saved copies are now kept until someone presses Update.
export const WEBSITE_CACHE_NAME = 'website-saved-cache';
export const UPDATE_CHECK_HEADER = 'x-sw-update-check';

export type UpdateCheckOutcome = 'offline' | 'check-failed' | 'up-to-date' | 'update-ready';

export interface StandaloneEnvLike {
  matchMedia?: (query: string) => { matches: boolean };
  navigator?: { standalone?: boolean };
  location?: { search?: string };
}

export interface ServiceWorkerLike {
  state: string;
}

export interface ServiceWorkerRegistrationLike {
  waiting?: ServiceWorkerLike | null;
  installing?: ServiceWorkerLike | null;
}

export function urlHasAppParam(rawUrl?: string | null): boolean {
  if (!rawUrl) return false;
  try {
    const parsed = new URL(rawUrl, 'https://localhost');
    return parsed.searchParams.get('app') === '1';
  } catch {
    return false;
  }
}

export function isInstalledAppRequest(params: {
  requestUrl: string;
  requestMode?: string;
  clientUrl?: string | null;
  referrerUrl?: string | null;
}): boolean {
  if (params.requestMode === 'navigate') {
    return urlHasAppParam(params.requestUrl);
  }
  return (
    urlHasAppParam(params.requestUrl) ||
    urlHasAppParam(params.clientUrl) ||
    urlHasAppParam(params.referrerUrl)
  );
}

export function detectStandaloneMode(env?: StandaloneEnvLike): boolean {
  const target =
    env ??
    (typeof window !== 'undefined'
      ? (window as unknown as StandaloneEnvLike)
      : undefined);

  if (!target) return false;

  const displayModeStandalone =
    typeof target.matchMedia === 'function'
      ? Boolean(target.matchMedia('(display-mode: standalone)')?.matches)
      : false;

  const iosStandalone = target.navigator?.standalone === true;

  const search = target.location?.search ?? '';
  const hasAppParam = search
    ? new URLSearchParams(search).get('app') === '1'
    : false;

  return displayModeStandalone || iosStandalone || hasAppParam;
}

export function extractAppShellAssetsFromHtml(
  html: string,
  baseUrl: string
): string[] {
  const urls = new Set<string>();
  let origin = '';
  try {
    origin = new URL(baseUrl).origin;
  } catch {
    return [];
  }

  const addIfSelf = (rawRef: string) => {
    const trimmed = rawRef.trim();
    if (
      !trimmed ||
      trimmed.startsWith('data:') ||
      trimmed.startsWith('blob:') ||
      trimmed.startsWith('mailto:') ||
      trimmed.startsWith('#')
    ) {
      return;
    }
    try {
      const resolved = new URL(trimmed, baseUrl);
      if (resolved.origin === origin) {
        urls.add(resolved.href);
      }
    } catch {
      // Ignore invalid URL references
    }
  };

  const scriptSrcRegex = /<script\b[^>]*\bsrc=["']([^"']+)["'][^>]*>/gi;
  let match: RegExpExecArray | null;
  while ((match = scriptSrcRegex.exec(html)) !== null) {
    addIfSelf(match[1]);
  }

  const linkTagRegex = /<link\b([^>]*)>/gi;
  while ((match = linkTagRegex.exec(html)) !== null) {
    const attrs = match[1];
    const hrefMatch = /\bhref=["']([^"']+)["']/i.exec(attrs);
    const relMatch = /\brel=["']([^"']+)["']/i.exec(attrs);
    if (!hrefMatch) continue;
    const rel = (relMatch?.[1] ?? '').toLowerCase();
    if (
      rel.includes('stylesheet') ||
      rel.includes('modulepreload') ||
      rel.includes('manifest') ||
      rel.includes('icon')
    ) {
      addIfSelf(hrefMatch[1]);
    }
  }

  return Array.from(urls);
}

export function hasServerVersionChanged(params: {
  pinnedHtml: string | null;
  liveHtml: string;
  pinnedAssetUrls: Iterable<string>;
  liveAssetUrls: string[];
}): boolean {
  const { pinnedHtml, liveHtml, pinnedAssetUrls, liveAssetUrls } = params;
  if (pinnedHtml === null) {
    return false;
  }

  if (pinnedHtml.trim() !== liveHtml.trim()) {
    return true;
  }

  const pinnedSet = new Set(pinnedAssetUrls);
  for (const assetUrl of liveAssetUrls) {
    if (!pinnedSet.has(assetUrl)) {
      return true;
    }
  }

  return false;
}

export function resolveUpdateCheckOutcome(params: {
  isOnline: boolean;
  registration: ServiceWorkerRegistrationLike | null | undefined;
  needRefreshSignal: boolean;
  /** Null when the website could not be reached. */
  serverUpdateDetected?: boolean | null;
}): UpdateCheckOutcome {
  if (!params.isOnline) {
    return 'offline';
  }

  if (params.serverUpdateDetected === null) {
    return 'check-failed';
  }

  if (
    params.serverUpdateDetected ||
    params.needRefreshSignal ||
    Boolean(params.registration?.waiting)
  ) {
    return 'update-ready';
  }

  return 'up-to-date';
}
