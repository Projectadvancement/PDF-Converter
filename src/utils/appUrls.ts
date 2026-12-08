function normalizeBasePath(basePath = '/'): string {
  const trimmed = basePath.trim();
  if (!trimmed || trimmed === '/') return '/';
  const withLeading = trimmed.startsWith('/') ? trimmed : `/${trimmed}`;
  return withLeading.endsWith('/') ? withLeading : `${withLeading}/`;
}

export function resolveSharedAppUrl(currentOrigin: string, basePath = '/'): string {
  const trimmedOrigin = currentOrigin.trim().replace(/\/+$/, '');
  if (!trimmedOrigin) return '';

  const normalizedBase = normalizeBasePath(basePath);
  const suffix = normalizedBase === '/' ? '' : normalizedBase;

  try {
    return `${new URL(trimmedOrigin).origin}${suffix}`;
  } catch {
    return `${trimmedOrigin}${suffix}`;
  }
}

export function buildStandaloneInstallUrl(
  currentOrigin: string,
  basePath = '/'
): string {
  const clean = currentOrigin.trim().replace(/\/+$/, '');
  const normalizedBase = normalizeBasePath(basePath);
  if (!clean) return `${normalizedBase}?install=1`;
  return `${clean}${normalizedBase}?install=1`;
}

export function isEmbeddedInIframe(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    return window.self !== window.top;
  } catch {
    return true;
  }
}
