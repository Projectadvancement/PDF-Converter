import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { registerSW } from 'virtual:pwa-register';
import {
  buildStandaloneInstallUrl,
  isEmbeddedInIframe,
  resolveSharedAppUrl,
} from '../utils/appUrls';
import {
  OFFLINE_UPDATE_MESSAGE,
  PINNED_CACHE_NAME,
  UPDATE_CHECK_HEADER,
  UP_TO_DATE_MESSAGE,
  detectStandaloneMode,
  extractAppShellAssetsFromHtml,
  hasServerVersionChanged,
  resolveUpdateCheckOutcome,
} from '../utils/pwaUpdate';

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed'; platform: string }>;
}

export interface PWAInstallState {
  isInstallable: boolean;
  isInstalled: boolean;
  isStandalone: boolean;
  isIOS: boolean;
  isInIframe: boolean;
  installIntent: boolean;
  dismissInstallIntent: () => void;
  sharedAppUrl: string;
  standaloneInstallUrl: string;
  install: () => Promise<boolean>;
}

export type UpdateNotice =
  | { type: 'offline'; message: string }
  | { type: 'up-to-date'; message: string }
  | null;

export interface PWAUpdateState {
  updateAvailable: boolean;
  isChecking: boolean;
  showConfirmModal: boolean;
  notice: UpdateNotice;
  checkForUpdate: () => Promise<void>;
  agreeUpdate: () => Promise<void>;
  ignoreUpdate: () => void;
  dismissNotice: () => void;
}

interface PendingServerSnapshot {
  indexUrl: string;
  liveHtml: string;
  liveAssetUrls: string[];
}

function waitForInstallingWorker(
  worker: ServiceWorker | null | undefined,
  timeoutMs = 10000
): Promise<void> {
  if (!worker || worker.state !== 'installing') {
    return Promise.resolve();
  }

  return new Promise((resolve) => {
    let settled = false;
    const finish = () => {
      if (settled) return;
      settled = true;
      window.clearTimeout(timer);
      worker.removeEventListener('statechange', onStateChange);
      resolve();
    };
    const onStateChange = () => {
      if (worker.state !== 'installing') {
        finish();
      }
    };
    const timer = window.setTimeout(finish, timeoutMs);
    worker.addEventListener('statechange', onStateChange);
  });
}

async function requestSwRefreshPinnedCache(
  worker: ServiceWorker | null | undefined,
  extraUrls: string[],
  timeoutMs = 15000
): Promise<boolean> {
  if (!worker || typeof worker.postMessage !== 'function' || typeof MessageChannel === 'undefined') {
    return false;
  }

  return new Promise((resolve) => {
    let settled = false;
    const channel = new MessageChannel();
    const finish = (ok: boolean) => {
      if (settled) return;
      settled = true;
      window.clearTimeout(timer);
      channel.port1.onmessage = null;
      resolve(ok);
    };

    const timer = window.setTimeout(() => finish(false), timeoutMs);
    channel.port1.onmessage = (event) => {
      const data = event.data as { ok?: boolean } | null;
      finish(Boolean(data?.ok));
    };

    try {
      worker.postMessage({ type: 'REFRESH_PINNED_CACHE', extraUrls }, [channel.port2]);
    } catch {
      finish(false);
    }
  });
}

async function updatePinnedCacheDirectly(snapshot: PendingServerSnapshot): Promise<void> {
  if (typeof caches === 'undefined') return;
  const pinnedCache = await caches.open(PINNED_CACHE_NAME);

  const indexResp = new Response(snapshot.liveHtml, {
    status: 200,
    headers: { 'Content-Type': 'text/html; charset=utf-8' },
  });
  await pinnedCache.put(snapshot.indexUrl, indexResp);

  await Promise.all(
    snapshot.liveAssetUrls.map(async (assetUrl) => {
      try {
        const resp = await fetch(assetUrl, {
          cache: 'reload',
          headers: { [UPDATE_CHECK_HEADER]: '1' },
        });
        if (resp.ok && resp.type === 'basic') {
          await pinnedCache.put(assetUrl, resp);
        }
      } catch {
        // Ignore individual non-critical asset failures
      }
    })
  );
}

export function usePWAInstall(): PWAInstallState {
  const [deferredPrompt, setDeferredPrompt] = useState<BeforeInstallPromptEvent | null>(null);
  const [isStandalone, setIsStandalone] = useState<boolean>(() => detectStandaloneMode());
  const [isInstalled, setIsInstalled] = useState<boolean>(() => detectStandaloneMode());
  const [isIOS, setIsIOS] = useState(false);
  const [isInIframe, setIsInIframe] = useState(false);
  const [installIntent, setInstallIntent] = useState(false);

  const origin = typeof window !== 'undefined' ? window.location.origin : '';

  const baseUrl = import.meta.env.BASE_URL || '/';

  const sharedAppUrl = useMemo(
    () =>
      resolveSharedAppUrl(
        origin,
        import.meta.env.VITE_SHARED_APP_URL as string | undefined,
        baseUrl
      ),
    [origin, baseUrl]
  );

  const standaloneInstallUrl = useMemo(
    () => buildStandaloneInstallUrl(origin, baseUrl),
    [origin, baseUrl]
  );

  useEffect(() => {
    const standaloneNow = detectStandaloneMode();
    setIsStandalone(standaloneNow);
    if (standaloneNow) {
      setIsInstalled(true);
    }

    const userAgent = window.navigator.userAgent.toLowerCase();
    setIsIOS(/iphone|ipad|ipod/.test(userAgent));
    setIsInIframe(isEmbeddedInIframe());

    const params = new URLSearchParams(window.location.search);
    if (params.get('install') === '1' && !standaloneNow) {
      setInstallIntent(true);
    }

    const standaloneQuery = window.matchMedia?.('(display-mode: standalone)');
    const handleDisplayModeChange = () => {
      const updated = detectStandaloneMode();
      setIsStandalone(updated);
      if (updated) {
        setIsInstalled(true);
        setInstallIntent(false);
      }
    };

    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e as BeforeInstallPromptEvent);
    };

    const handleAppInstalled = () => {
      setIsInstalled(true);
      setInstallIntent(false);
      setDeferredPrompt(null);
    };

    standaloneQuery?.addEventListener?.('change', handleDisplayModeChange);
    window.addEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
    window.addEventListener('appinstalled', handleAppInstalled);

    return () => {
      standaloneQuery?.removeEventListener?.('change', handleDisplayModeChange);
      window.removeEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
      window.removeEventListener('appinstalled', handleAppInstalled);
    };
  }, []);

  const dismissInstallIntent = () => {
    setInstallIntent(false);
    try {
      const url = new URL(window.location.href);
      if (url.searchParams.has('install')) {
        url.searchParams.delete('install');
        // Keep ?app=1 and all other parameters intact
        window.history.replaceState({}, '', url.pathname + url.search + url.hash);
      }
    } catch {
      // Ignore history errors
    }
  };

  const install = async () => {
    if (!deferredPrompt) return false;
    await deferredPrompt.prompt();
    const { outcome } = await deferredPrompt.userChoice;
    if (outcome === 'accepted') {
      setIsInstalled(true);
      setInstallIntent(false);
      setDeferredPrompt(null);
      return true;
    }
    return false;
  };

  return {
    isInstallable: !!deferredPrompt,
    isInstalled,
    isStandalone,
    isIOS,
    isInIframe,
    installIntent,
    dismissInstallIntent,
    sharedAppUrl,
    standaloneInstallUrl,
    install,
  };
}

export function useOfflineStatus() {
  const [offlineReady, setOfflineReady] = useState(false);
  const [isOnline, setIsOnline] = useState(
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );
  const [updateAvailable, setUpdateAvailable] = useState(false);
  const [isChecking, setIsChecking] = useState(false);
  const [showConfirmModal, setShowConfirmModal] = useState(false);
  const [notice, setNotice] = useState<UpdateNotice>(null);

  const registrationRef = useRef<ServiceWorkerRegistration | null>(null);
  const observedRegsRef = useRef<WeakSet<ServiceWorkerRegistration>>(new WeakSet());
  const updateSWRef = useRef<((reloadPage?: boolean) => Promise<void>) | null>(null);
  const needRefreshRef = useRef(false);
  const userAgreedRef = useRef(false);
  const reloadedRef = useRef(false);
  const noticeTimerRef = useRef<number | null>(null);
  const pendingSnapshotRef = useRef<PendingServerSnapshot | null>(null);

  const showTransientNotice = useCallback((nextNotice: UpdateNotice) => {
    if (noticeTimerRef.current !== null) {
      window.clearTimeout(noticeTimerRef.current);
      noticeTimerRef.current = null;
    }
    setNotice(nextNotice);
    if (nextNotice) {
      noticeTimerRef.current = window.setTimeout(() => {
        setNotice(null);
        noticeTimerRef.current = null;
      }, 6000);
    }
  }, []);

  const dismissNotice = useCallback(() => {
    if (noticeTimerRef.current !== null) {
      window.clearTimeout(noticeTimerRef.current);
      noticeTimerRef.current = null;
    }
    setNotice(null);
  }, []);

  const triggerReloadOnce = useCallback(() => {
    if (reloadedRef.current) return;
    reloadedRef.current = true;
    window.location.reload();
  }, []);

  useEffect(() => {
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);

    let active = true;

    const observeRegistration = (reg: ServiceWorkerRegistration) => {
      registrationRef.current = reg;
      if (reg.active && active) {
        setOfflineReady(true);
      }
      if (reg.waiting && active) {
        needRefreshRef.current = true;
        setUpdateAvailable(true);
      }
      if (observedRegsRef.current.has(reg) || typeof reg.addEventListener !== 'function') {
        return;
      }
      observedRegsRef.current.add(reg);
      reg.addEventListener('updatefound', () => {
        const installing = reg.installing;
        if (!installing || typeof installing.addEventListener !== 'function') return;
        installing.addEventListener('statechange', () => {
          if (
            active &&
            installing.state === 'installed' &&
            navigator.serviceWorker?.controller
          ) {
            needRefreshRef.current = true;
            setUpdateAvailable(true);
          }
        });
      });
    };

    const handleControllerChange = () => {
      if (active && navigator.serviceWorker?.controller) {
        setOfflineReady(true);
      }
    };

    try {
      const updateSW = registerSW({
        immediate: true,
        onOfflineReady() {
          if (active) setOfflineReady(true);
        },
        onNeedRefresh() {
          if (active) {
            needRefreshRef.current = true;
            setUpdateAvailable(true);
          }
        },
        onNeedReload() {
          // Never auto-reload unless the user explicitly confirmed via Agree
          if (userAgreedRef.current) {
            triggerReloadOnce();
          }
        },
        onRegisteredSW(_swUrl, registration) {
          if (active && registration) {
            observeRegistration(registration);
          }
        },
      });
      updateSWRef.current = updateSW;

      if ('serviceWorker' in navigator) {
        navigator.serviceWorker.addEventListener?.('controllerchange', handleControllerChange);

        navigator.serviceWorker
          .getRegistration?.()
          .then((reg) => {
            if (active && reg) {
              observeRegistration(reg);
            }
          })
          .catch(() => {
            // Ignore in unsupported contexts
          });

        navigator.serviceWorker.ready
          .then((reg) => {
            if (active && reg) {
              observeRegistration(reg);
            }
          })
          .catch(() => {
            // Ignore in unsupported contexts
          });
      }
    } catch {
      // Ignore if SW registration is unavailable
    }

    return () => {
      active = false;
      if (noticeTimerRef.current !== null) {
        window.clearTimeout(noticeTimerRef.current);
      }
      if ('serviceWorker' in navigator) {
        navigator.serviceWorker.removeEventListener?.('controllerchange', handleControllerChange);
      }
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
    };
  }, [triggerReloadOnce]);

  const checkForUpdate = useCallback(async () => {
    dismissNotice();

    const onlineNow =
      isOnline && (typeof navigator !== 'undefined' ? navigator.onLine : true);
    if (!onlineNow) {
      showTransientNotice({
        type: 'offline',
        message: OFFLINE_UPDATE_MESSAGE,
      });
      return;
    }

    setIsChecking(true);
    try {
      let reg = registrationRef.current;
      if (
        !reg &&
        'serviceWorker' in navigator &&
        typeof navigator.serviceWorker.getRegistration === 'function'
      ) {
        reg = (await navigator.serviceWorker.getRegistration().catch(() => undefined)) ?? null;
        if (reg) {
          registrationRef.current = reg;
        }
      }

      if (reg && typeof reg.update === 'function') {
        try {
          await reg.update();
        } catch {
          if (typeof navigator !== 'undefined' && !navigator.onLine) {
            showTransientNotice({
              type: 'offline',
              message: OFFLINE_UPDATE_MESSAGE,
            });
            return;
          }
        }

        if (reg.installing) {
          await waitForInstallingWorker(reg.installing);
        }

        needRefreshRef.current = Boolean(reg.waiting);
      }

      // Fetch live index.html and asset list from 'self' (bypassing pinned cache)
      let serverUpdateDetected = false;
      pendingSnapshotRef.current = null;
      const scopeBase =
        reg?.scope ??
        new URL(import.meta.env.BASE_URL || '/', window.location.origin).href;
      const indexUrl = new URL('index.html', scopeBase).href;

      try {
        const liveResp = await fetch(indexUrl, {
          cache: 'no-store',
          headers: { [UPDATE_CHECK_HEADER]: '1' },
        });
        if (liveResp.ok) {
          const liveHtml = await liveResp.text();
          const liveAssetUrls = extractAppShellAssetsFromHtml(liveHtml, indexUrl);
          pendingSnapshotRef.current = { indexUrl, liveHtml, liveAssetUrls };

          if (typeof caches !== 'undefined' && (await caches.has(PINNED_CACHE_NAME))) {
            const pinnedCache = await caches.open(PINNED_CACHE_NAME);
            const pinnedIndexResp = await pinnedCache.match(indexUrl);
            const pinnedHtml = pinnedIndexResp ? await pinnedIndexResp.text() : null;
            const pinnedKeys = await pinnedCache.keys();
            const pinnedAssetUrls = pinnedKeys.map((req) => req.url);

            serverUpdateDetected = hasServerVersionChanged({
              pinnedHtml,
              liveHtml,
              pinnedAssetUrls,
              liveAssetUrls,
            });
          }
        }
      } catch {
        if (typeof navigator !== 'undefined' && !navigator.onLine) {
          showTransientNotice({
            type: 'offline',
            message: OFFLINE_UPDATE_MESSAGE,
          });
          return;
        }
      }

      const stillOnline = typeof navigator !== 'undefined' ? navigator.onLine : true;
      const outcome = resolveUpdateCheckOutcome({
        isOnline: stillOnline,
        registration: reg,
        needRefreshSignal: needRefreshRef.current,
        serverUpdateDetected,
      });

      if (outcome === 'offline') {
        showTransientNotice({
          type: 'offline',
          message: OFFLINE_UPDATE_MESSAGE,
        });
      } else if (outcome === 'update-ready') {
        setUpdateAvailable(true);
        setShowConfirmModal(true);
      } else {
        setUpdateAvailable(false);
        showTransientNotice({
          type: 'up-to-date',
          message: UP_TO_DATE_MESSAGE,
        });
      }
    } finally {
      setIsChecking(false);
    }
  }, [dismissNotice, isOnline, showTransientNotice]);

  const agreeUpdate = useCallback(async () => {
    userAgreedRef.current = true;
    setShowConfirmModal(false);

    let reg = registrationRef.current;
    if (
      !reg &&
      'serviceWorker' in navigator &&
      typeof navigator.serviceWorker.getRegistration === 'function'
    ) {
      reg = (await navigator.serviceWorker.getRegistration().catch(() => undefined)) ?? null;
    }

    // Download new app assets into pinned-app-cache ONLY after explicit Agree
    const targetWorker =
      reg?.waiting ??
      reg?.active ??
      ('serviceWorker' in navigator ? navigator.serviceWorker.controller : null);
    const extraUrls = pendingSnapshotRef.current?.liveAssetUrls ?? [];

    const swRefreshed = await requestSwRefreshPinnedCache(targetWorker, extraUrls);
    if (!swRefreshed && pendingSnapshotRef.current) {
      await updatePinnedCacheDirectly(pendingSnapshotRef.current);
    }

    if (
      'serviceWorker' in navigator &&
      typeof navigator.serviceWorker.addEventListener === 'function'
    ) {
      navigator.serviceWorker.addEventListener('controllerchange', triggerReloadOnce, {
        once: true,
      });
    }

    if (reg?.waiting) {
      const waitingWorker = reg.waiting;
      if (typeof waitingWorker.addEventListener === 'function') {
        waitingWorker.addEventListener('statechange', () => {
          if (waitingWorker.state === 'activated') {
            triggerReloadOnce();
          }
        });
      }
      waitingWorker.postMessage({ type: 'SKIP_WAITING' });
      return;
    }

    if (updateSWRef.current) {
      await updateSWRef.current(true);
    }

    triggerReloadOnce();
  }, [triggerReloadOnce]);

  const ignoreUpdate = useCallback(() => {
    userAgreedRef.current = false;
    setShowConfirmModal(false);
  }, []);

  const swUpdate: PWAUpdateState = useMemo(
    () => ({
      updateAvailable,
      isChecking,
      showConfirmModal,
      notice,
      checkForUpdate,
      agreeUpdate,
      ignoreUpdate,
      dismissNotice,
    }),
    [
      agreeUpdate,
      checkForUpdate,
      dismissNotice,
      ignoreUpdate,
      isChecking,
      notice,
      showConfirmModal,
      updateAvailable,
    ]
  );

  return { offlineReady, isOnline, swUpdate };
}
