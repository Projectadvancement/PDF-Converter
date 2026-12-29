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
  UPDATE_CHECK_FAILED_MESSAGE,
  UPDATE_CHECK_HEADER,
  UPDATE_FAILED_MESSAGE,
  UP_TO_DATE_MESSAGE,
  detectStandaloneMode,
  extractAppShellAssetsFromHtml,
  hasServerVersionChanged,
  resolveUpdateCheckOutcome,
} from '../utils/pwaUpdate';
import { t } from '../utils/i18n';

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
  | { type: 'failed'; message: string }
  | null;

export interface PWAUpdateState {
  updateAvailable: boolean;
  isChecking: boolean;
  isUpdating: boolean;
  showConfirmModal: boolean;
  notice: UpdateNotice;
  checkForUpdate: () => Promise<void>;
  agreeUpdate: () => Promise<void>;
  ignoreUpdate: () => void;
  dismissNotice: () => void;
}

/** Long enough for the whole app on a slow connection. */
const UPDATE_TIMEOUT_MS = 180_000;
/** Long enough for one small file on a slow connection. */
const CHECK_TIMEOUT_MS = 15_000;

/** A connection that hangs never answers at all, so stop waiting for it after a while. */
function giveUpAfter<T>(timeoutMs: number, work: Promise<T>): Promise<T> {
  return Promise.race([
    work,
    new Promise<never>((_, reject) => {
      window.setTimeout(() => reject(new Error('No answer')), timeoutMs);
    }),
  ]);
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
  timeoutMs = UPDATE_TIMEOUT_MS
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

/** Compares the installed app with the website. Null when the website cannot be reached. */
async function checkServerVersion(
  scope = new URL(import.meta.env.BASE_URL || '/', window.location.origin).href
): Promise<{ changed: boolean; liveAssetUrls: string[] } | null> {
  const indexUrl = new URL('index.html', scope).href;
  // Cancelled, not just ignored: a request left hanging would hold up a later update.
  const controller = new AbortController();
  const timer = window.setTimeout(() => controller.abort(), CHECK_TIMEOUT_MS);
  try {
    const liveResp = await fetch(indexUrl, {
      cache: 'no-store',
      headers: { [UPDATE_CHECK_HEADER]: '1' },
      signal: controller.signal,
    });
    if (!liveResp.ok) return null;
    const liveHtml = await liveResp.text();
    const liveAssetUrls = extractAppShellAssetsFromHtml(liveHtml, indexUrl);
    if (typeof caches === 'undefined' || !(await caches.has(PINNED_CACHE_NAME))) {
      return { changed: false, liveAssetUrls };
    }

    const pinnedCache = await caches.open(PINNED_CACHE_NAME);
    const pinnedIndexResp = await pinnedCache.match(indexUrl);
    const pinnedKeys = await pinnedCache.keys();
    // After an update in another window, the saved copy is new but this window still runs the old version.
    const runningScript = document.querySelector<HTMLScriptElement>('script[type="module"][src]')?.src;
    const isWindowOld = runningScript !== undefined && !liveAssetUrls.includes(runningScript);
    const changed = isWindowOld || hasServerVersionChanged({
      pinnedHtml: pinnedIndexResp ? await pinnedIndexResp.text() : null,
      liveHtml,
      pinnedAssetUrls: pinnedKeys.map((req) => req.url),
      liveAssetUrls,
    });
    return { changed, liveAssetUrls };
  } catch {
    return null;
  } finally {
    window.clearTimeout(timer);
  }
}

/** Puts the newest version in the installed app's saved copy. False when it could not be downloaded completely. */
async function saveNewestVersion(
  reg: ServiceWorkerRegistration | null | undefined,
  extraUrls: string[]
): Promise<boolean> {
  // The new version may still be downloading, or may have failed to: this starts it again.
  try {
    if (reg) await giveUpAfter(CHECK_TIMEOUT_MS * 2, reg.update());
    const installing = reg?.installing;
    await waitForInstallingWorker(installing, UPDATE_TIMEOUT_MS);
    if (installing?.state === 'installing' || installing?.state === 'redundant') return false;
  } catch {
    return false;
  }

  const targetWorker =
    reg?.waiting ??
    reg?.active ??
    ('serviceWorker' in navigator ? navigator.serviceWorker.controller : null);
  return requestSwRefreshPinnedCache(targetWorker, extraUrls);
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

  const sharedAppUrl = useMemo(() => resolveSharedAppUrl(origin, baseUrl), [origin, baseUrl]);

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
      // The saved copy is from the first visit to the website, which can be many versions ago.
      void navigator.serviceWorker?.ready.then(async (reg) => {
        // Left waiting, it would show the red dot although the app is already up to date.
        if (await saveNewestVersion(reg, [])) reg.waiting?.postMessage({ type: 'SKIP_WAITING' });
      });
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
  const [isUpdating, setIsUpdating] = useState(false);
  const [showConfirmModal, setShowConfirmModal] = useState(false);
  const [notice, setNotice] = useState<UpdateNotice>(null);

  const registrationRef = useRef<ServiceWorkerRegistration | null>(null);
  const observedRegsRef = useRef<WeakSet<ServiceWorkerRegistration>>(new WeakSet());
  const updateSWRef = useRef<((reloadPage?: boolean) => Promise<void>) | null>(null);
  const needRefreshRef = useRef(false);
  const userAgreedRef = useRef(false);
  const reloadedRef = useRef(false);
  const noticeTimerRef = useRef<number | null>(null);
  const liveAssetUrlsRef = useRef<string[]>([]);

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

    // A new version found earlier is no longer "waiting" once the app was closed, so look again.
    if (detectStandaloneMode()) {
      void checkServerVersion().then((live) => {
        if (active && live?.changed) setUpdateAvailable(true);
      });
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
        message: t(OFFLINE_UPDATE_MESSAGE),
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

      const live = await checkServerVersion(reg?.scope);
      liveAssetUrlsRef.current = live?.liveAssetUrls ?? [];

      if (reg && live) {
        const download = giveUpAfter(CHECK_TIMEOUT_MS, reg.update()).catch(() => undefined);
        // The page is the same, but an icon or the offline helper may still be new.
        if (!live.changed) {
          await download;
          await waitForInstallingWorker(reg.installing);
        }
      }
      needRefreshRef.current = Boolean(reg?.waiting);

      const outcome = resolveUpdateCheckOutcome({
        isOnline: typeof navigator !== 'undefined' ? navigator.onLine : true,
        registration: reg,
        needRefreshSignal: needRefreshRef.current,
        serverUpdateDetected: live && live.changed,
      });

      if (outcome === 'offline') {
        showTransientNotice({
          type: 'offline',
          message: t(OFFLINE_UPDATE_MESSAGE),
        });
      } else if (outcome === 'update-ready') {
        setUpdateAvailable(true);
        setShowConfirmModal(true);
      } else if (outcome === 'check-failed') {
        showTransientNotice({ type: 'failed', message: t(UPDATE_CHECK_FAILED_MESSAGE) });
      } else {
        setUpdateAvailable(false);
        showTransientNotice({
          type: 'up-to-date',
          message: t(UP_TO_DATE_MESSAGE),
        });
      }
    } finally {
      setIsChecking(false);
    }
  }, [dismissNotice, isOnline, showTransientNotice]);

  const agreeUpdate = useCallback(async () => {
    userAgreedRef.current = true;
    setIsUpdating(true);

    let reg = registrationRef.current;
    if (
      !reg &&
      'serviceWorker' in navigator &&
      typeof navigator.serviceWorker.getRegistration === 'function'
    ) {
      reg = (await navigator.serviceWorker.getRegistration().catch(() => undefined)) ?? null;
    }

    // Download new app assets into pinned-app-cache ONLY after explicit Agree
    if (!(await saveNewestVersion(reg, liveAssetUrlsRef.current))) {
      userAgreedRef.current = false;
      setIsUpdating(false);
      setShowConfirmModal(false);
      showTransientNotice({ type: 'failed', message: t(UPDATE_FAILED_MESSAGE) });
      return;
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
  }, [showTransientNotice, triggerReloadOnce]);

  const ignoreUpdate = useCallback(() => {
    userAgreedRef.current = false;
    setShowConfirmModal(false);
  }, []);

  const swUpdate: PWAUpdateState = useMemo(
    () => ({
      updateAvailable,
      isChecking,
      isUpdating,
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
      isUpdating,
      notice,
      showConfirmModal,
      updateAvailable,
    ]
  );

  return { offlineReady, isOnline, swUpdate };
}
