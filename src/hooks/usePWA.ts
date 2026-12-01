import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { registerSW } from 'virtual:pwa-register';
import {
  buildStandaloneInstallUrl,
  isEmbeddedInIframe,
  resolveSharedAppUrl,
} from '../utils/appUrls';
import {
  OFFLINE_UPDATE_MESSAGE,
  UP_TO_DATE_MESSAGE,
  detectStandaloneMode,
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

function waitForInstallingWorker(
  worker: ServiceWorker | null | undefined,
  timeoutMs = 5000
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

        // Sync with live registration state after update check completes
        needRefreshRef.current = Boolean(reg.waiting);
      }

      const stillOnline = typeof navigator !== 'undefined' ? navigator.onLine : true;
      const outcome = resolveUpdateCheckOutcome({
        isOnline: stillOnline,
        registration: reg,
        needRefreshSignal: needRefreshRef.current,
      });

      if (outcome === 'offline') {
        showTransientNotice({
          type: 'offline',
          message: OFFLINE_UPDATE_MESSAGE,
        });
      } else if (outcome === 'update-ready') {
        needRefreshRef.current = true;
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

    if (
      'serviceWorker' in navigator &&
      typeof navigator.serviceWorker.addEventListener === 'function'
    ) {
      navigator.serviceWorker.addEventListener('controllerchange', triggerReloadOnce, {
        once: true,
      });
    }

    let reg = registrationRef.current;
    if (
      !reg &&
      'serviceWorker' in navigator &&
      typeof navigator.serviceWorker.getRegistration === 'function'
    ) {
      reg = (await navigator.serviceWorker.getRegistration().catch(() => undefined)) ?? null;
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
