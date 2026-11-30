import { useEffect, useMemo, useState } from 'react';
import { registerSW } from 'virtual:pwa-register';
import {
  buildStandaloneInstallUrl,
  isEmbeddedInIframe,
  resolveSharedAppUrl,
} from '../utils/appUrls';

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed'; platform: string }>;
}

export interface PWAInstallState {
  isInstallable: boolean;
  isInstalled: boolean;
  isIOS: boolean;
  isInIframe: boolean;
  installIntent: boolean;
  dismissInstallIntent: () => void;
  sharedAppUrl: string;
  standaloneInstallUrl: string;
  install: () => Promise<boolean>;
}

export function usePWAInstall(): PWAInstallState {
  const [deferredPrompt, setDeferredPrompt] = useState<BeforeInstallPromptEvent | null>(null);
  const [isInstalled, setIsInstalled] = useState(false);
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
    const isStandalone =
      window.matchMedia('(display-mode: standalone)').matches ||
      (window.navigator as unknown as { standalone?: boolean }).standalone === true;
    setIsInstalled(isStandalone);

    const userAgent = window.navigator.userAgent.toLowerCase();
    setIsIOS(/iphone|ipad|ipod/.test(userAgent));
    setIsInIframe(isEmbeddedInIframe());

    const params = new URLSearchParams(window.location.search);
    if (params.get('install') === '1' && !isStandalone) {
      setInstallIntent(true);
    }

    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e as BeforeInstallPromptEvent);
    };

    const handleAppInstalled = () => {
      setIsInstalled(true);
      setInstallIntent(false);
      setDeferredPrompt(null);
    };

    window.addEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
    window.addEventListener('appinstalled', handleAppInstalled);

    return () => {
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

  useEffect(() => {
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);

    let active = true;
    try {
      registerSW({
        immediate: true,
        onOfflineReady() {
          if (active) setOfflineReady(true);
        },
        onRegisteredSW(_swUrl, registration) {
          if (active && registration?.active) {
            setOfflineReady(true);
          }
        },
      });

      if ('serviceWorker' in navigator) {
        navigator.serviceWorker.ready
          .then((reg) => {
            if (active && reg.active) {
              setOfflineReady(true);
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
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
    };
  }, []);

  return { offlineReady, isOnline };
}
