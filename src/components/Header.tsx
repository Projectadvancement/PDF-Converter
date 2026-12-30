import React, { useEffect, useState } from 'react';
import {
  Check,
  Copy,
  Download,
  ExternalLink,
  MonitorDown,
  Moon,
  RefreshCw,
  Share2,
  ShieldCheck,
  Sun,
  WifiOff,
  X,
} from 'lucide-react';
import type { PWAInstallState, PWAUpdateState } from '../hooks/usePWA';
import { RichText } from './RichText';
import { t } from '../utils/i18n';

export type ActiveTool = 'home' | 'merge' | 'split' | 'compress' | 'convert' | 'protect';

interface HeaderProps {
  activeTool: ActiveTool;
  onNavigate: (tool: ActiveTool) => void;
  darkMode: boolean;
  onToggleDarkMode: () => void;
  offlineReady: boolean;
  isOnline: boolean;
  pwa: PWAInstallState;
  swUpdate: PWAUpdateState;
}

const NAV_ITEMS: Array<{ id: ActiveTool; label: string }> = [
  { id: 'home', label: t('All Tools') },
  { id: 'merge', label: t('Merge') },
  { id: 'split', label: t('Split') },
  { id: 'compress', label: t('Compress') },
  { id: 'convert', label: t('Convert') },
  { id: 'protect', label: t('Protect') },
];

export const Header: React.FC<HeaderProps> = ({
  activeTool,
  onNavigate,
  darkMode,
  onToggleDarkMode,
  offlineReady,
  isOnline,
  pwa,
  swUpdate,
}) => {
  const {
    isInstallable,
    isInstalled,
    isStandalone,
    isIOS,
    isInIframe,
    sharedAppUrl,
    standaloneInstallUrl,
    install,
  } = pwa;

  const [copied, setCopied] = useState(false);
  const [showInstallHelp, setShowInstallHelp] = useState(false);
  const [showShareModal, setShowShareModal] = useState(false);

  // In narrow laptop windows the tab's extra Install button leaves no room for these words.
  const tightLabel = isStandalone ? '' : 'lg:max-[1119px]:sr-only';

  const { showConfirmModal, isUpdating, ignoreUpdate } = swUpdate;
  const isDialogOpen = showInstallHelp || showShareModal || (showConfirmModal && !isUpdating);
  useEffect(() => {
    if (!isDialogOpen) return;
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key !== 'Escape') return;
      setShowInstallHelp(false);
      setShowShareModal(false);
      ignoreUpdate();
    };
    window.addEventListener('keydown', closeOnEscape);
    return () => window.removeEventListener('keydown', closeOnEscape);
  }, [isDialogOpen, ignoreUpdate]);

  const copyLink = async (url: string) => {
    try {
      await navigator.clipboard.writeText(url);
      setCopied(true);
      setTimeout(() => setCopied(false), 2400);
    } catch {
      // Clipboard API may be blocked in some contexts; the input stays selectable in modal
    }
  };

  const handleInstallClick = async () => {
    if (isInstallable && !isInIframe) {
      await install();
      return;
    }
    setShowInstallHelp(true);
  };

  const handleShareClick = async () => {
    await copyLink(sharedAppUrl);
    setShowShareModal(true);
  };

  const handleNativeShare = async () => {
    if (!navigator.share) return;
    try {
      await navigator.share({
        title: t('PDF Converter — 100% Offline Document Tool'),
        text: t('Convert, merge, split, and compress PDFs independently and locally in your browser.'),
        url: sharedAppUrl,
      });
    } catch {
      // User dismissed native share sheet
    }
  };

  return (
    <>
      <header className="sticky top-0 z-40 border-b border-slate-200 bg-white/95 backdrop-blur-sm dark:border-slate-800 dark:bg-[#0F1520]/95">
        {/* Browser tabs use the full width, with equal side zones to keep the menu centred. The installed app stays compact. */}
        <div className={`mx-auto flex h-16 items-center justify-between gap-2 px-4 sm:gap-4 sm:px-6 xl:gap-8 ${isStandalone ? 'max-w-6xl' : ''}`}>
          {/* Zone 1: Brand + Live Offline Readiness */}
          <div className={`flex items-center gap-3 shrink-0 ${isStandalone ? '' : 'lg:flex-1'}`}>
            <button
              type="button"
              onClick={() => onNavigate('home')}
              className="flex items-center gap-2.5 text-left whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-rose-500 rounded-lg py-1"
            >
              <svg
                className="h-8 w-8 shrink-0"
                viewBox="0 0 512 512"
                aria-hidden="true"
              >
                <rect width="512" height="512" rx="112" fill="#E11D48" />
                <path
                  d="M164 116h128l84 84v196a24 24 0 0 1-24 24H164a24 24 0 0 1-24-24V140a24 24 0 0 1 24-24z"
                  fill="#FFFFFF"
                />
                <path d="M292 116v60a24 24 0 0 0 24 24h60z" fill="#FDA4AF" />
                <rect x="184" y="242" width="144" height="22" rx="11" fill="#E11D48" />
                <rect x="184" y="286" width="112" height="22" rx="11" fill="#94A3B8" />
                <rect x="184" y="330" width="84" height="22" rx="11" fill="#CBD5E1" />
              </svg>
              <span className="max-[379px]:sr-only text-base font-bold tracking-tight sm:text-lg text-slate-900 dark:text-white">
                PDF Converter
              </span>
            </button>

            <span
              data-testid="offline-badge"
              className={`hidden sm:inline-flex items-center gap-1.5 rounded-md px-2 py-1 text-xs font-medium whitespace-nowrap shrink-0 ${
                !isOnline
                  ? 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                  : offlineReady
                    ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                    : 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300'
              }`}
              title={
                offlineReady
                  ? t('All app assets and PDF workers are cached for offline use')
                  : t('Caching app assets for offline use')
              }
            >
              {!isOnline ? (
                <>
                  <WifiOff className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Offline Active')}
                </>
              ) : offlineReady ? (
                <>
                  <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Offline Ready')}
                </>
              ) : (
                t('Caching...')
              )}
            </span>
          </div>

          {/* Zone 2: Primary Tool Navigation */}
          <nav
            aria-label={t('Primary tools')}
            className="hidden lg:flex items-center gap-4 xl:gap-6 text-sm font-medium"
          >
            {NAV_ITEMS.map((item) => {
              const active = activeTool === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => onNavigate(item.id)}
                  className={`relative py-1 whitespace-nowrap shrink-0 transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-rose-500 rounded ${
                    active
                      ? 'text-rose-600 dark:text-rose-400 font-semibold'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-300 dark:hover:text-white'
                  }`}
                >
                  {item.label}
                  {active && (
                    <span className="absolute inset-x-0 -bottom-[19px] h-0.5 bg-rose-600 dark:bg-rose-400" />
                  )}
                </button>
              );
            })}
          </nav>

          {/* Zone 3: Share, Theme, Install App */}
          <div className={`flex items-center gap-2 shrink-0 ${isStandalone ? '' : 'lg:flex-1 lg:justify-end'}`}>
            <button
              type="button"
              onClick={handleShareClick}
              aria-label={t('Share App HTTPS link')}
              className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
            >
              {copied ? (
                <>
                  <Check
                    className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400"
                    aria-hidden="true"
                  />
                  <span className={`sr-only sm:not-sr-only ${tightLabel}`}>{t('Copied Link')}</span>
                </>
              ) : (
                <>
                  <Share2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span className={`hidden sm:inline ${tightLabel}`}>{t('Share App')}</span>
                </>
              )}
            </button>

            <button
              type="button"
              onClick={onToggleDarkMode}
              aria-label={darkMode ? t('Switch to light mode') : t('Switch to dark mode')}
              className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors shrink-0"
            >
              {darkMode ? (
                <Sun className="h-4 w-4" aria-hidden="true" />
              ) : (
                <Moon className="h-4 w-4" aria-hidden="true" />
              )}
            </button>

            <button
              type="button"
              data-testid="pwa-update-button"
              onClick={() => void swUpdate.checkForUpdate()}
              disabled={swUpdate.isChecking}
              aria-label={
                swUpdate.updateAvailable
                  ? t('Update app (new update available)')
                  : t('Check for app updates')
              }
              className="relative inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 sm:px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-60 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
            >
              <RefreshCw
                className={`h-3.5 w-3.5 ${swUpdate.isChecking ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span className={`hidden sm:inline ${tightLabel}`}>{t('Update')}</span>
              {swUpdate.updateAvailable && (
                <span
                  data-testid="update-indicator-dot"
                  aria-hidden="true"
                  className="h-2 w-2 rounded-full bg-rose-600 ring-2 ring-white dark:bg-rose-400 dark:ring-slate-800"
                />
              )}
            </button>

            {!isStandalone && (!isInstalled ? (
              <button
                type="button"
                onClick={handleInstallClick}
                aria-label={t('Install App')}
                className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-rose-600 px-3.5 text-xs font-semibold text-white hover:bg-rose-700 transition-colors whitespace-nowrap shrink-0 shadow-xs"
              >
                <Download className="h-3.5 w-3.5" aria-hidden="true" />
                <span className="hidden sm:inline">{t('Install App')}</span>
              </button>
            ) : (
              <span className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3 text-xs font-semibold text-emerald-700 dark:border-emerald-900 dark:bg-emerald-950/60 dark:text-emerald-300 whitespace-nowrap shrink-0">
                <Check className="h-3.5 w-3.5" aria-hidden="true" />
                <span className="sr-only sm:not-sr-only">{t('Installed')}</span>
              </span>
            ))}
          </div>
        </div>

        {/* Compact mobile tool navigation */}
        <nav
          aria-label={t('Mobile tools')}
          className="flex lg:hidden items-center gap-1 overflow-x-auto border-t border-slate-100 px-3 py-1.5 dark:border-slate-800/80"
        >
          {NAV_ITEMS.map((item) => {
            const active = activeTool === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => onNavigate(item.id)}
                className={`rounded-md px-2.5 py-1 text-xs font-medium whitespace-nowrap shrink-0 transition-colors ${
                  active
                    ? 'bg-rose-50 text-rose-700 dark:bg-rose-950/60 dark:text-rose-300'
                    : 'text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800'
                }`}
              >
                {item.label}
              </button>
            );
          })}
        </nav>
      </header>

      {/* Update Status Toast */}
      {swUpdate.notice && (
        <div
          role="status"
          aria-live="polite"
          data-testid="update-status-notice"
          className={`fixed right-4 top-20 z-50 flex max-w-sm items-center gap-2.5 rounded-xl border px-3.5 py-2.5 text-xs font-medium shadow-lg ${
            swUpdate.notice.type !== 'up-to-date'
              ? 'border-amber-200 bg-amber-50 text-amber-900 dark:border-amber-900/70 dark:bg-amber-950 dark:text-amber-200'
              : 'border-emerald-200 bg-emerald-50 text-emerald-900 dark:border-emerald-900/70 dark:bg-emerald-950 dark:text-emerald-200'
          }`}
        >
          {swUpdate.notice.type !== 'up-to-date' ? (
            <WifiOff className="h-4 w-4 shrink-0" aria-hidden="true" />
          ) : (
            <Check className="h-4 w-4 shrink-0" aria-hidden="true" />
          )}
          <span className="flex-1">{swUpdate.notice.message}</span>
          <button
            type="button"
            onClick={swUpdate.dismissNotice}
            aria-label={t('Dismiss update status')}
            className="rounded p-1 opacity-70 hover:opacity-100"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Update Confirmation Modal */}
      {swUpdate.showConfirmModal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 p-4 backdrop-blur-xs"
          role="dialog"
          aria-modal="true"
          aria-labelledby="update-dialog-title"
          data-testid="update-confirm-dialog"
        >
          <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900">
            <div className="flex items-start justify-between gap-4">
              <div className="flex items-center gap-3">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400">
                  <RefreshCw className="h-5 w-5" aria-hidden="true" />
                </div>
                <div>
                  <h2
                    id="update-dialog-title"
                    className="text-base font-bold text-slate-900 dark:text-white"
                  >
                    {t('App Update Available')}
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    {t('A newer version of PDF Converter is ready')}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={swUpdate.ignoreUpdate}
                disabled={isUpdating}
                aria-label={t('Close update dialog')}
                className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-600 disabled:opacity-40 dark:hover:bg-slate-800 dark:hover:text-slate-200"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {isUpdating ? (
              <p role="status" className="mt-4 text-sm text-slate-600 dark:text-slate-300">
                {t('Downloading the new version. On a slow connection this can take a few minutes. The app reloads by itself when it is done.')}
              </p>
            ) : (
              <p className="mt-4 text-sm text-slate-600 dark:text-slate-300">
                <RichText text={t('Do you want to update to the new version now? Choosing **Agree** will apply the update and reload the app. Choosing **Ignore** keeps you on your current version.')} />
              </p>
            )}

            {!isUpdating && activeTool !== 'home' && (
              <p
                data-testid="update-open-files-warning"
                className="mt-3 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-sm text-amber-900 dark:border-amber-900/70 dark:bg-amber-950 dark:text-amber-200"
              >
                <RichText text={t('**Files open in this window will be closed.** Download anything you still need before you press Agree.')} />
              </p>
            )}

            <div className="mt-6 flex items-center justify-end gap-2.5">
              <button
                type="button"
                onClick={swUpdate.ignoreUpdate}
                disabled={isUpdating}
                className="rounded-lg border border-slate-200 bg-white px-4 py-2 text-sm font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
              >
                {t('Ignore')}
              </button>
              <button
                type="button"
                onClick={() => void swUpdate.agreeUpdate()}
                disabled={isUpdating}
                className="rounded-lg bg-rose-600 px-4 py-2 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-60 transition-colors shadow-xs"
              >
                {isUpdating ? t('Updating...') : t('Agree')}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Install App Modal: Standalone Tab Launch (inside iframe) or Browser Install Guide */}
      {showInstallHelp && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 p-4 backdrop-blur-xs"
          role="dialog"
          aria-modal="true"
          aria-labelledby="install-dialog-title"
        >
          <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900">
            <div className="flex items-start justify-between gap-4">
              <div className="flex items-center gap-3">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400">
                  <MonitorDown className="h-5 w-5" aria-hidden="true" />
                </div>
                <div>
                  <h2
                    id="install-dialog-title"
                    className="text-base font-bold text-slate-900 dark:text-white"
                  >
                    {t('Install PDF Converter on Your Laptop')}
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    {isInIframe
                      ? t('Open in a standalone HTTPS tab to trigger desktop install')
                      : t('Save as an independent offline desktop or mobile app')}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowInstallHelp(false)}
                aria-label={t('Close install dialog')}
                className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-slate-800 dark:hover:text-slate-200"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {isInIframe ? (
              <div className="mt-4 space-y-4 text-sm text-slate-600 dark:text-slate-300">
                <p>
                  <RichText text={t('Browsers block the native **Install App** dialog inside an embedded preview frame. Open PDF Converter in its own standalone browser tab to install it directly on your laptop:')} />
                </p>

                <a
                  href={standaloneInstallUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  onClick={() => setShowInstallHelp(false)}
                  className="flex w-full items-center justify-center gap-2 rounded-lg bg-rose-600 px-4 py-3 text-sm font-semibold text-white hover:bg-rose-700 transition-colors shadow-xs"
                >
                  <ExternalLink className="h-4 w-4" aria-hidden="true" />
                  {t('Open Standalone Tab to Install')}
                </a>

                <div className="border-t border-slate-100 pt-3 dark:border-slate-800">
                  <label
                    htmlFor="install-share-url"
                    className="block text-xs font-semibold text-slate-500 dark:text-slate-400"
                  >
                    {t('Public HTTPS Link (Share or Open in Chrome / Edge)')}
                  </label>
                  <div className="mt-1.5 flex items-center gap-2">
                    <input
                      id="install-share-url"
                      type="text"
                      readOnly
                      value={sharedAppUrl}
                      onFocus={(e) => e.target.select()}
                      className="h-9 min-w-0 flex-1 rounded-lg border border-slate-300 bg-slate-50 px-2.5 font-mono text-xs text-slate-800 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200"
                    />
                    <button
                      type="button"
                      onClick={() => copyLink(sharedAppUrl)}
                      className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 shrink-0"
                    >
                      {copied ? (
                        <>
                          <Check className="h-3.5 w-3.5 text-emerald-600" aria-hidden="true" />
                          {t('Copied')}
                        </>
                      ) : (
                        <>
                          <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                          {t('Copy')}
                        </>
                      )}
                    </button>
                  </div>
                </div>
              </div>
            ) : (
              <div className="mt-4 space-y-3 text-sm text-slate-600 dark:text-slate-300">
                {isIOS ? (
                  <ol className="list-decimal space-y-2 pl-5">
                    <li>
                      <RichText text={t('Tap the **Share** button in the Safari toolbar.')} />
                    </li>
                    <li>
                      <RichText text={t('Scroll down and select **Add to Home Screen**.')} />
                    </li>
                    <li>
                      {t('Open PDF Converter from your Home Screen anytime, even offline.')}
                    </li>
                  </ol>
                ) : (
                  <ol className="list-decimal space-y-2 pl-5">
                    <li>
                      <RichText text={t("Click the **Install icon** (monitor with a down arrow) on the right side of your browser's address bar.")} />
                    </li>
                    <li>
                      <RichText text={t('Or open the browser menu and select **Save and share → Install PDF Converter** (or **Add to Apps**).')} />
                    </li>
                    <li>
                      {t('Once installed, PDF Converter opens in its own app window and runs 100% locally without Wi-Fi.')}
                    </li>
                  </ol>
                )}
              </div>
            )}

            <div className="mt-6 flex justify-end">
              <button
                type="button"
                onClick={() => setShowInstallHelp(false)}
                className="rounded-lg bg-slate-900 px-4 py-2 text-sm font-semibold text-white hover:bg-slate-800 dark:bg-white dark:text-slate-900 dark:hover:bg-slate-200"
              >
                {t('Close')}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Share App Public HTTPS Link Modal */}
      {showShareModal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 p-4 backdrop-blur-xs"
          role="dialog"
          aria-modal="true"
          aria-labelledby="share-dialog-title"
        >
          <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900">
            <div className="flex items-start justify-between gap-4">
              <div className="flex items-center gap-3">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-emerald-50 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400">
                  <Share2 className="h-5 w-5" aria-hidden="true" />
                </div>
                <div>
                  <h2
                    id="share-dialog-title"
                    className="text-base font-bold text-slate-900 dark:text-white"
                  >
                    {t('Share PDF Converter')}
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    {t('Anyone with this HTTPS link can open and install the app offline')}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowShareModal(false)}
                aria-label={t('Close share dialog')}
                className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-slate-800 dark:hover:text-slate-200"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-4">
              <label
                htmlFor="public-share-url"
                className="block text-xs font-semibold text-slate-600 dark:text-slate-300"
              >
                {t('Public Shared HTTPS URL')}
              </label>
              <div className="mt-1.5 flex items-center gap-2">
                <input
                  id="public-share-url"
                  type="text"
                  readOnly
                  value={sharedAppUrl}
                  onFocus={(e) => e.target.select()}
                  className="h-10 min-w-0 flex-1 rounded-lg border border-slate-300 bg-slate-50 px-3 font-mono text-xs text-slate-800 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200"
                />
                <button
                  type="button"
                  onClick={() => copyLink(sharedAppUrl)}
                  className="inline-flex h-10 items-center gap-1.5 rounded-lg bg-rose-600 px-3.5 text-xs font-semibold text-white hover:bg-rose-700 transition-colors shrink-0"
                >
                  {copied ? (
                    <>
                      <Check className="h-3.5 w-3.5" aria-hidden="true" />
                      {t('Copied')}
                    </>
                  ) : (
                    <>
                      <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                      {t('Copy Link')}
                    </>
                  )}
                </button>
              </div>
            </div>

            <div className="mt-5 flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-4 dark:border-slate-800">
              <a
                href={sharedAppUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-rose-600 hover:text-rose-700 dark:text-rose-400"
              >
                <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                {t('Open Shared App URL')}
              </a>

              <div className="flex items-center gap-2">
                {typeof navigator !== 'undefined' && 'share' in navigator && (
                  <button
                    type="button"
                    onClick={handleNativeShare}
                    className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                  >
                    {t('System Share')}
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setShowShareModal(false)}
                  className="rounded-lg bg-slate-900 px-4 py-2 text-xs font-semibold text-white hover:bg-slate-800 dark:bg-white dark:text-slate-900 dark:hover:bg-slate-200"
                >
                  {t('Done')}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </>
  );
};
