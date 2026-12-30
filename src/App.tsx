import { useEffect, useMemo, useState } from 'react';
import { Download, X } from 'lucide-react';
import { CompressTool } from './components/CompressTool';
import { ContinueContext, OpenedFiles } from './components/ContinueWith';
import { ConverterTool } from './components/ConverterTool';
import { type ActiveTool, Header } from './components/Header';
import { type ConvertPreset, HomeGrid, type ToolStart } from './components/HomeGrid';
import { MergeTool } from './components/MergeTool';
import { ProtectTool } from './components/ProtectTool';
import { SplitTool } from './components/SplitTool';
import { useOfflineStatus, usePWAInstall } from './hooks/usePWA';
import { RichText } from './components/RichText';
import { UpdateNotice } from './components/UpdateNotice';
import { t } from './utils/i18n';
import { type NoticePlace, isUpdateNoticeOff, setUpdateNoticeOff } from './utils/updateNotice';

declare global {
  interface Window {
    /** Only in Chrome and Edge. */
    launchQueue?: { setConsumer: (use: (launch: { files: readonly FileSystemFileHandle[] }) => void) => void };
  }
}

// Browsers can block storage (strict privacy settings, embedded pages). The app must still open.
function readSavedTheme(): string | null {
  try {
    return window.localStorage.getItem('pdfconverter-theme');
  } catch {
    return null;
  }
}

function saveTheme(theme: 'dark' | 'light') {
  try {
    window.localStorage.setItem('pdfconverter-theme', theme);
  } catch {
    // The choice just lasts until the page closes.
  }
}

export default function App() {
  const [activeTool, setActiveTool] = useState<ActiveTool>('home');
  const [convertPreset, setConvertPreset] = useState<ConvertPreset>({ from: 'pdf', to: 'png' });
  const [toolStart, setToolStart] = useState<ToolStart>();
  // Files that one tool passes on to the next. The id gives the next tool a fresh start, even if it is the same one.
  const [passedOn, setPassedOn] = useState<{ id: number; files: File[] } | null>(null);

  // PDFs opened with the installed app from the computer's own file list. Chrome gives each such launch its own window.
  const [openedFiles, setOpenedFiles] = useState<File[]>([]);
  useEffect(() => {
    window.launchQueue?.setConsumer(async ({ files }) => {
      if (files.length === 0) return;
      try {
        setOpenedFiles(await Promise.all(files.map((handle) => handle.getFile())));
      } catch {
        // Moved or deleted meanwhile, or not allowed: the app simply opens without it.
      }
    });
  }, []);

  const [darkMode, setDarkMode] = useState<boolean>(() => {
    if (typeof window === 'undefined') return false;
    const saved = readSavedTheme();
    if (saved === 'dark') return true;
    if (saved === 'light') return false;
    return window.matchMedia('(prefers-color-scheme: dark)').matches;
  });

  const [updateNoticeClosedIn, setUpdateNoticeClosedIn] = useState<NoticePlace | null>(null);
  const { offlineReady, isOnline, swUpdate } = useOfflineStatus();
  const pwa = usePWAInstall();
  // Installing can turn the open tab into the app window, which then shows its own notice.
  const noticePlace: NoticePlace = pwa.isStandalone ? 'app' : 'website';
  const showUpdateNotice = updateNoticeClosedIn !== noticePlace && !isUpdateNoticeOff(noticePlace);

  useEffect(() => {
    const root = document.documentElement;
    if (darkMode) {
      root.classList.add('dark');
      saveTheme('dark');
    } else {
      root.classList.remove('dark');
      saveTheme('light');
    }
  }, [darkMode]);

  // Without this, a file dropped beside the drop box makes the browser open it in place of the app,
  // and everything loaded so far is lost.
  useEffect(() => {
    const ignoreStrayFile = (event: DragEvent) => {
      if (event.defaultPrevented || !event.dataTransfer?.types.includes('Files')) return;
      event.preventDefault();
      event.dataTransfer.dropEffect = 'none';
    };
    window.addEventListener('dragover', ignoreStrayFile);
    window.addEventListener('drop', ignoreStrayFile);
    return () => {
      window.removeEventListener('dragover', ignoreStrayFile);
      window.removeEventListener('drop', ignoreStrayFile);
    };
  }, []);

  const handleSelectTool = (tool: ActiveTool, preset?: ConvertPreset, start?: ToolStart) => {
    if (preset) {
      setConvertPreset(preset);
    }
    if (tool !== activeTool) setPassedOn(null);
    setToolStart(start);
    setActiveTool(tool);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const continueContext = useMemo(
    () => ({
      activeTool,
      continueWith: (tool: ActiveTool, files: File[]) => {
        setPassedOn((prev) => ({ id: (prev?.id ?? 0) + 1, files }));
        setToolStart(undefined);
        setActiveTool(tool);
        window.scrollTo({ top: 0, behavior: 'smooth' });
      },
    }),
    [activeTool]
  );
  const toolProps = { initialFiles: passedOn?.files, onBack: () => handleSelectTool('home') };

  return (
    <>
    {showUpdateNotice && (
      <UpdateNotice
        onAgree={(neverShowAgain) => {
          if (neverShowAgain) setUpdateNoticeOff(noticePlace, true);
          setUpdateNoticeClosedIn(noticePlace);
        }}
      />
    )}
    <div
      inert={showUpdateNotice}
      className="flex min-h-screen flex-col bg-slate-50 text-slate-900 dark:bg-[#0B0F17] dark:text-slate-100"
    >
      <Header
        activeTool={activeTool}
        onNavigate={(tool) => handleSelectTool(tool)}
        darkMode={darkMode}
        onToggleDarkMode={() => setDarkMode((prev) => !prev)}
        offlineReady={offlineReady}
        isOnline={isOnline}
        pwa={pwa}
        swUpdate={swUpdate}
      />

      {/* Focused 1-click native install banner when opened in a standalone tab via ?install=1 */}
      {pwa.installIntent && !pwa.isInstalled && !pwa.isInIframe && (
        <div
          data-testid="standalone-install-banner"
          className="border-b border-rose-200 bg-rose-50 px-4 py-3 dark:border-rose-900/60 dark:bg-rose-950/30"
        >
          <div className="mx-auto flex max-w-6xl flex-wrap items-center justify-between gap-3">
            <div className="text-sm text-rose-950 dark:text-rose-100">
              {pwa.isInstallable ? (
                <span>
                  <RichText text={t('**Ready to install on your laptop:** Click the button to add PDF Converter as an independent offline desktop app.')} />
                </span>
              ) : (
                <span>
                  <RichText text={t("**Standalone tab opened:** Use the **Install icon** in your browser's address bar (or menu → **Save and share → Install PDF Converter**).")} />
                </span>
              )}
            </div>

            <div className="flex items-center gap-2 shrink-0">
              {pwa.isInstallable && (
                <button
                  type="button"
                  onClick={() => void pwa.install()}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-rose-600 px-4 py-2 text-xs font-semibold text-white hover:bg-rose-700 transition-colors shadow-xs"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Install PDF Converter Now')}
                </button>
              )}
              <button
                type="button"
                onClick={pwa.dismissInstallIntent}
                aria-label={t('Dismiss install banner')}
                className="rounded-lg p-1.5 text-rose-700 hover:bg-rose-100 dark:text-rose-300 dark:hover:bg-rose-900/50"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          </div>
        </div>
      )}

      <ContinueContext.Provider value={continueContext}>
        <div key={passedOn?.id} className="flex-1">
          {activeTool === 'home' && openedFiles.length > 0 && (
            <OpenedFiles files={openedFiles} onClose={() => setOpenedFiles([])} />
          )}
          {activeTool === 'home' && <HomeGrid onSelectTool={handleSelectTool} />}
          {activeTool === 'merge' && <MergeTool {...toolProps} />}
          {activeTool === 'split' && <SplitTool {...toolProps} />}
          {activeTool === 'compress' && <CompressTool {...toolProps} startWithLimit={toolStart === 'size-limit'} />}
          {activeTool === 'convert' && (
            <ConverterTool
              {...toolProps}
              initialFrom={convertPreset.from}
              initialTo={convertPreset.to}
            />
          )}
          {activeTool === 'protect' && <ProtectTool {...toolProps} startWithRedact={toolStart === 'redact'} />}
        </div>
      </ContinueContext.Provider>

      <footer className="border-t border-slate-200 bg-white py-5 text-center text-xs text-slate-500 dark:border-slate-800 dark:bg-[#0F1520] dark:text-slate-400">
        {t('PDF Converter · 100% client-side PDF & document tools · Runs independently and locally in your browser')}
      </footer>
    </div>
    </>
  );
}
