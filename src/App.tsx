import { useEffect, useMemo, useState } from 'react';
import { Download, FileUp, X } from 'lucide-react';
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
import { detectSourceFormat } from './utils/formatters';
import { t } from './utils/i18n';
import { type NoticePlace, isUpdateNoticeOff, setUpdateNoticeOff } from './utils/updateNotice';
import { usePaste } from './utils/usePaste';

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

/** The tool that the browser's current history entry stands for. The main page's entry has none. */
function toolInHistory(): ActiveTool {
  return window.history.state?.tool ?? 'home';
}

export default function App() {
  const [activeTool, setActiveTool] = useState<ActiveTool>(toolInHistory);
  const [convertPreset, setConvertPreset] = useState<ConvertPreset>({ from: 'pdf', to: 'png' });
  const [toolStart, setToolStart] = useState<ToolStart>();
  // Files that one tool passes on to the next. The id gives the next tool a fresh start, even if it is the same one.
  const [passedOn, setPassedOn] = useState<{ id: number; files: File[] } | null>(null);

  // Files dropped or pasted on the home page, or PDFs opened with the installed app from the computer's own file list.
  // Chrome gives each such launch its own window.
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

  const [isDropping, setIsDropping] = useState(false);
  const takesFiles = activeTool === 'home' && !showUpdateNotice;
  const openOnHome = (files: File[]) => {
    setOpenedFiles(files);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };
  usePaste(null, takesFiles ? openOnHome : null);

  // The home page takes files anywhere. In a tool, a file dropped beside the drop box is ignored: without this,
  // the browser would open it in place of the app, and everything loaded so far would be lost.
  useEffect(() => {
    const onDrag = (event: DragEvent) => {
      if (event.defaultPrevented || !event.dataTransfer?.types.includes('Files')) return;
      event.preventDefault();
      const takes = takesFiles && !document.querySelector('[aria-modal=true]');
      event.dataTransfer.dropEffect = takes ? 'copy' : 'none';
      const isDrop = event.type === 'drop';
      setIsDropping(takes && !isDrop);
      if (takes && isDrop && event.dataTransfer.files.length > 0) openOnHome(Array.from(event.dataTransfer.files));
    };
    // Only when the pointer leaves the window, not when it goes from one part of the page to the next.
    const onDragLeave = (event: DragEvent) => !event.relatedTarget && setIsDropping(false);
    window.addEventListener('dragover', onDrag);
    window.addEventListener('drop', onDrag);
    window.addEventListener('dragleave', onDragLeave);
    return () => {
      window.removeEventListener('dragover', onDrag);
      window.removeEventListener('drop', onDrag);
      window.removeEventListener('dragleave', onDragLeave);
    };
  }, [takesFiles]);

  // A tool is always one step above the main page, whichever tools were open before it, so that the browser's
  // Back button leads to the main page first, and only from there out of the app.
  const showTool = (tool: ActiveTool) => {
    const isInTool = toolInHistory() !== 'home';
    if (tool !== 'home') {
      window.history[isInTool ? 'replaceState' : 'pushState']({ tool }, '');
    } else if (isInTool) {
      // Going back takes a moment. Without its tool, this entry can't make a second click go back once more.
      window.history.replaceState(null, '');
      window.history.back();
    }
    setActiveTool(tool);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };
  useEffect(() => {
    const onBackOrForward = () => {
      setPassedOn(null);
      setActiveTool(toolInHistory());
      window.scrollTo({ top: 0 });
    };
    // Otherwise the browser would scroll the main page down again, to where it was when the tool was opened.
    window.history.scrollRestoration = 'manual';
    window.addEventListener('popstate', onBackOrForward);
    return () => window.removeEventListener('popstate', onBackOrForward);
  }, []);

  const handleSelectTool = (tool: ActiveTool, preset?: ConvertPreset, start?: ToolStart) => {
    if (preset) {
      setConvertPreset(preset);
    }
    if (tool !== activeTool) setPassedOn(null);
    setToolStart(start);
    showTool(tool);
  };

  const continueContext = useMemo(
    () => ({
      activeTool,
      continueWith: (tool: ActiveTool, files: File[]) => {
        setPassedOn((prev) => ({ id: (prev?.id ?? 0) + 1, files }));
        // Photos from the home page should start with PDF, not with another kind of picture.
        if (detectSourceFormat(files[0].name, files[0].type) !== 'pdf') setConvertPreset({ from: 'jpg', to: 'pdf' });
        setToolStart(undefined);
        showTool(tool);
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
          {isDropping && (
            <div className="pointer-events-none fixed inset-3 z-50 flex items-center justify-center rounded-2xl border-2 border-dashed border-rose-500 bg-rose-50/80 dark:border-rose-400 dark:bg-rose-950/70">
              <p className="inline-flex items-center gap-3 text-2xl font-bold text-rose-700 dark:text-rose-200">
                <FileUp className="h-8 w-8" aria-hidden="true" />
                {t('Drop it anywhere')}
              </p>
            </div>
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
