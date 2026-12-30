import { useState } from 'react';
import { RefreshCw } from 'lucide-react';
import { t } from '../utils/i18n';
import { RichText } from './RichText';

/** Shown when the installed app or the website opens. Agree is the only way out, on purpose. */
export function UpdateNotice({ onAgree }: { onAgree: (neverShowAgain: boolean) => void }) {
  const [understood, setUnderstood] = useState(false);

  return (
    <div
      className="fixed inset-0 z-50 flex overflow-y-auto bg-slate-950/60 p-4 backdrop-blur-xs"
      role="dialog"
      aria-modal="true"
      aria-labelledby="update-notice-title"
      aria-describedby="update-notice-text"
      data-testid="update-notice"
    >
      <div className="m-auto w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-center gap-3">
          <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400">
            <RefreshCw className="h-5 w-5" aria-hidden="true" />
          </div>
          <div>
            <h2 id="update-notice-title" className="text-base font-bold text-slate-900 dark:text-white">
              {t('You Decide When to Update')}
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              {t('PDF Converter runs fully on your device')}
            </p>
          </div>
        </div>

        <div id="update-notice-text">
          <p className="mt-4 text-sm text-slate-600 dark:text-slate-300">
            <RichText text={t('PDF Converter never checks for updates by itself, whether you are online or offline. To look for a new version, press the **Update** button at the top of the screen.')} />
          </p>
          <p className="mt-3 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-sm text-amber-900 dark:border-amber-900/70 dark:bg-amber-950 dark:text-amber-200">
            <RichText text={t('**You need to check for updates manually.** Until you do, you stay on the version you have now.')} />
          </p>
        </div>

        <label className="mt-4 flex cursor-pointer items-start gap-3 rounded-lg border border-slate-200 px-3 py-2.5 hover:bg-slate-50 dark:border-slate-700 dark:hover:bg-slate-800">
          <input
            type="checkbox"
            autoFocus
            checked={understood}
            onChange={(event) => setUnderstood(event.target.checked)}
            className="mt-0.5 h-4 w-4 shrink-0 accent-rose-600 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-rose-500"
          />
          <span className="text-sm font-medium text-slate-800 dark:text-slate-100">
            {t("I understand. I'll check for updates myself.")}
            <span className="block text-xs font-normal text-slate-500 dark:text-slate-400">
              {t('Tick this box and this message will not appear again.')}
            </span>
          </span>
        </label>

        <div className="mt-6 flex justify-end">
          <button
            type="button"
            onClick={() => onAgree(understood)}
            className="rounded-lg bg-rose-600 px-4 py-2 text-sm font-semibold text-white hover:bg-rose-700 transition-colors shadow-xs"
          >
            {t('Agree')}
          </button>
        </div>
      </div>
    </div>
  );
}
