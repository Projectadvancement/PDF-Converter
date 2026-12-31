import React, { useEffect, useId, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { ChevronDown, FileText, Lightbulb, X } from 'lucide-react';
import { adviceFor, type Tip } from '../utils/fileTips';
import { type Finding, findProblem, type Trouble } from '../utils/fileTrouble';
import { t } from '../utils/i18n';
import { RichText } from './RichText';

/** Files whose tips already opened by themselves. Trying the same file again must not bring the window back. */
const alreadyShown = new WeakSet<File>();

const Steps: React.FC<{ steps: Tip['steps'] }> = ({ steps }) => (
  <ol className="mt-2.5 space-y-2">
    {steps.map((step, i) => (
      <li key={step} className="flex gap-2.5 text-sm text-slate-700 dark:text-slate-300">
        <span
          aria-hidden="true"
          className="flex h-5 w-5 shrink-0 items-center justify-center rounded-full bg-rose-600 text-xs font-bold text-white"
        >
          {i + 1}
        </span>
        <span className="min-w-0">
          <RichText text={step} />
        </span>
      </li>
    ))}
  </ol>
);

const TipsWindow: React.FC<{ finding: Finding; onClose: () => void }> = ({ finding, onClose }) => {
  const titleId = useId();
  const dialogRef = useRef<HTMLDialogElement>(null);
  useEffect(() => {
    if (!dialogRef.current?.open) dialogRef.current?.showModal();
  }, []);
  // Closing goes through the dialog, which then puts the keyboard back where it was.
  const close = () => dialogRef.current?.close();
  const { what, tips, know } = adviceFor(finding);
  const [first, ...others] = tips;

  // Not inside the error message, which screen readers read out whenever something in it changes.
  return createPortal(
    <dialog
      ref={dialogRef}
      aria-labelledby={titleId}
      data-testid="file-tips"
      onClose={onClose}
      onMouseDown={(e) => e.target === e.currentTarget && close()}
      className="m-auto max-h-[calc(100dvh-1.5rem)] w-[calc(100%-1.5rem)] max-w-md rounded-xl border border-slate-200 bg-white text-slate-900 shadow-xl backdrop:bg-slate-950/60 dark:border-slate-800 dark:bg-slate-900 dark:text-white"
    >
      <div className="p-5 sm:p-6">
        <div className="flex items-start gap-3">
          <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-amber-50 text-amber-600 dark:bg-amber-950/60 dark:text-amber-400">
            <Lightbulb className="h-5 w-5" aria-hidden="true" />
          </div>
          <div className="min-w-0 flex-1">
            <h2 id={titleId} className="text-base font-bold">
              {t('A tip for this file')}
            </h2>
            <p className="flex items-center gap-1 text-xs text-slate-500 dark:text-slate-400">
              <FileText className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span className="truncate" title={finding.file.name}>
                {finding.file.name}
              </span>
            </p>
          </div>
          <button
            type="button"
            onClick={close}
            aria-label={t('Close')}
            className="shrink-0 rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:text-slate-400 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>

        <p className="mt-4 text-sm text-slate-600 dark:text-slate-300">{what}</p>

        <div className="mt-4 rounded-lg border border-slate-200 p-4 dark:border-slate-700">
          <p className="text-xs font-semibold text-rose-600 dark:text-rose-400">{t('Try this first')}</p>
          <h3 className="text-sm font-bold">{first.title}</h3>
          <Steps steps={first.steps} />
        </div>

        {others.length > 0 && (
          <p className="mt-4 text-xs font-semibold text-slate-600 dark:text-slate-300">{t('If that does not help')}</p>
        )}
        {others.map(({ title, steps }) => (
          <details
            key={title}
            className="group mt-2 rounded-lg border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-800/60"
          >
            <summary className="flex cursor-pointer list-none items-center justify-between gap-2 rounded-lg px-3 py-2 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:text-slate-200 dark:hover:bg-slate-800 [&::-webkit-details-marker]:hidden">
              {title}
              <ChevronDown className="h-4 w-4 shrink-0 text-slate-500 transition-transform group-open:rotate-180" aria-hidden="true" />
            </summary>
            <div className="px-3 pb-3">
              <Steps steps={steps} />
            </div>
          </details>
        ))}

        <p className="mt-4 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-sm text-amber-900 dark:border-amber-900/70 dark:bg-amber-950 dark:text-amber-200">
          <strong>{t('Good to know:')}</strong> {know}
        </p>

        <div className="mt-5 flex justify-end">
          <button
            type="button"
            onClick={close}
            className="rounded-lg bg-rose-600 px-4 py-2 text-sm font-semibold text-white hover:bg-rose-700 transition-colors shadow-xs"
          >
            {t('Got it')}
          </button>
        </div>
      </div>
    </dialog>,
    document.body
  );
};

/**
 * Looks at the files behind an error. If something can be done about one of them, its tips open by themselves,
 * once, and this button brings them back. Shows nothing if there is no tip.
 */
export const FileTips: React.FC<{ troubles: Trouble[]; opensItself?: boolean }> = ({ troubles, opensItself = true }) => {
  const [finding, setFinding] = useState<Finding>();
  const [isOpen, setIsOpen] = useState(false);

  useEffect(() => {
    let replaced = false;
    setFinding(undefined);
    void findProblem(troubles).then((found) => {
      if (replaced || !found) return;
      setFinding(found);
      if (!opensItself || alreadyShown.has(found.file) || document.querySelector('dialog[open], [aria-modal=true]')) return;
      alreadyShown.add(found.file);
      setIsOpen(true);
    });
    return () => {
      replaced = true;
    };
  }, [troubles]);

  if (!finding) return null;
  return (
    <>
      <button
        type="button"
        onClick={() => setIsOpen(true)}
        className="my-1.5 inline-flex items-center gap-1.5 rounded-lg bg-rose-600 px-4 py-2 text-sm font-semibold text-white hover:bg-rose-700 transition-colors"
      >
        <Lightbulb className="h-4 w-4" aria-hidden="true" />
        {t('Show tips')}
      </button>
      {isOpen && <TipsWindow finding={finding} onClose={() => setIsOpen(false)} />}
    </>
  );
};
