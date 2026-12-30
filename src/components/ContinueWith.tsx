import React, { createContext, useContext } from 'react';
import { FileSignature, Layers, Minimize2, RefreshCw, Scissors, X } from 'lucide-react';
import type { ActiveTool } from './Header';
import { t } from '../utils/i18n';

interface ContinueValue {
  activeTool: ActiveTool;
  continueWith: (tool: ActiveTool, files: File[]) => void;
}

/** Filled in by App, so that every result card can hand its file to another tool. */
export const ContinueContext = createContext<ContinueValue | null>(null);

const TOOLS: Array<{
  id: ActiveTool;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
  takesSeveral?: boolean;
}> = [
  { id: 'merge', label: t('Merge'), icon: Layers, takesSeveral: true },
  { id: 'split', label: t('Split'), icon: Scissors },
  { id: 'compress', label: t('Compress'), icon: Minimize2, takesSeveral: true },
  { id: 'convert', label: t('Convert'), icon: RefreshCw, takesSeveral: true },
  { id: 'protect', label: t('Protect'), icon: FileSignature },
];

interface FinishedFile {
  blob: Blob;
  fileName: string;
}

/** One button for each tool that can take these PDFs. */
const ToolButtons: React.FC<{ pdfs: FinishedFile[] }> = ({ pdfs }) => {
  const context = useContext(ContinueContext);
  if (!context) return null;
  const { activeTool, continueWith } = context;
  // Protect holds five tools of its own, so signing and then cleaning, for example, stays possible.
  return TOOLS.filter(
    ({ id, takesSeveral }) => (id !== activeTool || id === 'protect') && (takesSeveral || pdfs.length === 1)
  ).map(({ id, label, icon: Icon }) => (
    <button
      key={id}
      type="button"
      onClick={() =>
        continueWith(
          id,
          pdfs.map(({ blob, fileName }) => new File([blob], fileName, { type: 'application/pdf' }))
        )
      }
      className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-rose-700 hover:border-rose-300 hover:bg-rose-50 dark:border-slate-700 dark:bg-slate-800 dark:text-rose-300 dark:hover:border-rose-800 dark:hover:bg-rose-950/40 transition-colors whitespace-nowrap"
    >
      <Icon className="h-3.5 w-3.5" aria-hidden="true" />
      {id === activeTool ? t('More protection') : label}
    </button>
  ));
};

/** Buttons that open a finished PDF, or all PDFs of a ZIP, in another tool without downloading them first. */
export const ContinueWith: React.FC<{ result: FinishedFile & { zippedFiles?: FinishedFile[] } }> = ({ result }) => {
  const finished = result.zippedFiles ?? [result];
  if (!finished.every(({ fileName }) => fileName.toLowerCase().endsWith('.pdf'))) return null;

  return (
    <div
      data-testid="continue-with"
      className="mt-5 rounded-lg border border-slate-200 bg-slate-50 p-4 dark:border-slate-700 dark:bg-slate-900/60"
    >
      <div className="flex flex-wrap items-center gap-2">
        <span className="mr-1 text-sm font-bold text-slate-900 dark:text-white">{t('Continue with')}</span>
        <ToolButtons pdfs={finished} />
      </div>
      <p className="mt-2 text-xs text-slate-600 dark:text-slate-400">
        {finished.length === 1
          ? t('This file opens there right away. To keep this version too, download it first.')
          : t('These {n} files open there right away. To keep these versions too, download them first.', { n: finished.length })}
      </p>
    </div>
  );
};

/** Asks what to do with the PDFs that were opened from the computer's own file list ("Open with"). */
export const OpenedFiles: React.FC<{ files: File[]; onClose: () => void }> = ({ files, onClose }) => (
  <section className="mx-auto max-w-6xl px-4 pt-8 sm:px-6">
    <div
      data-testid="opened-files"
      className="rounded-xl border border-rose-200 bg-white p-5 shadow-xs dark:border-rose-900/60 dark:bg-[#131A26]"
    >
      <div className="flex items-start justify-between gap-3">
        <div className="min-w-0">
          <h2 className="break-words text-base font-bold text-slate-900 dark:text-white">
            {files.length === 1 ? files[0].name : t('{n} PDFs are open', { n: files.length })}
          </h2>
          <p className="mt-0.5 break-words text-sm text-slate-600 dark:text-slate-300">
            {files.length > 1 && `${files.map(({ name }) => name).join(', ')}. `}
            {t('What do you want to do?')}
          </p>
        </div>
        <button
          type="button"
          onClick={onClose}
          aria-label={t('Close')}
          className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:text-slate-400 dark:hover:bg-slate-800"
        >
          <X className="h-4 w-4" />
        </button>
      </div>
      <div className="mt-4 flex flex-wrap gap-2">
        <ToolButtons pdfs={files.map((file) => ({ blob: file, fileName: file.name }))} />
      </div>
    </div>
  </section>
);
