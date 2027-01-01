import React, { useEffect, useState } from 'react';
import { TriangleAlert } from 'lucide-react';
import type { ExtremeQuestion } from '../utils/pdfEngine';
import { formatFileSize } from '../utils/formatters';
import { isVietnamese, t } from '../utils/i18n';
import { RichText } from './RichText';

/** The top left part of a page at its real size, because a whole page made small would look sharper than it is. */
const PageCorner: React.FC<{ picture: Blob; pageWidth: number; label: string }> = ({ picture, pageWidth, label }) => {
  const [url, setUrl] = useState('');
  useEffect(() => {
    const made = URL.createObjectURL(picture);
    setUrl(made);
    return () => URL.revokeObjectURL(made);
  }, [picture]);
  return (
    <figure className="min-w-0">
      <figcaption className="mb-1 text-xs font-semibold text-slate-700 dark:text-slate-200">{label}</figcaption>
      <div className="h-40 overflow-hidden rounded-lg border border-slate-200 bg-white dark:border-slate-700">
        {url && <img src={url} alt="" className="max-w-none" style={{ width: pageWidth, marginLeft: -pageWidth * 0.03, marginTop: -pageWidth * 0.02 }} />}
      </div>
    </figure>
  );
};

/** Asked before a size limit makes pages hard to read, with a look at what would happen. */
export const ExtremeQuestionWindow: React.FC<{ question: ExtremeQuestion; isBatch: boolean; onAnswer: (goOn: boolean) => void }> = ({
  question,
  isBatch,
  onAnswer,
}) => {
  const { fileName, fileSize, pageCount, limit, readableMb } = question;
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => e.key === 'Escape' && onAnswer(false);
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onAnswer]);

  return (
    <div
      className="fixed inset-0 z-50 flex overflow-y-auto bg-slate-950/60 p-4 backdrop-blur-xs"
      role="alertdialog"
      aria-modal="true"
      aria-labelledby="extreme-title"
      aria-describedby="extreme-text"
      data-testid="extreme"
    >
      <div className="m-auto w-full max-w-2xl rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-center gap-3">
          <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-amber-50 text-amber-600 dark:bg-amber-950/60 dark:text-amber-400">
            <TriangleAlert className="h-5 w-5" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h2 id="extreme-title" className="text-base font-bold text-slate-900 dark:text-white">
              {t('{limit} is extreme for this file', { limit })}
            </h2>
            <p className="break-words text-xs text-slate-500 dark:text-slate-400">
              {fileName} · {formatFileSize(fileSize)} · {t(pageCount === 1 ? '{n} page' : '{n} pages', { n: pageCount })}
            </p>
          </div>
        </div>

        <div id="extreme-text">
          <p className="mt-4 text-sm text-slate-600 dark:text-slate-300">
            <RichText text={t('The app can do it, but only by squeezing this file as hard as it can. **Words and pictures may become so blurry that nobody can read them.** Your original file stays as it is.')} />{' '}
            {question.mayKeepText && t('The app still tries to keep the words sharp, so that only the pictures get blurry.')}
          </p>
          <div className="mt-4 grid gap-3 sm:grid-cols-2">
            <PageCorner picture={question.before} pageWidth={question.pageWidth} label={t('Now')} />
            <PageCorner picture={question.after} pageWidth={question.pageWidth} label={t('Afterwards, at worst')} />
          </div>
          {readableMb !== undefined && (
            <p className="mt-3 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-sm text-amber-900 dark:border-amber-900/70 dark:bg-amber-950 dark:text-amber-200">
              <RichText
                text={t('To keep every page readable, choose about **{size} MB** or more.', { size: String(readableMb).replace('.', isVietnamese ? ',' : '.') })}
              />
            </p>
          )}
          {isBatch && (
            <p className="mt-3 text-xs text-slate-500 dark:text-slate-400">{t('Your answer counts for all files in this list.')}</p>
          )}
        </div>

        <div className="mt-6 flex flex-wrap justify-end gap-2.5">
          <button
            type="button"
            autoFocus
            onClick={() => onAnswer(false)}
            className="rounded-lg border border-slate-200 bg-slate-50 px-4 py-2 text-sm font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors"
          >
            {t('Choose another size')}
          </button>
          <button
            type="button"
            onClick={() => onAnswer(true)}
            className="rounded-lg bg-rose-600 px-4 py-2 text-sm font-semibold text-white hover:bg-rose-700 transition-colors shadow-xs"
          >
            {t('Squeeze it to {limit} anyway', { limit })}
          </button>
        </div>
      </div>
    </div>
  );
};
