import React, { useEffect, useState } from 'react';
import { CheckCircle2, FileText, Info, Sparkles } from 'lucide-react';
import { formatFileSize } from '../utils/formatters';
import { cleanPdf, type CleanResult } from '../utils/protectClean';
import { createSamplePdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { FileName } from './FileName';
import { ProtectPreviewCard } from './ProtectPreviewCard';
import { errorText } from '../utils/errorText';
import { useNewName } from '../utils/useNewName';
import { t } from '../utils/i18n';

interface CleanTabProps {
  /** A finished PDF passed on by another tool. */
  initialFile: File | null;
  onStepChange: (step: 1 | 2 | 3) => void;
}

const CHOICES = [
  {
    key: 'removeDetails',
    title: t('Hidden details'),
    desc: t('Author, title, software name, dates, names of people who left comments, and camera or location data in photos'),
  },
  {
    key: 'removeHiddenContent',
    title: t('Hidden content'),
    desc: t('Attached files, scripts, auto-run actions and page thumbnails'),
  },
] as const;

export const CleanTab: React.FC<CleanTabProps> = ({ initialFile, onStepChange }) => {
  const [sourceFile, setSourceFile] = useState<File | null>(initialFile);
  const [choices, setChoices] = useState({ removeDetails: true, removeHiddenContent: true });

  const [processing, setProcessing] = useState<boolean>(false);
  const [progress, setProgress] = useState<number>(0);
  const [statusMsg, setStatusMsg] = useState<string>('');
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<CleanResult | null>(null);
  const { shownName, named, rename } = useNewName(sourceFile, setResult);

  useEffect(() => {
    const step: 1 | 2 | 3 = result ? 3 : sourceFile ? 2 : 1;
    onStepChange(step);
  }, [sourceFile, result, onStepChange]);

  const handleReset = () => {
    setSourceFile(null);
    setResult(null);
    setProcessing(false);
    setProgress(0);
    setStatusMsg('');
    setError(null);
  };

  const handleFileSelected = (picked: File[]) => {
    const file = picked[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
      setError(t('Please choose a valid PDF (.pdf) file.'));
      return;
    }
    setResult(null);
    setError(null);
    setSourceFile(file);
  };

  const handleApply = async () => {
    if (!sourceFile) return;

    setProcessing(true);
    setProgress(8);
    setStatusMsg(t('Preparing to clean...'));
    setError(null);
    setResult(null);

    try {
      const output = await cleanPdf(sourceFile, choices, (pct, msg) => {
        setProgress(pct);
        setStatusMsg(msg);
      });
      setResult(named(output));
    } catch (err) {
      setError(errorText(err, t('Failed to clean this PDF.')));
    } finally {
      setProcessing(false);
    }
  };

  if (!sourceFile) {
    return (
      <div className="mx-auto max-w-4xl space-y-4">
        <DropZone
          accept=".pdf,application/pdf"
          multiple={false}
          title={t('Drop your PDF file to clean it')}
          subtitle={t('Remove hidden author details, attachments and scripts cleanly in RAM')}
          sampleLabel={t('Try with Sample PDF')}
          onUseSample={async () => handleFileSelected([await createSamplePdf('Annual Report', 4)])}
          onFilesSelected={handleFileSelected}
        />
        {error && (
          <div
            role="alert"
            className="rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-800 dark:border-rose-900/80 dark:bg-rose-950/40 dark:text-rose-200"
          >
            {error}
          </div>
        )}
      </div>
    );
  }

  if (result) {
    return (
      <div className="mx-auto max-w-5xl space-y-4">
        <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <div className="text-xs font-semibold text-slate-700 dark:text-slate-200">
            {t('What was found and removed')}
          </div>
          {result.report.length > 0 ? (
            <ul className="mt-2 space-y-1.5">
              {result.report.map((line) => (
                <li
                  key={line}
                  className="flex items-center gap-2 text-sm text-slate-700 dark:text-slate-300"
                >
                  <CheckCircle2
                    className="h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400"
                    aria-hidden="true"
                  />
                  {line}
                </li>
              ))}
            </ul>
          ) : (
            <p className="mt-2 text-sm text-slate-600 dark:text-slate-300">
              {t('Nothing to remove was found in this file.')}
            </p>
          )}
        </div>
        <ProtectPreviewCard
          result={result}
          onRename={(typed) => rename(result.fileName, typed)}
          readyTitle={t('PDF Cleaned')}
          downloadLabel={t('Download Clean PDF')}
          clearLabel={t('Clear / Clean Another File')}
          testId="protect-clean-result"
          onAdjustSettings={() => setResult(null)}
          onReset={handleReset}
        />
      </div>
    );
  }

  const nothingChosen = !choices.removeDetails && !choices.removeHiddenContent;

  return (
    <div
      inert={processing}
      className="mx-auto grid max-w-5xl grid-cols-1 gap-6 lg:grid-cols-[320px_1fr]"
    >
      {/* Left: File Banner + Good to know */}
      <div className="space-y-4">
        <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <div className="flex items-start justify-between gap-2">
            <div className="flex min-w-0 items-center gap-2.5">
              <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400">
                <FileText className="h-4 w-4" aria-hidden="true" />
              </div>
              <div className="min-w-0">
                <div className="text-sm font-bold text-slate-900 dark:text-white">
                  <FileName name={shownName} onRename={(typed) => rename(shownName, typed)} disabled={processing} />
                </div>
                <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                  {formatFileSize(sourceFile.size)}
                </div>
              </div>
            </div>
            <button
              type="button"
              onClick={handleReset}
              disabled={processing}
              className="rounded-lg border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800 shrink-0"
            >
              {t('Change')}
            </button>
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <div className="flex items-center gap-2 text-xs font-semibold text-slate-700 dark:text-slate-200">
            <Info className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
            {t('Good to know')}
          </div>
          <ul className="mt-2 space-y-1.5 text-[11px] leading-relaxed text-slate-500 dark:text-slate-400">
            <li>{t('Pages, text, images, links and form fields stay exactly as they are.')}</li>
            <li>{t('Old pages and unused data left behind by earlier edits are always cleared.')}</li>
            <li>
              {t('Not removed: what comments say, switched-off layers, cropped-away parts, and signature details.')}
            </li>
          </ul>
        </div>
      </div>

      {/* Right: What to remove */}
      <div className="rounded-xl border border-slate-200 bg-white p-5 sm:p-6 dark:border-slate-800 dark:bg-[#131A26]">
        <h2 className="text-base font-bold text-slate-900 dark:text-white">{t('What to Remove')}</h2>
        <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">
          {t('Clean a PDF before sharing it, so these hidden things do not travel with it.')}
        </p>

        <div className="mt-5 space-y-3">
          {CHOICES.map((choice) => (
            <label
              key={choice.key}
              className="flex cursor-pointer items-center justify-between gap-3 rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 dark:border-slate-700 dark:bg-slate-900"
            >
              <div>
                <div className="text-xs font-semibold text-slate-800 dark:text-slate-200">
                  {choice.title}
                </div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400">{choice.desc}</div>
              </div>
              <input
                type="checkbox"
                checked={choices[choice.key]}
                onChange={(e) => setChoices({ ...choices, [choice.key]: e.target.checked })}
                className="h-4 w-4 shrink-0 rounded accent-rose-600"
              />
            </label>
          ))}

          {error && (
            <div
              role="alert"
              className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800 dark:border-rose-900/80 dark:bg-rose-950/40 dark:text-rose-200"
            >
              {error}
            </div>
          )}

          {processing && (
            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-xs font-medium text-slate-600 dark:text-slate-300">
                <span>{statusMsg}</span>
                <span className="font-mono tabular-nums text-rose-600 dark:text-rose-400">
                  {progress}%
                </span>
              </div>
              <div className="h-2 w-full overflow-hidden rounded-full bg-slate-100 dark:bg-slate-800">
                <div
                  className="h-full rounded-full bg-rose-600 transition-all duration-150"
                  style={{ width: `${Math.max(4, progress)}%` }}
                />
              </div>
            </div>
          )}

          <button
            type="button"
            onClick={() => void handleApply()}
            disabled={processing || nothingChosen}
            className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-rose-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
          >
            <Sparkles className={`h-4 w-4 ${processing ? 'animate-pulse' : ''}`} aria-hidden="true" />
            {t('Clean PDF')}
          </button>
        </div>
      </div>
    </div>
  );
};
