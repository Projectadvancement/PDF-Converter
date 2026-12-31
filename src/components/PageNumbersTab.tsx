import React, { useEffect, useState } from 'react';
import { FileText, Hash, ShieldCheck } from 'lucide-react';
import { formatFileSize } from '../utils/formatters';
import {
  applyPageNumbersToPdf,
  formatPageNumberLabel,
  PAGE_NUMBER_COLOR_CHOICES,
  PAGE_NUMBER_POSITIONS,
  type PageNumberFormat,
  type PageNumberPosition,
  type ProtectOutputResult,
} from '../utils/protectExtras';
import { createSamplePdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { FileName } from './FileName';
import { ProtectPreviewCard } from './ProtectPreviewCard';
import { errorText } from '../utils/errorText';
import { useNewName } from '../utils/useNewName';
import { t } from '../utils/i18n';

interface PageNumbersTabProps {
  /** A finished PDF passed on by another tool. */
  initialFile: File | null;
  onStepChange: (step: 1 | 2 | 3) => void;
}

const FORMAT_OPTIONS: Array<{ id: PageNumberFormat; label: string; example: string }> = [
  { id: 'number', label: '1', example: '1, 2, 3' },
  { id: 'fraction', label: '1 / N', example: '1 / 12' },
  { id: 'page-number', label: 'Page 1', example: 'Page 1' },
  { id: 'page-of-total', label: 'Page 1 of N', example: 'Page 1 of 12' },
];

export const PageNumbersTab: React.FC<PageNumbersTabProps> = ({ initialFile, onStepChange }) => {
  const [sourceFile, setSourceFile] = useState<File | null>(initialFile);
  const [position, setPosition] = useState<PageNumberPosition>('bottom-center');
  const [format, setFormat] = useState<PageNumberFormat>('page-of-total');
  const [skipCoverPage, setSkipCoverPage] = useState<boolean>(false);
  const [fontSize, setFontSize] = useState<number>(11);
  const [colorHex, setColorHex] = useState<string>(PAGE_NUMBER_COLOR_CHOICES[0].hex);

  const [processing, setProcessing] = useState<boolean>(false);
  const [progress, setProgress] = useState<number>(0);
  const [statusMsg, setStatusMsg] = useState<string>('');
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<ProtectOutputResult | null>(null);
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
    setStatusMsg(t('Preparing page numbers...'));
    setError(null);
    setResult(null);

    try {
      const output = await applyPageNumbersToPdf(
        sourceFile,
        {
          position,
          format,
          skipCoverPage,
          fontSize,
          colorHex,
        },
        (pct, msg) => {
          setProgress(pct);
          setStatusMsg(msg);
        }
      );
      setResult(named(output));
    } catch (err) {
      setError(errorText(err, t('Failed to stamp page numbers on PDF.')));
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
          title={t('Drop your PDF file to add page numbers')}
          subtitle={t('Stamp clean page numbers in any corner or margin cleanly in RAM')}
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
      <ProtectPreviewCard
        result={result}
        onRename={(typed) => rename(result.fileName, typed)}
        readyTitle={t('Page Numbers Added')}
        downloadLabel={t('Download Numbered PDF')}
        testId="protect-pagenums-result"
        onAdjustSettings={() => setResult(null)}
        onReset={handleReset}
      />
    );
  }

  const sampleStampText = formatPageNumberLabel(skipCoverPage ? 2 : 1, 4, format);

  const previewPositionClass = (() => {
    const v = position.startsWith('top') ? 'top-2.5' : 'bottom-2.5';
    const h = position.endsWith('left')
      ? 'left-3 text-left'
      : position.endsWith('right')
        ? 'right-3 text-right'
        : 'left-1/2 -translate-x-1/2 text-center';
    return `${v} ${h}`;
  })();

  return (
    <div
      inert={processing}
      className="mx-auto grid max-w-5xl grid-cols-1 gap-6 lg:grid-cols-[320px_1fr]"
    >
      {/* Left: File Banner + Placement Preview */}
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
          <div className="mb-3 flex items-center justify-between text-xs font-semibold text-slate-600 dark:text-slate-300">
            <span>{t('Margin Preview')}</span>
            {skipCoverPage && (
              <span className="text-[11px] font-medium text-amber-600 dark:text-amber-400">
                {t('Page 1 skipped')}
              </span>
            )}
          </div>

          <div className="relative mx-auto flex aspect-[3/4] w-full max-w-[240px] flex-col justify-center gap-3 overflow-hidden rounded-lg border border-slate-300 bg-white p-5 shadow-xs dark:border-slate-700">
            <div className="space-y-2 opacity-30">
              <div className="h-2.5 w-1/2 rounded bg-slate-300" />
              <div className="h-1.5 w-full rounded bg-slate-200" />
              <div className="h-1.5 w-5/6 rounded bg-slate-200" />
              <div className="h-1.5 w-4/5 rounded bg-slate-200" />
            </div>
            <div className="space-y-2 opacity-25">
              <div className="h-1.5 w-full rounded bg-slate-200" />
              <div className="h-1.5 w-11/12 rounded bg-slate-200" />
              <div className="h-1.5 w-2/3 rounded bg-slate-200" />
            </div>

            <span
              style={{
                color: colorHex,
                fontSize: `${Math.max(10, Math.min(18, Math.round(fontSize * 0.95)))}px`,
              }}
              className={`pointer-events-none absolute whitespace-nowrap font-sans font-medium ${previewPositionClass}`}
            >
              {sampleStampText}
            </span>
          </div>
        </div>
      </div>

      {/* Right: Page Numbers Configuration Controls */}
      <div className="rounded-xl border border-slate-200 bg-white p-5 sm:p-6 dark:border-slate-800 dark:bg-[#131A26]">
        <h2 className="text-base font-bold text-slate-900 dark:text-white">
          {t('Page Number Settings')}
        </h2>
        <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">
          {t('Numbers are stamped cleanly within safe page margins and adapt automatically to page rotation.')}
        </p>

        <div className="mt-5 space-y-5">
          {/* 6-Position Selector */}
          <div>
            <span className="block text-xs font-semibold text-slate-700 dark:text-slate-200">
              {t('Position')}
            </span>
            <div className="mt-1.5 grid grid-cols-3 gap-2">
              {PAGE_NUMBER_POSITIONS.map((pos) => {
                const active = position === pos.id;
                return (
                  <button
                    key={pos.id}
                    type="button"
                    aria-pressed={active}
                    onClick={() => setPosition(pos.id)}
                    className={`rounded-lg border px-3 py-2.5 text-xs font-semibold transition-colors ${
                      active
                        ? 'border-rose-600 bg-rose-50 text-rose-700 dark:border-rose-500 dark:bg-rose-950/30 dark:text-rose-300'
                        : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
                    }`}
                  >
                    {pos.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Number Format */}
          <div>
            <span className="block text-xs font-semibold text-slate-700 dark:text-slate-200">
              {t('Format')}
            </span>
            <div className="mt-1.5 grid grid-cols-2 gap-2.5 sm:grid-cols-4">
              {FORMAT_OPTIONS.map((opt) => {
                const active = format === opt.id;
                return (
                  <button
                    key={opt.id}
                    type="button"
                    aria-pressed={active}
                    onClick={() => setFormat(opt.id)}
                    className={`rounded-xl border px-3 py-2.5 text-left transition-colors ${
                      active
                        ? 'border-rose-600 bg-rose-50/70 dark:border-rose-500 dark:bg-rose-950/30'
                        : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:hover:bg-slate-800'
                    }`}
                  >
                    <div className="text-xs font-bold text-slate-900 dark:text-white">
                      {opt.label}
                    </div>
                    <div className="mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
                      {t('e.g. {example}', { example: opt.example })}
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Font Size & Color */}
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            <div>
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-200">
                <label htmlFor="pagenum-fontsize-slider">{t('Font Size')}</label>
                <span className="font-mono tabular-nums text-rose-600 dark:text-rose-400">
                  {fontSize} pt
                </span>
              </div>
              <input
                id="pagenum-fontsize-slider"
                type="range"
                min={8}
                max={24}
                step={1}
                value={fontSize}
                onChange={(e) => setFontSize(Number(e.target.value))}
                className="mt-2 h-2 w-full cursor-pointer accent-rose-600"
              />
              <div className="mt-1 flex justify-between text-[11px] text-slate-400 tabular-nums">
                <span>8 pt</span>
                <span>24 pt</span>
              </div>
            </div>

            <div>
              <span className="block text-xs font-semibold text-slate-700 dark:text-slate-200">
                {t('Color')}
              </span>
              <div className="mt-1.5 flex gap-2">
                {PAGE_NUMBER_COLOR_CHOICES.map((c) => {
                  const active = colorHex === c.hex;
                  return (
                    <button
                      key={c.id}
                      type="button"
                      aria-pressed={active}
                      onClick={() => setColorHex(c.hex)}
                      className={`inline-flex flex-1 items-center justify-center gap-2 rounded-lg border px-3 py-2 text-xs font-semibold transition-colors ${
                        active
                          ? 'border-rose-600 bg-rose-50 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                          : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                      }`}
                    >
                      <span
                        className="h-3 w-3 rounded-full"
                        style={{ backgroundColor: c.hex }}
                        aria-hidden="true"
                      />
                      {c.label}
                    </button>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Skip Page 1 (Cover) Toggle */}
          <label className="flex cursor-pointer items-center justify-between gap-3 rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 dark:border-slate-700 dark:bg-slate-900">
            <div>
              <div className="text-xs font-semibold text-slate-800 dark:text-slate-200">
                {t('Skip Page 1 (Cover)')}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400">
                {t('Leave the cover page unnumbered and start stamping on Page 2')}
              </div>
            </div>
            <input
              type="checkbox"
              checked={skipCoverPage}
              onChange={(e) => setSkipCoverPage(e.target.checked)}
              className="h-4 w-4 rounded accent-rose-600"
            />
          </label>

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
            disabled={processing}
            className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-rose-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
          >
            {processing ? (
              <Hash className="h-4 w-4 animate-pulse" aria-hidden="true" />
            ) : (
              <ShieldCheck className="h-4 w-4" aria-hidden="true" />
            )}
            {t('Add Page Numbers')}
          </button>
        </div>
      </div>
    </div>
  );
};
