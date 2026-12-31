import React, { useEffect, useState } from 'react';
import {
  ArrowRight,
  Cpu,
  Crown,
  FileArchive,
  Images,
  Leaf,
  RefreshCw,
  Sparkles,
  Zap,
} from 'lucide-react';
import {
  detectSourceFormat,
  type DocumentQualityTier,
  FORMAT_META,
  getAvailableTargets,
  getSharedTargets,
  isImageFormat,
  type ImageOutputMode,
  type SourceFormat,
  type TargetFormat,
} from '../utils/formatters';
import {
  type ConversionOutput,
  convertFiles,
  type ImagePageSize,
} from '../utils/pdfEngine';
import {
  createSampleImageFile,
  createSampleMarkdownFile,
  createSamplePdf,
  createSampleScannedPdf,
} from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { ResultCard } from './ResultCard';
import { SelectedFiles } from './SelectedFiles';
import { StepHeader } from './StepHeader';
import { runBatch } from '../utils/batch';
import { errorText } from '../utils/errorText';
import { renameFile, renameResult } from '../utils/renameFile';
import { t } from '../utils/i18n';

interface ConverterToolProps {
  /** Finished PDFs passed on by another tool. */
  initialFiles?: File[];
  initialFrom?: SourceFormat;
  initialTo?: TargetFormat;
  onBack: () => void;
}

const SOURCE_OPTIONS: SourceFormat[] = [
  'pdf',
  'docx',
  'pptx',
  'xlsx',
  'xls',
  'csv',
  'md',
  'txt',
  'png',
  'jpg',
  'webp',
];

/** Only for files that were accepted, so their format is known. */
const formatOf = (file: File) => detectSourceFormat(file.name, file.type)!;

export const ConverterTool: React.FC<ConverterToolProps> = ({
  initialFrom = 'pdf',
  initialTo = 'png',
  initialFiles,
  onBack,
}) => {
  const [fromFormat, setFromFormat] = useState<SourceFormat>(initialFrom);
  const [toFormat, setToFormat] = useState<TargetFormat>(initialTo);
  const [files, setFiles] = useState<File[]>([]);
  const [skippedNote, setSkippedNote] = useState('');
  const [imagePageSize, setImagePageSize] = useState<ImagePageSize>('a4');
  const [documentTier, setDocumentTier] = useState<DocumentQualityTier>('standard');
  const [imageOutputMode, setImageOutputMode] = useState<ImageOutputMode>('individual');

  const [processing, setProcessing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [statusMsg, setStatusMsg] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<ConversionOutput | null>(null);

  useEffect(() => {
    setFromFormat(initialFrom);
    const allowed = getAvailableTargets(initialFrom);
    setToFormat(allowed.includes(initialTo) ? initialTo : allowed[0]);
  }, [initialFrom, initialTo]);

  const formats = files.length > 0 ? files.map(formatOf) : [fromFormat];
  const availableTargets = getSharedTargets(formats);

  const handleFromChange = (nextFrom: SourceFormat) => {
    setFromFormat(nextFrom);
    const targets = getAvailableTargets(nextFrom);
    if (!targets.includes(toFormat)) {
      setToFormat(targets[0]);
    }
    setFiles([]);
    setResult(null);
    setError(null);
  };

  const handleFilesSelected = (picked: File[], already: File[] = []) => {
    setError(null);
    setResult(null);

    // Files go together as long as there is a format that all of them can become.
    const accepted = [...already];
    const formats = already.map(formatOf);
    const skipped: string[] = [];
    for (const file of picked) {
      const format = detectSourceFormat(file.name, file.type);
      if (format && getSharedTargets([...formats, format]).length > 0) {
        accepted.push(file);
        formats.push(format);
      } else {
        skipped.push(file.name);
      }
    }
    if (accepted.length === 0) {
      setError(
        t(
          'Unsupported file type for "{name}". Supported formats: PDF, DOCX, PowerPoint (.pptx), Excel (.xlsx, .xls), CSV, Markdown (.md), TXT, PNG, JPG, and WebP.',
          { name: picked[0].name }
        )
      );
      return;
    }

    const targets = getSharedTargets(formats);
    setFromFormat(formats[0]);
    if (!targets.includes(toFormat)) {
      setToFormat(targets[0]);
    }
    setFiles(accepted);
    setSkippedNote(
      skipped.length > 0
        ? t('Not added, because they cannot become the same format as the others: {names}. Convert them separately.', {
            names: skipped.join(', '),
          })
        : ''
    );
  };

  // After the effect above, so that the format of the file itself counts.
  useEffect(() => {
    if (initialFiles) handleFilesSelected(initialFiles);
  }, []);

  const isToImage = toFormat === 'png' || toFormat === 'jpg';
  // Pictures belong together, in one PDF. All other files are converted one by one.
  const isBatch = files.length > 1 && !formats.every(isImageFormat);

  const handleConvert = async () => {
    if (files.length === 0) return;
    setProcessing(true);
    setProgress(8);
    setStatusMsg(t('Starting conversion...'));
    setError(null);
    setResult(null);

    try {
      const options = { imagePageSize, imageOutputMode, documentTier };
      const report = (pct: number, msg: string) => {
        setProgress(pct);
        setStatusMsg(msg);
      };
      setResult(
        isBatch
          ? await runBatch(
              files,
              // Pictures come back loose, so that they do not end up in a ZIP inside the ZIP.
              (file, onProgress) =>
                convertFiles([file], formatOf(file), toFormat, { ...options, imageOutputMode: 'individual' }, onProgress),
              { zipName: 'converted-files.zip', zipPictures: imageOutputMode === 'zip' },
              report
            )
          : await convertFiles(files, fromFormat, toFormat, options, report)
      );
    } catch (err) {
      setError(errorText(err, t('Conversion failed.')));
    } finally {
      setProcessing(false);
    }
  };

  const handleRename = async (index: number, typed: string) => {
    const renamed = renameFile(files[index], typed);
    if (!renamed) return;
    setFiles(files.map((file, i) => (i === index ? renamed : file)));
    if (!result) return;
    const next = await renameResult(result, files, index, renamed.name);
    // Unless something newer took its place meanwhile.
    setResult((now) => (now === result ? (next ?? null) : now));
  };

  const handleReset = () => {
    setFiles([]);
    setSkippedNote('');
    setResult(null);
    setError(null);
    setProgress(0);
    setStatusMsg('');
  };

  const acceptAll = SOURCE_OPTIONS.map((format) => FORMAT_META[format].accept).join(',');

  const isImageToPdf = formats.some(isImageFormat) && toFormat === 'pdf';

  const currentStep: 1 | 2 | 3 = result ? 3 : files.length > 0 ? 2 : 1;

  return (
    <section className="mx-auto max-w-4xl px-4 py-8 sm:px-6">
      <StepHeader
        title={t('Document & Image Converter')}
        description={t('Convert PDFs, Word (.docx), PowerPoint (.pptx), Excel (.xlsx, .xls, .csv), Markdown, plain text, and images completely offline.')}
        currentStep={currentStep}
        step2Label={t('Pick Target Format & Convert')}
        onBack={onBack}
      />

      {/* Clear From -> To Format Selector Bar */}
      <fieldset
        disabled={processing}
        className="mb-6 min-w-0 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-[#131A26]"
      >
        <div className="grid grid-cols-1 items-end gap-4 sm:grid-cols-[1fr_auto_1fr]">
          <div>
            <label
              htmlFor="from-format-select"
              className="block text-xs font-semibold text-slate-600 dark:text-slate-300"
            >
              {t('From Format')}
            </label>
            <select
              id="from-format-select"
              value={fromFormat}
              onChange={(e) => handleFromChange(e.target.value as SourceFormat)}
              className="mt-1.5 h-11 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm font-semibold text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
            >
              {SOURCE_OPTIONS.map((fmt) => (
                <option key={fmt} value={fmt}>
                  {FORMAT_META[fmt].label}
                </option>
              ))}
            </select>
          </div>

          <div className="hidden sm:flex h-11 items-center justify-center text-slate-400 dark:text-slate-500">
            <ArrowRight className="h-5 w-5" aria-hidden="true" />
          </div>

          <div>
            <label
              htmlFor="to-format-select"
              className="block text-xs font-semibold text-slate-600 dark:text-slate-300"
            >
              {t('To Format')}
            </label>
            <select
              id="to-format-select"
              value={toFormat}
              onChange={(e) => {
                setToFormat(e.target.value as TargetFormat);
                setResult(null);
              }}
              className="mt-1.5 h-11 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm font-semibold text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
            >
              {availableTargets.map((fmt) => (
                <option key={fmt} value={fmt}>
                  {FORMAT_META[fmt].label}
                </option>
              ))}
            </select>
          </div>
        </div>

        {/* Computer Performance & Multi-Page Image Output Preferences */}
        <div className="mt-4 space-y-4 border-t border-slate-100 pt-4 dark:border-slate-800">
          <fieldset>
            <legend className="text-xs font-semibold text-slate-600 dark:text-slate-300">
              {t('Computer Performance')}
            </legend>
            <div className="mt-2 grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-4">
              <button
                type="button"
                aria-pressed={documentTier === 'eco'}
                onClick={() => {
                  setDocumentTier('eco');
                  setResult(null);
                }}
                className={`flex items-start gap-2 rounded-lg border p-2.5 text-left transition-colors ${
                  documentTier === 'eco'
                    ? 'border-rose-600 bg-rose-50/70 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                    : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
                }`}
              >
                <Leaf
                  className={`mt-0.5 h-4 w-4 shrink-0 ${
                    documentTier === 'eco'
                      ? 'text-rose-600 dark:text-rose-400'
                      : 'text-slate-400'
                  }`}
                  aria-hidden="true"
                />
                <span className="min-w-0">
                  <span className="block text-xs font-bold">{t('Eco')}</span>
                  <span className="mt-0.5 block text-[11px] leading-snug text-slate-500 dark:text-slate-400">
                    {t('1.0× fast & light, ideal for large files')}
                  </span>
                </span>
              </button>

              <button
                type="button"
                aria-pressed={documentTier === 'standard'}
                onClick={() => {
                  setDocumentTier('standard');
                  setResult(null);
                }}
                className={`flex items-start gap-2 rounded-lg border p-2.5 text-left transition-colors ${
                  documentTier === 'standard'
                    ? 'border-rose-600 bg-rose-50/70 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                    : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
                }`}
              >
                <Cpu
                  className={`mt-0.5 h-4 w-4 shrink-0 ${
                    documentTier === 'standard'
                      ? 'text-rose-600 dark:text-rose-400'
                      : 'text-slate-400'
                  }`}
                  aria-hidden="true"
                />
                <span className="min-w-0">
                  <span className="block text-xs font-bold">{t('Standard (Default)')}</span>
                  <span className="mt-0.5 block text-[11px] leading-snug text-slate-500 dark:text-slate-400">
                    {t('1.75× balanced everyday quality')}
                  </span>
                </span>
              </button>

              <button
                type="button"
                aria-pressed={documentTier === 'pro'}
                onClick={() => {
                  setDocumentTier('pro');
                  setResult(null);
                }}
                className={`flex items-start gap-2 rounded-lg border p-2.5 text-left transition-colors ${
                  documentTier === 'pro'
                    ? 'border-rose-600 bg-rose-50/70 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                    : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
                }`}
              >
                <Zap
                  className={`mt-0.5 h-4 w-4 shrink-0 ${
                    documentTier === 'pro'
                      ? 'text-rose-600 dark:text-rose-400'
                      : 'text-slate-400'
                  }`}
                  aria-hidden="true"
                />
                <span className="min-w-0">
                  <span className="block text-xs font-bold">{t('Pro')}</span>
                  <span className="mt-0.5 block text-[11px] leading-snug text-slate-500 dark:text-slate-400">
                    {t('2.5× sharp HD detail')}
                  </span>
                </span>
              </button>

              <button
                type="button"
                aria-pressed={documentTier === 'ultra'}
                onClick={() => {
                  setDocumentTier('ultra');
                  setResult(null);
                }}
                className={`flex items-start gap-2 rounded-lg border p-2.5 text-left transition-colors ${
                  documentTier === 'ultra'
                    ? 'border-rose-600 bg-rose-50/70 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                    : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
                }`}
              >
                <Crown
                  className={`mt-0.5 h-4 w-4 shrink-0 ${
                    documentTier === 'ultra'
                      ? 'text-rose-600 dark:text-rose-400'
                      : 'text-slate-400'
                  }`}
                  aria-hidden="true"
                />
                <span className="min-w-0">
                  <span className="block text-xs font-bold">{t('Ultra')}</span>
                  <span className="mt-0.5 block text-[11px] leading-snug text-slate-500 dark:text-slate-400">
                    {t('3.0× print-grade precision')}
                  </span>
                </span>
              </button>
            </div>
          </fieldset>

          {isToImage && (
            <fieldset>
              <legend className="text-xs font-semibold text-slate-600 dark:text-slate-300">
                {formats.includes('pdf') ? t('Multi-Page Image Output') : t('Multiple Image Output')}
              </legend>
              <div className="mt-2 grid grid-cols-1 gap-2 sm:grid-cols-2 md:max-w-lg">
                <button
                  type="button"
                  aria-pressed={imageOutputMode === 'individual'}
                  onClick={() => {
                    setImageOutputMode('individual');
                    setResult(null);
                  }}
                  className={`flex items-start gap-2 rounded-lg border p-2.5 text-left transition-colors ${
                    imageOutputMode === 'individual'
                      ? 'border-rose-600 bg-rose-50/70 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                      : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
                  }`}
                >
                  <Images
                    className={`mt-0.5 h-4 w-4 shrink-0 ${
                      imageOutputMode === 'individual'
                        ? 'text-rose-600 dark:text-rose-400'
                        : 'text-slate-400'
                    }`}
                    aria-hidden="true"
                  />
                  <span className="min-w-0">
                    <span className="block text-xs font-bold">{t('Direct Images (No ZIP)')}</span>
                    <span className="mt-0.5 block text-[11px] leading-snug text-slate-500 dark:text-slate-400">
                      {t('Save .{ext} files directly right away', { ext: toFormat })}
                    </span>
                  </span>
                </button>

                <button
                  type="button"
                  aria-pressed={imageOutputMode === 'zip'}
                  onClick={() => {
                    setImageOutputMode('zip');
                    setResult(null);
                  }}
                  className={`flex items-start gap-2 rounded-lg border p-2.5 text-left transition-colors ${
                    imageOutputMode === 'zip'
                      ? 'border-rose-600 bg-rose-50/70 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                      : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800'
                  }`}
                >
                  <FileArchive
                    className={`mt-0.5 h-4 w-4 shrink-0 ${
                      imageOutputMode === 'zip'
                        ? 'text-rose-600 dark:text-rose-400'
                        : 'text-slate-400'
                    }`}
                    aria-hidden="true"
                  />
                  <span className="min-w-0">
                    <span className="block text-xs font-bold">{t('ZIP Archive (.zip)')}</span>
                    <span className="mt-0.5 block text-[11px] leading-snug text-slate-500 dark:text-slate-400">
                      {t('Bundle all pages in one .zip file')}
                    </span>
                  </span>
                </button>
              </div>
            </fieldset>
          )}
        </div>
      </fieldset>

      <div className="space-y-6">
        {files.length === 0 ? (
          <>
            <DropZone
              accept={acceptAll}
              multiple
              title={t('Drop your {type} or any supported files', { type: FORMAT_META[fromFormat].extension.toUpperCase() })}
              subtitle={t('Accepts PDF, DOCX, PowerPoint (.pptx), Excel (.xlsx, .xls, .csv), Markdown (.md), TXT, PNG, JPG, and WebP — auto-detects on drop')}
              onFilesSelected={(picked) => handleFilesSelected(picked)}
            />

            {/* Quick Local Sample Loaders */}
            <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
              <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
                {t('No file handy? Test offline with a locally generated sample:')}
              </div>
              <div className="mt-2.5 flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={async () => handleFilesSelected([await createSamplePdf('Sample Document', 2)])}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  <Sparkles className="h-3.5 w-3.5 text-rose-600 dark:text-rose-400" aria-hidden="true" />
                  {t('Sample 2-Page PDF')}
                </button>
                <button
                  type="button"
                  onClick={() => handleFilesSelected([createSampleMarkdownFile()])}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  <Sparkles className="h-3.5 w-3.5 text-rose-600 dark:text-rose-400" aria-hidden="true" />
                  {t('Sample Markdown (.md)')}
                </button>
                <button
                  type="button"
                  onClick={async () => handleFilesSelected([await createSampleImageFile()])}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  <Sparkles className="h-3.5 w-3.5 text-rose-600 dark:text-rose-400" aria-hidden="true" />
                  {t('Sample PNG Image')}
                </button>
                <button
                  type="button"
                  onClick={async () => handleFilesSelected([await createSampleScannedPdf()])}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  <Sparkles className="h-3.5 w-3.5 text-amber-600 dark:text-amber-400" aria-hidden="true" />
                  {t('Sample Scanned PDF')}
                </button>
              </div>
            </div>
          </>
        ) : (
          <fieldset
            disabled={processing}
            className="min-w-0 rounded-xl border border-slate-200 bg-white p-6 dark:border-slate-800 dark:bg-[#131A26]"
          >
            <SelectedFiles
              files={files}
              subtitle={t('Detected source format: {format}', {
                format: [...new Set(formats)].map((format) => FORMAT_META[format].label).join(', '),
              })}
              accept={acceptAll}
              skippedNote={skippedNote}
              onAdd={(more) => handleFilesSelected(more, files)}
              onRemove={(idx) => handleFilesSelected([], files.filter((_, i) => i !== idx))}
              onRename={(idx, typed) => void handleRename(idx, typed)}
              onReset={handleReset}
            />

            {files.length > 1 && (isBatch || isImageToPdf) && (
              <p className="mt-2 text-xs text-slate-600 dark:text-slate-300">
                {isBatch
                  ? t('Each file is converted on its own. You can download them one by one or all together.')
                  : t('All pictures go into one PDF, in this order.')}
              </p>
            )}

            {/* Target Format Buttons */}
            <div className="mt-5 border-t border-slate-100 pt-5 dark:border-slate-800">
              <div className="text-xs font-semibold text-slate-600 dark:text-slate-300">
                {t('Convert To')}
              </div>
              <div className="mt-2.5 flex flex-wrap gap-2">
                {availableTargets.map((target) => {
                  const active = toFormat === target;
                  return (
                    <button
                      key={target}
                      type="button"
                      onClick={() => {
                        setToFormat(target);
                        setResult(null);
                        setError(null);
                      }}
                      className={`rounded-lg border px-4 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                        active
                          ? 'border-rose-600 bg-rose-600 text-white'
                          : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700'
                      }`}
                    >
                      {FORMAT_META[target].label}
                    </button>
                  );
                })}
              </div>

              {isImageToPdf && (
                <div className="mt-4">
                  <div className="text-xs font-semibold text-slate-600 dark:text-slate-300">
                    {t('PDF Page Size')}
                  </div>
                  <div className="mt-2 inline-flex rounded-lg bg-slate-100 p-1 dark:bg-slate-900">
                    <button
                      type="button"
                      onClick={() => {
                        setImagePageSize('a4');
                        setResult(null);
                      }}
                      className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors ${
                        imagePageSize === 'a4'
                          ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                          : 'text-slate-600 hover:text-slate-900 dark:text-slate-400'
                      }`}
                    >
                      {t('A4 Page (Centered)')}
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setImagePageSize('fit');
                        setResult(null);
                      }}
                      className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors ${
                        imagePageSize === 'fit'
                          ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                          : 'text-slate-600 hover:text-slate-900 dark:text-slate-400'
                      }`}
                    >
                      {t('Fit to Image Size')}
                    </button>
                  </div>
                </div>
              )}
            </div>

            <div className="mt-6 flex justify-end border-t border-slate-100 pt-5 dark:border-slate-800">
              <button
                type="button"
                onClick={handleConvert}
                disabled={processing}
                className="inline-flex items-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
              >
                <RefreshCw className="h-4 w-4" aria-hidden="true" />
                {t('Convert Now')}
              </button>
            </div>
          </fieldset>
        )}

        <ResultCard
          processing={processing}
          progress={progress}
          statusMessage={statusMsg}
          error={error}
          result={result}
          onReset={handleReset}
          enableRichPreview
        />
      </div>
    </section>
  );
};

