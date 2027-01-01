import React, { useCallback, useEffect, useRef, useState } from 'react';
import { Minimize2 } from 'lucide-react';
import { runBatch } from '../utils/batch';
import { formatFileSize } from '../utils/formatters';
import {
  COMPRESSION_PRESETS,
  type CompressionLevel,
  DEFAULT_COMPRESSION_LEVEL,
  parseSizeLimit,
} from '../utils/compressionPresets';
import {
  type CompressionOutput,
  type ConversionOutput,
  type ExtremeQuestion,
  compressPdfFile,
  getPdfPageCount,
} from '../utils/pdfEngine';
import { createSampleScannedPdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { ExtremeQuestionWindow } from './ExtremeQuestion';
import { ResultCard } from './ResultCard';
import { SelectedFiles } from './SelectedFiles';
import { StepHeader } from './StepHeader';
import { useError } from '../utils/useError';
import { type Report, useJob } from '../utils/useJob';
import { renameFile, renameResult } from '../utils/renameFile';
import { t } from '../utils/i18n';

interface CompressToolProps {
  /** Finished PDFs passed on by another tool. */
  initialFiles?: File[];
  /** Opens with the size limit switched on. */
  startWithLimit?: boolean;
  onBack: () => void;
}

export const CompressTool: React.FC<CompressToolProps> = ({ initialFiles, startWithLimit = false, onBack }) => {
  const [files, setFiles] = useState<File[]>([]);
  const [pageCounts, setPageCounts] = useState<Map<File, number>>(new Map());
  const [skippedNote, setSkippedNote] = useState('');
  const [level, setLevel] = useState<CompressionLevel>(DEFAULT_COMPRESSION_LEVEL);
  const [hasLimit, setHasLimit] = useState(startWithLimit);
  const [limitText, setLimitText] = useState('5');
  const [error, setError, troubles] = useError();
  const { processing, progress, statusMsg, run, cancel } = useJob(setError, files);
  const [result, setResult] = useState<ConversionOutput | CompressionOutput | null>(null);

  const addFiles = async (picked: File[]) => {
    const pdfs = picked.filter((file) => file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf'));
    if (pdfs.length === 0) {
      setError(t('Please select a valid PDF (.pdf) file.'));
      return;
    }
    const skipped = picked.filter((file) => !pdfs.includes(file)).map((file) => file.name);
    setSkippedNote(skipped.length > 0 ? t('Not added, because these are not PDF files: {names}.', { names: skipped.join(', ') }) : '');
    setFiles((prev) => [...prev, ...pdfs]);
    setResult(null);
    setError(null);
    for (const file of pdfs) {
      try {
        const count = await getPdfPageCount(file);
        setPageCounts((prev) => new Map(prev).set(file, count));
      } catch {
        // Ignore preview count error
      }
    }
  };

  useEffect(() => {
    if (initialFiles) void addFiles(initialFiles);
  }, []);

  const handleSample = async () => {
    const sample = await createSampleScannedPdf();
    await addFiles([sample]);
  };

  // The job waits for the answer to this question.
  const [question, setQuestion] = useState<ExtremeQuestion | null>(null);
  const answerRef = useRef<((goOn: boolean) => void) | null>(null);
  const answer = useCallback(
    (goOn: boolean) => {
      if (!goOn) cancel();
      setQuestion(null);
      answerRef.current?.(goOn);
      answerRef.current = null;
    },
    [cancel]
  );
  // A job must not wait forever, with the whole file in memory, for someone who left.
  useEffect(() => () => answerRef.current?.(false), []);

  const limitMb = parseSizeLimit(limitText);
  const chooseLimit = (text = limitText) => {
    setLimitText(text);
    setHasLimit(true);
    setResult(null);
  };

  const handleCompress = async () => {
    if (files.length === 0) return;
    setResult(null);
    let agreed = false;
    const ask = async (next: ExtremeQuestion) => {
      agreed ||= await new Promise<boolean>((resolve) => {
        answerRef.current = resolve;
        setQuestion(next);
      });
      return agreed;
    };
    const compress = (file: File, onProgress: Report) =>
      compressPdfFile(file, level, onProgress, hasLimit ? limitMb : undefined, ask);
    await run<ConversionOutput | CompressionOutput>(
      t('Starting compression...'),
      (report) =>
        files.length === 1
          ? compress(files[0], report)
          : runBatch(files, compress, { zipName: 'compressed-pdfs.zip' }, report),
      setResult,
      t('Failed to compress PDF.')
    );
  };

  const handleRename = async (index: number, typed: string) => {
    const renamed = renameFile(files[index], typed);
    if (!renamed) return;
    setFiles(files.map((file, i) => (i === index ? renamed : file)));
    const count = pageCounts.get(files[index]);
    if (count !== undefined) setPageCounts(new Map(pageCounts).set(renamed, count));
    if (!result) return;
    const next = await renameResult(result, files, index, renamed.name);
    // Unless something newer took its place meanwhile.
    setResult((now) => (now === result ? (next ?? null) : now));
  };

  const handleReset = () => {
    setFiles([]);
    setPageCounts(new Map());
    setSkippedNote('');
    setResult(null);
    setError(null);
  };

  const currentStep: 1 | 2 | 3 = result ? 3 : files.length > 0 ? 2 : 1;

  return (
    <section className="mx-auto max-w-4xl px-4 py-8 sm:px-6">
      <StepHeader
        title={t('Compress PDF')}
        description={t('Reduce PDF file size locally on your device. See original vs. compressed size before downloading.')}
        currentStep={currentStep}
        step2Label={t('Pick Compression Level')}
        onBack={onBack}
      />

      <div className="space-y-6">
        {files.length === 0 ? (
          <DropZone
            accept=".pdf,application/pdf"
            multiple
            title={t('Drop one or more PDF files to compress')}
            subtitle={t('Choose Gentle, Balanced, Strong, or Compact compression with instant size comparison')}
            onFilesSelected={(picked) => void addFiles(picked)}
            sampleLabel={t('Try with Sample Image PDF')}
            onUseSample={handleSample}
          />
        ) : (
          <fieldset
            disabled={processing}
            className="min-w-0 rounded-xl border border-slate-200 bg-white p-6 dark:border-slate-800 dark:bg-[#131A26]"
          >
            <SelectedFiles
              files={files}
              subtitle={t('Original size: {size}', {
                size: formatFileSize(files.reduce((sum, file) => sum + file.size, 0)),
              })}
              accept=".pdf,application/pdf"
              pageCounts={pageCounts}
              skippedNote={skippedNote}
              onAdd={(more) => void addFiles(more)}
              onRemove={(idx) => {
                setFiles((prev) => prev.filter((_, i) => i !== idx));
                setResult(null);
              }}
              onRename={(idx, typed) => void handleRename(idx, typed)}
              onReset={handleReset}
            />

            <div className="mt-5">
              <h2 className="text-sm font-semibold text-slate-800 dark:text-slate-200">
                {t('Compression Level')}
              </h2>
              <div className="mt-3 grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
                {COMPRESSION_PRESETS.map((opt) => {
                  const active = !hasLimit && level === opt.id;
                  return (
                    <button
                      key={opt.id}
                      type="button"
                      aria-pressed={active}
                      onClick={() => {
                        setLevel(opt.id);
                        setHasLimit(false);
                        setResult(null);
                      }}
                      className={`rounded-xl border p-4 text-left transition-colors ${
                        active
                          ? 'border-rose-500 bg-rose-50/60 dark:border-rose-500 dark:bg-rose-950/30'
                          : 'border-slate-200 bg-white hover:border-slate-300 dark:border-slate-800 dark:bg-slate-900/60 dark:hover:border-slate-700'
                      }`}
                    >
                      <div className="text-sm font-bold text-slate-900 dark:text-white">
                        {opt.title}
                      </div>
                      <p className="mt-1 text-xs leading-relaxed text-slate-600 dark:text-slate-400">
                        {opt.subtitle}
                      </p>
                    </button>
                  );
                })}
              </div>

              <div
                data-testid="size-limit"
                className={`mt-3 flex flex-wrap items-center justify-between gap-x-6 gap-y-3 rounded-xl border p-4 transition-colors ${
                  hasLimit
                    ? 'border-rose-500 bg-rose-50/60 dark:border-rose-500 dark:bg-rose-950/30'
                    : 'border-slate-200 bg-white hover:border-slate-300 dark:border-slate-800 dark:bg-slate-900/60 dark:hover:border-slate-700'
                }`}
              >
                <button
                  type="button"
                  aria-pressed={hasLimit}
                  onClick={() => chooseLimit()}
                  className="min-w-0 flex-1 basis-64 text-left"
                >
                  <span className="block text-sm font-bold text-slate-900 dark:text-white">
                    {t('Under a size limit')}
                  </span>
                  <span className="mt-1 block text-xs leading-relaxed text-slate-600 dark:text-slate-400">
                    {t('For email and upload limits. The app keeps the best quality that fits.')}
                  </span>
                </button>
                <div className="flex flex-wrap items-center gap-2">
                  {['2', '5', '10', '20'].map((mb) => (
                    <button
                      key={mb}
                      type="button"
                      aria-pressed={hasLimit && limitText === mb}
                      onClick={() => chooseLimit(mb)}
                      className={`h-9 rounded-lg border px-3 text-xs font-semibold tabular-nums transition-colors ${
                        hasLimit && limitText === mb
                          ? 'border-rose-600 bg-rose-600 text-white'
                          : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700'
                      }`}
                    >
                      {t('{n} MB', { n: mb })}
                    </button>
                  ))}
                  <label className="flex items-center gap-1.5 text-xs font-semibold text-slate-600 dark:text-slate-300">
                    {t('Other:')}
                    <input
                      type="text"
                      inputMode="decimal"
                      value={limitText}
                      onChange={(e) => chooseLimit(e.target.value)}
                      onFocus={() => chooseLimit()}
                      className="h-9 w-16 rounded-lg border border-slate-300 bg-white px-2 text-right font-mono text-xs text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
                    />
                    MB
                  </label>
                </div>
                {hasLimit && !limitMb && (
                  <p role="alert" className="w-full text-xs font-medium text-rose-600 dark:text-rose-400">
                    {t('Enter a size in MB, for example 5.')}
                  </p>
                )}
              </div>
            </div>

            <div className="mt-6 flex justify-end border-t border-slate-100 pt-5 dark:border-slate-800">
              <button
                type="button"
                onClick={handleCompress}
                disabled={processing || (hasLimit && !limitMb)}
                className="inline-flex items-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
              >
                <Minimize2 className="h-4 w-4" aria-hidden="true" />
                {t('Compress PDF')}
              </button>
            </div>
          </fieldset>
        )}

        <ResultCard
          processing={processing}
          progress={progress}
          statusMessage={statusMsg}
          error={error}
          troubles={troubles}
          result={result}
          onReset={handleReset}
          onCancel={cancel}
          enableRichPreview
        />
      </div>
      {question && <ExtremeQuestionWindow question={question} isBatch={files.length > 1} onAnswer={answer} />}
    </section>
  );
};
