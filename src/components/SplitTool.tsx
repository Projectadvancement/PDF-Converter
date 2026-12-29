import React, { useCallback, useRef, useState } from 'react';
import { Check, RotateCw, Scissors, Trash2 } from 'lucide-react';
import { formatFileSize, parsePageRanges } from '../utils/formatters';
import {
  type ConversionOutput,
  type PageThumbnail,
  renderPdfThumbnails,
  splitOrModifyPdf,
} from '../utils/pdfEngine';
import { createSamplePdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { ResultCard } from './ResultCard';
import { StepHeader } from './StepHeader';
import { errorText } from '../utils/errorText';
import { t } from '../utils/i18n';

interface SplitToolProps {
  onBack: () => void;
}

interface PageCardProps {
  thumb: PageThumbnail;
  isSelected: boolean;
  rotation: number;
  onToggle: (page: number) => void;
  onRotate: (page: number) => void;
}

/** Drawn again only when something about this page changes: a long PDF has thousands of them. */
const PageCard = React.memo<PageCardProps>(({ thumb, isSelected, rotation, onToggle, onRotate }) => (
  <div
    className={`rounded-xl border p-2.5 transition-colors ${
      isSelected
        ? 'border-rose-500 bg-rose-50/40 dark:border-rose-500 dark:bg-rose-950/20'
        : 'border-slate-200 bg-slate-50/60 opacity-65 dark:border-slate-800 dark:bg-slate-900/50'
    }`}
  >
    <button
      type="button"
      onClick={() => onToggle(thumb.pageNumber)}
      aria-pressed={isSelected}
      aria-label={t(
        isSelected ? 'Page {page}: Included. Click to toggle.' : 'Page {page}: Excluded. Click to toggle.',
        { page: thumb.pageNumber }
      )}
      className="relative flex h-44 w-full items-center justify-center overflow-hidden rounded-lg bg-white p-2 dark:bg-slate-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-rose-500"
    >
      <img
        src={thumb.dataUrl}
        alt={t('Page {page} preview', { page: thumb.pageNumber })}
        style={{ transform: `rotate(${rotation}deg)` }}
        className="max-h-full max-w-full object-contain shadow-xs transition-transform duration-150"
      />
      <span
        className={`absolute top-2 right-2 flex h-6 w-6 items-center justify-center rounded-full text-xs font-bold ${
          isSelected
            ? 'bg-rose-600 text-white'
            : 'bg-slate-200 text-slate-600 dark:bg-slate-800 dark:text-slate-400'
        }`}
      >
        {isSelected ? <Check className="h-3.5 w-3.5" /> : <Trash2 className="h-3 w-3" />}
      </span>
    </button>

    <div className="mt-2 flex items-center justify-between px-1">
      <span className="text-xs font-semibold tabular-nums text-slate-700 dark:text-slate-200">
        {t('Page {page}', { page: thumb.pageNumber })}
        {rotation > 0 ? ` (${rotation}°)` : ''}
      </span>

      <button
        type="button"
        onClick={() => onRotate(thumb.pageNumber)}
        aria-label={t('Rotate page {page} 90 degrees', { page: thumb.pageNumber })}
        title={t('Rotate 90° clockwise')}
        className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-200/70 dark:text-slate-300 dark:hover:bg-slate-800"
      >
        <RotateCw className="h-3.5 w-3.5" aria-hidden="true" />
        {t('Rotate')}
      </button>
    </div>
  </div>
));

export const SplitTool: React.FC<SplitToolProps> = ({ onBack }) => {
  const [file, setFile] = useState<File | null>(null);
  const [thumbnails, setThumbnails] = useState<PageThumbnail[]>([]);
  const [totalPages, setTotalPages] = useState(0);
  const loadIdRef = useRef(0);
  const [loadingThumbs, setLoadingThumbs] = useState(false);
  const [thumbProgress, setThumbProgress] = useState(0);
  const [selectedPages, setSelectedPages] = useState<number[]>([]);
  const [rotations, setRotations] = useState<Record<number, number>>({});
  const [rangeInput, setRangeInput] = useState('');
  const [rangeError, setRangeError] = useState<string | null>(null);
  const [outputMode, setOutputMode] = useState<'extract-single' | 'split-zip'>('extract-single');

  const [processing, setProcessing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [statusMsg, setStatusMsg] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<ConversionOutput | null>(null);

  const loadPdf = async (files: File[]) => {
    const picked = files[0];
    if (!picked) return;
    if (picked.type !== 'application/pdf' && !picked.name.toLowerCase().endsWith('.pdf')) {
      setError(t('Please choose a valid PDF (.pdf) file.'));
      return;
    }

    const loadId = ++loadIdRef.current;
    setFile(picked);
    setThumbnails([]);
    setTotalPages(0);
    setSelectedPages([]);
    setRotations({});
    setRangeInput('');
    setRangeError(null);
    setError(null);
    setResult(null);
    setLoadingThumbs(true);
    setThumbProgress(0);

    // Shown in groups: redrawing the list after each page of a long PDF would take longer than reading it.
    let waiting: PageThumbnail[] = [];
    let lastShown = 0;
    const showWaiting = () => {
      const group = waiting;
      waiting = [];
      lastShown = Date.now();
      setThumbnails((prev) => [...prev, ...group]);
    };

    try {
      await renderPdfThumbnails(picked, (pct, thumb, total) => {
        // Another file was opened meanwhile: stop, so its pages do not mix with these.
        if (loadId !== loadIdRef.current) throw new Error('Replaced by another file.');
        waiting.push(thumb);
        if (Date.now() - lastShown > 500) {
          setThumbProgress(pct);
          showWaiting();
        }
        if (thumb.pageNumber === 1) {
          setTotalPages(total);
          setSelectedPages(Array.from({ length: total }, (_, i) => i + 1));
          setRangeInput(total > 1 ? `1-${total}` : '1');
        }
      });
    } catch (err) {
      if (loadId !== loadIdRef.current) return;
      setError(errorText(err, t('Failed to read PDF pages.')));
    } finally {
      if (loadId === loadIdRef.current) {
        showWaiting();
        setLoadingThumbs(false);
      }
    }
  };

  const handleLoadSample = async () => {
    const sample = await createSamplePdf('Sample Multi-Page Report', 4);
    await loadPdf([sample]);
  };

  const togglePage = useCallback((pageNum: number) => {
    setRangeError(null);
    setResult(null);
    setSelectedPages((prev) => {
      const exists = prev.includes(pageNum);
      const next = exists ? prev.filter((p) => p !== pageNum) : [...prev, pageNum].sort((a, b) => a - b);
      setRangeInput(next.join(', '));
      return next;
    });
  }, []);

  const rotatePage = useCallback((pageNum: number) => {
    setResult(null);
    setRotations((prev) => ({
      ...prev,
      [pageNum]: ((prev[pageNum] ?? 0) + 90) % 360,
    }));
  }, []);

  const applyRange = (): number[] | null => {
    if (totalPages === 0) return null;
    const parsed = parsePageRanges(rangeInput, totalPages);
    if (parsed.error) {
      setRangeError(parsed.error);
      return null;
    }
    setRangeError(null);
    setResult(null);
    setSelectedPages(parsed.pages);
    return parsed.pages;
  };

  const handleExport = async () => {
    if (!file) return;
    // Uses what is typed in the range box, even if "Apply Range" was not pressed.
    const pages = applyRange();
    if (!pages) return;
    setProcessing(true);
    setProgress(10);
    setStatusMsg(t('Preparing pages...'));
    setError(null);
    setResult(null);

    try {
      const out = await splitOrModifyPdf(
        file,
        {
          selectedPages: pages,
          rotations,
          mode: outputMode,
        },
        (pct, msg) => {
          setProgress(pct);
          setStatusMsg(msg);
        }
      );
      setResult(out);
    } catch (err) {
      setError(errorText(err, t('Failed to split PDF.')));
    } finally {
      setProcessing(false);
    }
  };

  const handleReset = () => {
    loadIdRef.current++;
    setLoadingThumbs(false);
    setFile(null);
    setThumbnails([]);
    setTotalPages(0);
    setSelectedPages([]);
    setRotations({});
    setRangeInput('');
    setRangeError(null);
    setError(null);
    setResult(null);
    setProgress(0);
    setStatusMsg('');
  };

  const included = new Set(selectedPages);
  const currentStep: 1 | 2 | 3 = result ? 3 : file ? 2 : 1;

  return (
    <section className="mx-auto max-w-5xl px-4 py-8 sm:px-6">
      <StepHeader
        title={t('Split, Rotate & Delete PDF Pages')}
        description={t('Click page thumbnails to keep or exclude them, rotate pages, or enter ranges like 1-3, 5.')}
        currentStep={currentStep}
        step2Label={t('Select & Rotate Pages')}
        onBack={onBack}
      />

      <div className="space-y-6">
        {!file ? (
          <DropZone
            accept=".pdf,application/pdf"
            title={t('Drop a PDF to split or organize pages')}
            subtitle={t('Visual page thumbnails let you extract ranges, delete unwanted pages, or rotate pages')}
            onFilesSelected={loadPdf}
            sampleLabel={t('Try with 4-Page Sample PDF')}
            onUseSample={handleLoadSample}
          />
        ) : (
          <fieldset
            disabled={processing}
            className="min-w-0 rounded-xl border border-slate-200 bg-white p-6 dark:border-slate-800 dark:bg-[#131A26]"
          >
            {/* File & Range Toolbar */}
            <div className="flex flex-col gap-4 border-b border-slate-100 pb-5 dark:border-slate-800 lg:flex-row lg:items-end lg:justify-between">
              <div>
                <div className="text-sm font-bold text-slate-900 dark:text-white">{file.name}</div>
                <div className="mt-0.5 text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                  {formatFileSize(file.size)}
                  <span className="mx-1.5" aria-hidden="true">
                    ·
                  </span>
                  {t('{n} of {total} pages selected', { n: selectedPages.length, total: totalPages })}
                </div>
              </div>

              <div className="flex flex-wrap items-end gap-3">
                <div>
                  <label
                    htmlFor="page-range-input"
                    className="block text-xs font-semibold text-slate-600 dark:text-slate-300"
                  >
                    {t('Page Range (e.g. 1-3, 5)')}
                  </label>
                  <div className="mt-1 flex items-center gap-2">
                    <input
                      id="page-range-input"
                      type="text"
                      value={rangeInput}
                      onChange={(e) => {
                        setRangeInput(e.target.value);
                        setResult(null);
                        // Keeps the marked pages and the button's page count in step with the typing.
                        const typed = parsePageRanges(e.target.value, totalPages);
                        if (!typed.error) {
                          setSelectedPages(typed.pages);
                          setRangeError(null);
                        }
                      }}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') applyRange();
                      }}
                      placeholder="1-3, 5"
                      className="h-9 w-44 rounded-lg border border-slate-300 bg-white px-3 font-mono text-xs text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
                    />
                    <button
                      type="button"
                      onClick={applyRange}
                      className="h-9 rounded-lg border border-slate-200 bg-slate-50 px-3 text-xs font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                    >
                      {t('Apply Range')}
                    </button>
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() => {
                    setSelectedPages(Array.from({ length: totalPages }, (_, i) => i + 1));
                    setRangeInput(totalPages > 1 ? `1-${totalPages}` : '1');
                    setRangeError(null);
                    setResult(null);
                  }}
                  className="h-9 rounded-lg px-2.5 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800"
                >
                  {t('Select All')}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setSelectedPages([]);
                    setRangeInput('');
                    setRangeError(null);
                    setResult(null);
                  }}
                  className="h-9 rounded-lg px-2.5 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800"
                >
                  {t('Deselect All')}
                </button>
                <button
                  type="button"
                  onClick={handleReset}
                  className="h-9 rounded-lg px-2.5 text-xs font-medium text-rose-600 hover:bg-rose-50 dark:text-rose-400 dark:hover:bg-rose-950/40"
                >
                  {t('Change File')}
                </button>
              </div>
            </div>

            {rangeError && (
              <p className="mt-3 text-xs font-medium text-rose-600 dark:text-rose-400" role="alert">
                {rangeError}
              </p>
            )}

            {loadingThumbs && (
              <div className="mt-4 flex items-center justify-between rounded-lg bg-slate-50 px-4 py-2.5 text-xs text-slate-600 dark:bg-slate-900 dark:text-slate-300">
                <span>{t('Rendering page thumbnails locally...')}</span>
                <span className="font-mono tabular-nums">{thumbProgress}%</span>
              </div>
            )}

            {/* Visual Page Thumbnails Grid */}
            <div className="mt-5 grid grid-cols-2 gap-4 sm:grid-cols-3 md:grid-cols-4">
              {thumbnails.map((thumb) => (
                <PageCard
                  key={thumb.pageNumber}
                  thumb={thumb}
                  isSelected={included.has(thumb.pageNumber)}
                  rotation={rotations[thumb.pageNumber] ?? 0}
                  onToggle={togglePage}
                  onRotate={rotatePage}
                />
              ))}
            </div>

            {/* Output Options & Export Action */}
            <div className="mt-6 flex flex-col gap-4 border-t border-slate-100 pt-5 dark:border-slate-800 sm:flex-row sm:items-center sm:justify-between">
              <div className="flex items-center gap-1 rounded-lg bg-slate-100 p-1 dark:bg-slate-900">
                <button
                  type="button"
                  onClick={() => {
                    setOutputMode('extract-single');
                    setResult(null);
                  }}
                  className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                    outputMode === 'extract-single'
                      ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white'
                  }`}
                >
                  {t('Save as 1 PDF')}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setOutputMode('split-zip');
                    setResult(null);
                  }}
                  className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                    outputMode === 'split-zip'
                      ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white'
                  }`}
                >
                  {t('Separate PDFs (ZIP)')}
                </button>
              </div>

              <button
                type="button"
                onClick={handleExport}
                disabled={selectedPages.length === 0 || processing}
                className="inline-flex items-center justify-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white hover:bg-rose-700 disabled:cursor-not-allowed disabled:opacity-50 transition-colors shadow-xs"
              >
                <Scissors className="h-4 w-4" aria-hidden="true" />
                {outputMode === 'split-zip' && selectedPages.length > 1
                  ? t('Split {n} Pages (ZIP)', { n: selectedPages.length })
                  : t(selectedPages.length === 1 ? 'Extract {n} Selected Page' : 'Extract {n} Selected Pages', { n: selectedPages.length })}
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
