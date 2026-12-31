import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { ArrowLeft, ArrowRight, Check, Eye, GripVertical, ListRestart, RotateCw, Scissors, Trash2, Undo2 } from 'lucide-react';
import { arrangePages, formatFileSize, formatPageRanges, parsePageRanges } from '../utils/formatters';
import {
  type ConversionOutput,
  type PageThumbnail,
  renderPdfThumbnails,
  splitOrModifyPdf,
} from '../utils/pdfEngine';
import { createSamplePdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { FileName } from './FileName';
import { FilePreview } from './FilePreview';
import { ResultCard } from './ResultCard';
import { StepHeader } from './StepHeader';
import { errorText } from '../utils/errorText';
import { renameFile, renameResult } from '../utils/renameFile';
import { t } from '../utils/i18n';

interface SplitToolProps {
  /** A finished PDF passed on by another tool. */
  initialFiles?: File[];
  onBack: () => void;
}

interface PageCardProps {
  thumb: PageThumbnail;
  isSelected: boolean;
  rotation: number;
  isFirst: boolean;
  isLast: boolean;
  onToggle: (page: number) => void;
  onPreview: (page: number) => void;
  onRotate: (page: number) => void;
  onMove: (page: number, delta: -1 | 1) => void;
  onDrag: (page: number | null) => void;
  onDrop: (page: number) => void;
}

/** Drawn again only when something about this page changes: a long PDF has thousands of them. */
const PageCard = React.memo<PageCardProps>((props) => {
  const { thumb, isSelected, rotation, isFirst, isLast, onToggle, onPreview, onRotate, onMove, onDrag, onDrop } = props;
  const [isTarget, setIsTarget] = useState(false);
  return (
    <div
      data-testid="page-card"
      draggable
      onDragStart={(e) => {
        e.dataTransfer.effectAllowed = 'move';
        onDrag(thumb.pageNumber);
      }}
      onDragEnd={() => onDrag(null)}
      onDragOver={(e) => {
        // Files dragged in from outside are not pages.
        if (e.dataTransfer.types.includes('Files')) return;
        e.preventDefault();
        setIsTarget(true);
      }}
      onDragLeave={() => setIsTarget(false)}
      onDrop={(e) => {
        e.preventDefault();
        setIsTarget(false);
        onDrop(thumb.pageNumber);
      }}
      className={`relative cursor-grab rounded-xl border p-2.5 transition-colors ${isTarget ? 'ring-2 ring-rose-500' : ''} ${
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
          draggable={false}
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

      <button
        type="button"
        onClick={() => onPreview(thumb.pageNumber)}
        aria-label={t('Preview page {page}', { page: thumb.pageNumber })}
        title={t('Show Preview')}
        className="absolute top-4 left-4 rounded-lg bg-white/90 p-1.5 text-slate-500 shadow-xs ring-1 ring-slate-200 hover:bg-indigo-50 hover:text-indigo-600 dark:bg-slate-800/90 dark:text-slate-300 dark:ring-slate-700 dark:hover:bg-indigo-950 dark:hover:text-indigo-400"
      >
        <Eye className="h-4 w-4" aria-hidden="true" />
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

      <div className="mt-1 flex items-center justify-between text-slate-600 dark:text-slate-300">
        <button
          type="button"
          onClick={() => onMove(thumb.pageNumber, -1)}
          disabled={isFirst}
          aria-label={t('Move page {page} earlier', { page: thumb.pageNumber })}
          className="rounded-md p-1.5 hover:bg-slate-200/70 disabled:opacity-30 dark:hover:bg-slate-800"
        >
          <ArrowLeft className="h-3.5 w-3.5" />
        </button>
        <GripVertical className="h-4 w-4 rotate-90 text-slate-400 dark:text-slate-500" aria-hidden="true" />
        <button
          type="button"
          onClick={() => onMove(thumb.pageNumber, 1)}
          disabled={isLast}
          aria-label={t('Move page {page} later', { page: thumb.pageNumber })}
          className="rounded-md p-1.5 hover:bg-slate-200/70 disabled:opacity-30 dark:hover:bg-slate-800"
        >
          <ArrowRight className="h-3.5 w-3.5" />
        </button>
      </div>
    </div>
  );
});

type OutputMode = 'extract-single' | 'split-zip' | 'every-n';
/** What Undo goes back to. */
interface PagesStep {
  pages: { order: number[]; kept: Set<number> };
  rotations: Record<number, number>;
}
const MAX_STEPS = 100;

const sameStep = (a: PagesStep, b: PagesStep) =>
  a.pages.order.every((page, i) => page === b.pages.order[i]) &&
  a.pages.kept.size === b.pages.kept.size &&
  [...a.pages.kept].every((page) => b.pages.kept.has(page)) &&
  a.pages.order.every((page) => (a.rotations[page] ?? 0) === (b.rotations[page] ?? 0));

const NO_PAGES = { order: [], kept: new Set<number>() };

export const SplitTool: React.FC<SplitToolProps> = ({ initialFiles, onBack }) => {
  const [file, setFile] = useState<File | null>(null);
  const [thumbnails, setThumbnails] = useState<PageThumbnail[]>([]);
  const [totalPages, setTotalPages] = useState(0);
  const loadIdRef = useRef(0);
  const [loadingThumbs, setLoadingThumbs] = useState(false);
  const [thumbProgress, setThumbProgress] = useState(0);
  /** All pages as they are shown. The kept ones go into the new file in this order. */
  const [pages, setPages] = useState<{ order: number[]; kept: Set<number> }>(NO_PAGES);
  const draggedPage = useRef<number | null>(null);
  const [rotations, setRotations] = useState<Record<number, number>>({});
  const [rangeInput, setRangeInput] = useState('');
  const [rangeError, setRangeError] = useState<string | null>(null);
  const [outputMode, setOutputMode] = useState<OutputMode>('extract-single');
  const [everyText, setEveryText] = useState('2');
  const [previewPage, setPreviewPage] = useState<number | null>(null);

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
    setPages(NO_PAGES);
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
          keepAll(total);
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

  useEffect(() => {
    if (initialFiles) void loadPdf(initialFiles);
  }, []);

  const handleLoadSample = async () => {
    const sample = await createSamplePdf('Sample Multi-Page Report', 4);
    await loadPdf([sample]);
  };

  /** Changes the cards, and writes the same into the range box. */
  const changePages = useCallback((change: (prev: typeof pages) => typeof pages) => {
    isTyping.current = false;
    setRangeError(null);
    setResult(null);
    setPages((prev) => {
      const next = change(prev);
      setRangeInput(formatPageRanges(next.order.filter((page) => next.kept.has(page))));
      return next;
    });
  }, []);

  const keepAll = (total: number) =>
    changePages(() => {
      const order = Array.from({ length: total }, (_, i) => i + 1);
      return { order, kept: new Set(order) };
    });

  /** Shows what was typed: these pages, in this order. */
  const showTyped = (typed: number[]) => setPages({ order: arrangePages(typed, totalPages), kept: new Set(typed) });

  const togglePage = useCallback(
    (page: number) =>
      changePages(({ order, kept }) => {
        const next = new Set(kept);
        if (!next.delete(page)) next.add(page);
        return { order, kept: next };
      }),
    []
  );

  const movePage = useCallback(
    (page: number, targetIndex: (order: number[]) => number) =>
      changePages(({ order, kept }) => {
        const target = targetIndex(order);
        if (target < 0 || target >= order.length) return { order, kept };
        const next = order.filter((other) => other !== page);
        next.splice(target, 0, page);
        return { order: next, kept };
      }),
    []
  );
  const stepPage = useCallback(
    (page: number, delta: -1 | 1) => movePage(page, (order) => order.indexOf(page) + delta),
    []
  );
  const dragPage = useCallback((page: number | null) => {
    draggedPage.current = page;
  }, []);
  const dropPage = useCallback((onto: number) => {
    const page = draggedPage.current;
    if (page !== null && page !== onto) movePage(page, (order) => order.indexOf(onto));
  }, []);

  const rotatePage = useCallback((pageNum: number) => {
    isTyping.current = false;
    setResult(null);
    setRotations((prev) => ({
      ...prev,
      [pageNum]: ((prev[pageNum] ?? 0) + 90) % 360,
    }));
  }, []);

  const rotateAll = () => {
    isTyping.current = false;
    setResult(null);
    setRotations((prev) => Object.fromEntries(pages.order.map((page) => [page, ((prev[page] ?? 0) + 90) % 360])));
  };

  const applyRange = (): number[] | null => {
    if (totalPages === 0) return null;
    const parsed = parsePageRanges(rangeInput, totalPages);
    if (parsed.error) {
      setRangeError(parsed.error);
      return null;
    }
    setRangeError(null);
    setResult(null);
    showTyped(parsed.pages);
    return parsed.pages;
  };

  const handleExport = async () => {
    if (!file) return;
    // Uses what is typed in the range box, even if "Apply Range" was not pressed.
    const chosen = applyRange();
    if (!chosen) return;
    setProcessing(true);
    setProgress(10);
    setStatusMsg(t('Preparing pages...'));
    setError(null);
    setResult(null);

    try {
      const out = await splitOrModifyPdf(
        file,
        {
          selectedPages: chosen,
          rotations,
          mode: outputMode === 'extract-single' ? 'extract-single' : 'split-zip',
          pagesPerFile: outputMode === 'every-n' ? every : 1,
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

  const handleRename = async (typed: string) => {
    const renamed = file && renameFile(file, typed);
    if (!renamed) return;
    setFile(renamed);
    if (!result) return;
    const next = await renameResult(result, [file], 0, renamed.name);
    // Unless something newer took its place meanwhile.
    setResult((now) => (now === result ? (next ?? null) : now));
  };

  const handleReset = () => {
    loadIdRef.current++;
    setLoadingThumbs(false);
    setFile(null);
    setThumbnails([]);
    setTotalPages(0);
    setPages(NO_PAGES);
    setRotations({});
    setRangeInput('');
    setRangeError(null);
    setError(null);
    setResult(null);
    setProgress(0);
    setStatusMsg('');
  };

  // Every change of the pages lands here, wherever it came from.
  const [steps, setSteps] = useState<PagesStep[]>([]);
  const lastStep = useRef<PagesStep>({ pages, rotations });
  const isUndoing = useRef(false);
  const isTyping = useRef(false);
  const wasTyping = useRef(false);
  useLayoutEffect(() => {
    const before = lastStep.current;
    const now = { pages, rotations };
    lastStep.current = now;
    const undoing = isUndoing.current;
    isUndoing.current = false;
    if (before.pages.order.length === 0 || pages.order.length === 0) {
      setSteps([]);
      wasTyping.current = false;
      return;
    }
    if (undoing || sameStep(before, now)) return;
    // Typing a range is one step, not one for each letter.
    if (!(isTyping.current && wasTyping.current)) setSteps((prev) => [...prev.slice(1 - MAX_STEPS), before]);
    wasTyping.current = isTyping.current;
  }, [pages, rotations]);

  const undo = () => {
    const step = steps.at(-1);
    if (!step || processing) return;
    isUndoing.current = true;
    wasTyping.current = false;
    setSteps(steps.slice(0, -1));
    setRotations(step.rotations);
    changePages(() => step.pages);
  };
  const undoRef = useRef(undo);
  undoRef.current = undo;
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey || e.key.toLowerCase() !== 'z') return;
      // In a text box, the browser takes back the typing itself.
      if (e.target instanceof HTMLInputElement || document.querySelector('dialog[open]')) return;
      e.preventDefault();
      undoRef.current();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const selectedCount = pages.kept.size;
  const isReordered = pages.order.some((page, i) => page !== i + 1);
  const every = Number(everyText);
  const everyIsValid = Number.isInteger(every) && every >= 1;
  const outputModes: Array<{ id: OutputMode; label: string }> = [
    { id: 'extract-single', label: t('Save as 1 PDF') },
    { id: 'split-zip', label: t('Separate PDFs (ZIP)') },
    { id: 'every-n', label: t('Every {n} pages (ZIP)', { n: everyIsValid ? every : 'N' }) },
  ];
  const pdfCount =
    outputMode === 'extract-single' ? 1 : Math.ceil(selectedCount / (outputMode === 'every-n' && everyIsValid ? every : 1));
  const currentStep: 1 | 2 | 3 = result ? 3 : file ? 2 : 1;

  return (
    <section className="mx-auto max-w-5xl px-4 py-8 sm:px-6">
      <StepHeader
        title={t('Split, Rotate & Delete PDF Pages')}
        description={t('Click pages to keep or exclude them, drag them into a new order, rotate them, or enter ranges like 1-3, 5.')}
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
              <div className="min-w-0 flex-1">
                <div className="text-sm font-bold text-slate-900 dark:text-white">
                  <FileName name={file.name} onRename={(typed) => void handleRename(typed)} />
                </div>
                <div className="mt-0.5 text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                  {formatFileSize(file.size)}
                  <span className="mx-1.5" aria-hidden="true">
                    ·
                  </span>
                  {t('{n} of {total} pages selected', { n: selectedCount, total: totalPages })}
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
                          isTyping.current = true;
                          showTyped(typed.pages);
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
                  onClick={() => changePages(({ order }) => ({ order, kept: new Set(order) }))}
                  className="h-9 rounded-lg px-2.5 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800"
                >
                  {t('Select All')}
                </button>
                <button
                  type="button"
                  onClick={() => changePages(({ order }) => ({ order, kept: new Set() }))}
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

            <div className="mt-4 flex min-h-8 flex-wrap items-center justify-between gap-2 text-xs text-slate-600 dark:text-slate-300">
              <p>{t('Drag a page, or use its arrows, to change the order. The new file follows this order.')}</p>
              <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={undo}
                disabled={steps.length === 0}
                title="Ctrl + Z"
                aria-keyshortcuts="Control+Z Meta+Z"
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
              >
                <Undo2 className="h-3.5 w-3.5" aria-hidden="true" />
                {t('Undo')}
              </button>
              <button
                type="button"
                onClick={rotateAll}
                disabled={loadingThumbs}
                title={t('Rotate 90° clockwise')}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
              >
                <RotateCw className="h-3.5 w-3.5" aria-hidden="true" />
                {t('Rotate All Pages')}
              </button>
              {isReordered && (
                <button
                  type="button"
                  onClick={() => changePages(({ order, kept }) => ({ order: [...order].sort((a, b) => a - b), kept }))}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  <ListRestart className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Original order')}
                </button>
              )}
              </div>
            </div>

            {/* Visual Page Thumbnails Grid */}
            <div className="mt-3 grid grid-cols-2 gap-4 sm:grid-cols-3 md:grid-cols-4">
              {pages.order.map((page, i) => {
                const thumb = thumbnails[page - 1];
                return (
                  thumb && (
                    <PageCard
                      key={page}
                      thumb={thumb}
                      isSelected={pages.kept.has(page)}
                      rotation={rotations[page] ?? 0}
                      isFirst={i === 0}
                      isLast={i === pages.order.length - 1}
                      onToggle={togglePage}
                      onPreview={setPreviewPage}
                      onRotate={rotatePage}
                      onMove={stepPage}
                      onDrag={dragPage}
                      onDrop={dropPage}
                    />
                  )
                );
              })}
            </div>

            {previewPage !== null && (
              <FilePreview
                file={file}
                startPage={previewPage}
                rotations={rotations}
                onClose={() => setPreviewPage(null)}
              />
            )}

            {/* Output Options & Export Action */}
            <div className="mt-6 flex flex-col gap-4 border-t border-slate-100 pt-5 dark:border-slate-800 sm:flex-row sm:items-center sm:justify-between">
              <div>
                <div className="flex flex-wrap items-center gap-1 rounded-lg bg-slate-100 p-1 dark:bg-slate-900">
                  {outputModes.map(({ id, label }) => (
                    <button
                      key={id}
                      type="button"
                      aria-pressed={outputMode === id}
                      onClick={() => {
                        setOutputMode(id);
                        setResult(null);
                      }}
                      className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                        outputMode === id
                          ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                          : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white'
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>
                {outputMode === 'every-n' && (
                  <label className="mt-3 flex items-center gap-2 text-xs font-semibold text-slate-600 dark:text-slate-300">
                    {t('Pages in each PDF:')}
                    <input
                      type="number"
                      min={1}
                      max={totalPages}
                      value={everyText}
                      onChange={(e) => {
                        setEveryText(e.target.value);
                        setResult(null);
                      }}
                      className="h-9 w-20 rounded-lg border border-slate-300 bg-white px-3 font-mono text-sm text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
                    />
                  </label>
                )}
              </div>

              <button
                type="button"
                onClick={handleExport}
                disabled={selectedCount === 0 || processing || (outputMode === 'every-n' && !everyIsValid)}
                className="inline-flex items-center justify-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white hover:bg-rose-700 disabled:cursor-not-allowed disabled:opacity-50 transition-colors shadow-xs"
              >
                <Scissors className="h-4 w-4" aria-hidden="true" />
                {pdfCount > 1
                  ? t('Split into {n} PDFs (ZIP)', { n: pdfCount })
                  : t(selectedCount === 1 ? 'Extract {n} Selected Page' : 'Extract {n} Selected Pages', { n: selectedCount })}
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
