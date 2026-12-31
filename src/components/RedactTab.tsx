import React, { useEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import {
  ChevronLeft,
  ChevronRight,
  CreditCard,
  Eraser,
  Loader2,
  Mail,
  MousePointer2,
  Phone,
  Search,
  ShieldAlert,
  Square,
  Trash2,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { formatFileSize, limitRenderScale, MAX_SCREEN_PIXELS } from '../utils/formatters';
import { troublesOf } from '../utils/fileTrouble';
import { pdfError } from '../utils/loadPdf';
import { openPdf, openPdfForEditing } from '../utils/openPdf';
import type { ProtectOutputResult } from '../utils/protectExtras';
import {
  applyRedactionsToPdf,
  clampRedactBoxRect,
  onlyNewBoxes,
  createSampleRedactPdf,
  describeTextlessPages,
  detectSmartPatternsInDocumentLines,
  extractDocumentTextLines,
  findSearchMatchesInDocumentLines,
  measureLetterWidths,
  type PageExtractedLines,
  type RedactBox,
  type RedactPatternKind,
  resizeRedactBoxRect,
} from '../utils/protectRedact';
import { DropZone } from './DropZone';
import { FileTips } from './FileTips';
import { FileName } from './FileName';
import { JobProgress } from './JobProgress';
import { ProtectPreviewCard } from './ProtectPreviewCard';
import { UndoButton } from './UndoButton';
import { type Phrase, t } from '../utils/i18n';
import { useError } from '../utils/useError';
import { useJob } from '../utils/useJob';
import { useNewName } from '../utils/useNewName';
import { pageOfChange, useUndo } from '../utils/useUndo';

interface RedactTabProps {
  /** A finished PDF passed on by another tool. */
  initialFile: File | null;
  onStepChange: (step: 1 | 2 | 3) => void;
  onMarked: () => void;
}

function releaseCanvas(canvas: HTMLCanvasElement | null) {
  if (!canvas) return;
  canvas.width = 0;
  canvas.height = 0;
}

export const RedactTab: React.FC<RedactTabProps> = ({ initialFile, onStepChange, onMarked }) => {
  const [sourceFile, setSourceFile] = useState<File | null>(initialFile);
  const [totalPages, setTotalPages] = useState<number>(0);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [zoomScale, setZoomScale] = useState<number>(1);
  const [drawMode, setDrawMode] = useState<boolean>(true);
  const [pageLoading, setPageLoading] = useState<boolean>(false);
  const [pageRendering, setPageRendering] = useState<boolean>(false);
  const [docReadyTick, setDocReadyTick] = useState<number>(0);

  // Extracted text lines in RAM (used only for Search & Smart Detect; cleared on reset/unmount)
  const [extractedPages, setExtractedPages] = useState<PageExtractedLines[] | null>(null);
  const [extractingText, setExtractingText] = useState<boolean>(false);

  // Search & Smart Detect controls
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [searchStatusMsg, setSearchStatusMsg] = useState<string | null>(null);
  const [detectStatusMsg, setDetectStatusMsg] = useState<string | null>(null);

  // Reviewable Redact Boxes (RAM-only)
  const { list: boxes, canUndo, change: setBoxes, reset: resetBoxes, undo } = useUndo<RedactBox>();
  const boxesRef = useRef<RedactBox[]>(boxes);
  boxesRef.current = boxes;
  const [selectedBoxId, setSelectedBoxId] = useState<string | null>(null);
  const [draftRect, setDraftRect] = useState<{
    xPct: number;
    yPct: number;
    wPct: number;
    hPct: number;
  } | null>(null);

  // Processing & Result
  const [error, setError, troubles] = useError();
  const { processing, progress, statusMsg, run, cancel } = useJob(setError, sourceFile ? [sourceFile] : []);
  const [result, setResult] = useState<ProtectOutputResult | null>(null);
  const { shownName, named, rename } = useNewName(sourceFile, setResult);

  const pdfDocRef = useRef<pdfjsLib.PDFDocumentProxy | null>(null);
  /** The PDF, also while it is still opening. */
  const openingRef = useRef<Promise<pdfjsLib.PDFDocumentProxy> | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const overlayRef = useRef<HTMLDivElement | null>(null);

  const drawStartRef = useRef<{ xPct: number; yPct: number } | null>(null);
  const boxInteractionRef = useRef<{
    type: 'move' | 'resize';
    boxId: string;
    startClientX: number;
    startClientY: number;
    startRect: { xPct: number; yPct: number; wPct: number; hPct: number };
    hasMoved?: boolean;
  } | null>(null);

  useEffect(() => {
    const step: 1 | 2 | 3 = result ? 3 : sourceFile ? 2 : 1;
    onStepChange(step);
  }, [sourceFile, result, onStepChange]);

  useEffect(() => {
    if (boxes.length > 0) onMarked();
  }, [boxes, onMarked]);

  const destroyEditorDoc = () => {
    const existing = pdfDocRef.current;
    pdfDocRef.current = null;
    if (existing) {
      void existing.cleanup().catch(() => {});
      void existing.loadingTask.destroy().catch(() => {});
    }
    releaseCanvas(canvasRef.current);
  };

  useEffect(() => {
    return () => {
      destroyEditorDoc();
    };
  }, []);

  // Load PDF in RAM when sourceFile changes
  useEffect(() => {
    destroyEditorDoc();
    openingRef.current = null;
    setExtractedPages(null);
    setExtractingText(false);

    if (!sourceFile) {
      setTotalPages(0);
      setCurrentPage(1);
      return;
    }

    let cancelled = false;
    setPageLoading(true);
    setError(null);

    const opening = sourceFile.arrayBuffer().then((buf) => openPdfForEditing(new Uint8Array(buf)));
    openingRef.current = opening;
    const loadSourcePdf = async () => {
      try {
        const doc = await opening;
        if (cancelled) {
          await doc.cleanup().catch(() => {});
          await doc.loadingTask.destroy().catch(() => {});
          return;
        }
        pdfDocRef.current = doc;
        setTotalPages(doc.numPages);
        setCurrentPage(1);
        setPageLoading(false);
        setDocReadyTick((t) => t + 1);
      } catch (err) {
        if (!cancelled) {
          const failure = pdfError(err, sourceFile.name);
          setError(failure.message, troublesOf([sourceFile], failure));
          setPageLoading(false);
        }
      }
    };

    void loadSourcePdf();
    return () => {
      cancelled = true;
      destroyEditorDoc();
    };
  }, [sourceFile]);

  // Render active page onto <canvas>
  useEffect(() => {
    const doc = pdfDocRef.current;
    const canvas = canvasRef.current;
    if (!doc || !canvas || !sourceFile || result) return;

    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;
    setPageRendering(true);

    const drawPage = async () => {
      try {
        const safePage = Math.min(Math.max(1, currentPage), doc.numPages);
        const page = await doc.getPage(safePage);
        if (cancelled) {
          page.cleanup();
          return;
        }

        const baseVp = page.getViewport({ scale: 1 });
        const fitScale = Math.min(1.8, Math.max(0.75, 700 / Math.max(1, baseVp.width)));
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const viewport = page.getViewport({ scale: limitRenderScale(baseVp.width, baseVp.height, fitScale * zoomScale * dpr, MAX_SCREEN_PIXELS) });

        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error(t('Canvas unavailable.'));

        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        renderTask = page.render({ canvas, canvasContext: ctx, viewport });
        await renderTask.promise;

        if (!cancelled) {
          setPageRendering(false);
        }
        page.cleanup();
      } catch (err) {
        if (cancelled) return;
        const msg = err instanceof Error ? err.message : String(err);
        if (!/cancelled/i.test(msg)) {
          setError(t('Unable to render this PDF page.'));
        }
        setPageRendering(false);
      }
    };

    void drawPage();

    return () => {
      cancelled = true;
      if (renderTask) {
        try {
          renderTask.cancel();
        } catch {
          // ignore
        }
      }
    };
  }, [sourceFile, currentPage, zoomScale, docReadyTick, result]);

  const handleResetAll = () => {
    destroyEditorDoc();
    setSourceFile(null);
    setTotalPages(0);
    setCurrentPage(1);
    setZoomScale(1);
    setDrawMode(true);
    setExtractedPages(null);
    setSearchQuery('');
    setSearchStatusMsg(null);
    setDetectStatusMsg(null);
    resetBoxes();
    setSelectedBoxId(null);
    setDraftRect(null);
    setError(null);
    setResult(null);
  };

  const handleFileSelected = (picked: File[]) => {
    const file = picked[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
      setError(t('Please choose a valid PDF (.pdf) file.'));
      return;
    }
    setResult(null);
    resetBoxes();
    setSelectedBoxId(null);
    setSearchQuery('');
    setSearchStatusMsg(null);
    setDetectStatusMsg(null);
    setExtractedPages(null);
    setZoomScale(1);
    setDrawMode(true);
    setError(null);
    setSourceFile(file);
  };

  /**
   * Finds text, then places the boxes again using the real letter widths of the pages it is on.
   * Pressed while the PDF is still opening, it says so and waits. Null if there is nothing to add boxes to.
   */
  const findBoxes = async (
    find: (pages: PageExtractedLines[]) => RedactBox[],
    say: (message: string | null) => void
  ): Promise<{ hits: RedactBox[]; textlessNote: string } | null> => {
    const opening = openingRef.current;
    const isReplaced = () => openingRef.current !== opening;
    setError(null);
    setExtractingText(true);
    try {
      if (!pdfDocRef.current) say(t('Your PDF is still opening. This starts by itself as soon as it is open.'));
      const doc = await opening;
      if (!doc || isReplaced()) return null;
      say(t('Looking through the PDF...'));
      // The text is kept in memory for the next search.
      const pages = extractedPages ?? (await extractDocumentTextLines(doc));
      if (isReplaced()) return null;
      setExtractedPages(pages);
      const hitPages = new Set(find(pages).map((hit) => hit.pageNumber));
      await measureLetterWidths(
        doc,
        pages.filter((page) => hitPages.has(page.pageNumber)),
        pdfjsLib.OPS
      );
      return isReplaced() ? null : { hits: find(pages), textlessNote: describeTextlessPages(pages) };
    } catch (err) {
      if (isReplaced()) return null;
      say(null);
      if (pdfDocRef.current || !sourceFile) {
        setError(t('Could not inspect text content on this PDF.'));
      } else {
        const failure = pdfError(err, sourceFile.name);
        setError(failure.message, troublesOf([sourceFile], failure));
      }
      return null;
    } finally {
      if (!isReplaced()) setExtractingText(false);
    }
  };

  const mergeUniqueBoxes = (incoming: RedactBox[]): { addedCount: number; firstHitPage: number | null } => {
    // Counted here because React runs a setBoxes updater later, after the count is needed.
    const added = onlyNewBoxes(boxesRef.current, incoming);
    if (added.length > 0) setBoxes((prev) => [...prev, ...added]);
    return { addedCount: added.length, firstHitPage: added[0]?.pageNumber ?? null };
  };

  const handleSearchAndAdd = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    const query = searchQuery.trim();
    if (!query) {
      setSearchStatusMsg(t('Enter a word or phrase to search.'));
      return;
    }
    const found = await findBoxes((pages) => findSearchMatchesInDocumentLines(pages, query), setSearchStatusMsg);
    if (!found) return;
    const { hits, textlessNote } = found;
    if (hits.length === 0) {
      setSearchStatusMsg(t('No matches found for "{query}".', { query }) + textlessNote);
      return;
    }

    const { addedCount, firstHitPage } = mergeUniqueBoxes(hits);
    if (addedCount > 0) {
      setSearchStatusMsg(
        t(addedCount === 1 ? 'Added {n} match for "{query}".' : 'Added {n} matches for "{query}".', {
          n: addedCount,
          query,
        }) + textlessNote
      );
      if (firstHitPage && firstHitPage !== currentPage) {
        setCurrentPage(firstHitPage);
      }
    } else {
      setSearchStatusMsg(
        t(hits.length === 1 ? 'Found {n} match (already queued).' : 'Found {n} matches (already queued).', {
          n: hits.length,
        }) + textlessNote
      );
    }
  };

  const handleSmartDetect = async (kind: RedactPatternKind) => {
    const found = await findBoxes((pages) => detectSmartPatternsInDocumentLines(pages, kind), setDetectStatusMsg);
    if (!found) return;
    const { hits, textlessNote } = found;
    const wording: Record<RedactPatternKind, { none: Phrase; one: Phrase; many: Phrase; listed: Phrase }> = {
      email: {
        none: 'No emails detected.',
        one: 'Detected {n} email — review below.',
        many: 'Detected {n} emails — review below.',
        listed: 'All detected emails are already listed.',
      },
      phone: {
        none: 'No phone numbers detected.',
        one: 'Detected {n} phone number — review below.',
        many: 'Detected {n} phone numbers — review below.',
        listed: 'All detected phone numbers are already listed.',
      },
      'id-card': {
        none: 'No ID / card numbers detected.',
        one: 'Detected {n} ID / card number — review below.',
        many: 'Detected {n} ID / card numbers — review below.',
        listed: 'All detected ID / card numbers are already listed.',
      },
    };
    const { none, one, many, listed } = wording[kind];
    if (hits.length === 0) {
      setDetectStatusMsg(t(none) + textlessNote);
      return;
    }

    const { addedCount, firstHitPage } = mergeUniqueBoxes(hits);
    if (addedCount > 0) {
      setDetectStatusMsg(
        t(addedCount === 1 ? one : many, { n: addedCount }) + textlessNote
      );
      if (firstHitPage && firstHitPage !== currentPage) {
        setCurrentPage(firstHitPage);
      }
    } else {
      setDetectStatusMsg(t(listed) + textlessNote);
    }
  };

  // ---------------- Pointer Draw / Move / Resize Handlers ----------------
  const getOverlayPctCoords = (clientX: number, clientY: number) => {
    const el = overlayRef.current;
    if (!el) return { xPct: 0, yPct: 0 };
    const rect = el.getBoundingClientRect();
    return {
      xPct: Math.min(1, Math.max(0, (clientX - rect.left) / Math.max(1, rect.width))),
      yPct: Math.min(1, Math.max(0, (clientY - rect.top) / Math.max(1, rect.height))),
    };
  };

  const handleOverlayPointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    setSelectedBoxId(null);
    if (!drawMode) return;
    e.preventDefault();
    try {
      e.currentTarget.setPointerCapture(e.pointerId);
    } catch {
      // ignore synthetic pointer capture failure
    }
    const pt = getOverlayPctCoords(e.clientX, e.clientY);
    drawStartRef.current = pt;
    setDraftRect({ xPct: pt.xPct, yPct: pt.yPct, wPct: 0, hPct: 0 });
  };

  const handleOverlayPointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const start = drawStartRef.current;
    if (!start) return;
    const pt = getOverlayPctCoords(e.clientX, e.clientY);
    setDraftRect({
      xPct: Math.min(start.xPct, pt.xPct),
      yPct: Math.min(start.yPct, pt.yPct),
      wPct: Math.abs(pt.xPct - start.xPct),
      hPct: Math.abs(pt.yPct - start.yPct),
    });
  };

  const handleOverlayPointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    const start = drawStartRef.current;
    drawStartRef.current = null;
    if (!start) {
      setDraftRect(null);
      return;
    }

    const pt = getOverlayPctCoords(e.clientX, e.clientY);
    const finalRect = {
      xPct: Math.min(start.xPct, pt.xPct),
      yPct: Math.min(start.yPct, pt.yPct),
      wPct: Math.abs(pt.xPct - start.xPct),
      hPct: Math.abs(pt.yPct - start.yPct),
    };

    // Anything smaller than a few dots on the screen is a click, not a box.
    const page = e.currentTarget.getBoundingClientRect();
    if (finalRect.wPct * page.width >= 4 && finalRect.hPct * page.height >= 4) {
      const clamped = clampRedactBoxRect(finalRect);
      const id = `draw-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      const next: RedactBox = {
        id,
        pageNumber: currentPage,
        ...clamped,
        source: 'draw',
        label: t('Drawn redaction box'),
        enabled: true,
      };
      setBoxes((prev) => [...prev, next]);
      setSelectedBoxId(id);
    }
    setDraftRect(null);
  };

  const handleBoxPointerDown = (
    e: React.PointerEvent<HTMLElement>,
    box: RedactBox,
    mode: 'move' | 'resize'
  ) => {
    e.stopPropagation();
    e.preventDefault();
    setSelectedBoxId(box.id);
    try {
      e.currentTarget.setPointerCapture(e.pointerId);
    } catch {
      // ignore synthetic pointer capture failure
    }
    boxInteractionRef.current = {
      type: mode,
      boxId: box.id,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startRect: {
        xPct: box.xPct,
        yPct: box.yPct,
        wPct: box.wPct,
        hPct: box.hPct,
      },
    };
  };

  const handleBoxPointerMove = (e: React.PointerEvent<HTMLElement>) => {
    const active = boxInteractionRef.current;
    if (!active) return;
    const el = overlayRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return;

    const dxPct = (e.clientX - active.startClientX) / rect.width;
    const dyPct = (e.clientY - active.startClientY) / rect.height;
    // A click alone is no step for Undo.
    if (!active.hasMoved && !dxPct && !dyPct) return;
    active.hasMoved = true;

    setBoxes((prev) =>
      prev.map((item) => {
        if (item.id !== active.boxId) return item;
        if (active.type === 'move') {
          const moved = clampRedactBoxRect({
            ...active.startRect,
            xPct: active.startRect.xPct + dxPct,
            yPct: active.startRect.yPct + dyPct,
          });
          return { ...item, ...moved };
        }
        const resized = resizeRedactBoxRect(active.startRect, dxPct, dyPct);
        return { ...item, ...resized };
      }), active
    );
  };

  const handleBoxPointerUp = () => {
    boxInteractionRef.current = null;
  };

  const handleToggleBoxEnabled = (id: string) => {
    setBoxes((prev) =>
      prev.map((b) => (b.id === id ? { ...b, enabled: !b.enabled } : b))
    );
  };

  const handleDeleteBox = (id: string) => {
    setBoxes((prev) => prev.filter((b) => b.id !== id));
    if (selectedBoxId === id) setSelectedBoxId(null);
  };

  const handleUndo = () => {
    const step = undo();
    if (!step) return;
    setCurrentPage(pageOfChange(boxes, step, currentPage));
    setSearchStatusMsg(null);
    setDetectStatusMsg(null);
    setError(null);
  };

  const handleApplyRedaction = async () => {
    if (!sourceFile) return;
    const enabledCount = boxes.filter((b) => b.enabled).length;
    if (enabledCount === 0) {
      setError(t('Draw, search, or auto-detect at least one active redaction box first.'));
      return;
    }

    setResult(null);
    await run(
      t('Preparing permanent pixel redaction...'),
      (report) => applyRedactionsToPdf(sourceFile, boxes, openPdf, report),
      (output) => setResult(named(output)),
      t('Failed to apply permanent redaction.')
    );
  };

  if (!sourceFile) {
    return (
      <div className="mx-auto max-w-4xl space-y-4">
        <DropZone
          accept=".pdf,application/pdf"
          multiple={false}
          title={t('Drop your PDF file to permanently redact')}
          subtitle={t('Draw black boxes, search phrases, or auto-detect emails, phones, and IDs locally in RAM')}
          sampleLabel={t('Try with Sample PDF')}
          onUseSample={async () => handleFileSelected([await createSampleRedactPdf()])}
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
        readyTitle={t('Redacted PDF Ready')}
        downloadLabel={t('Download Redacted PDF')}
        clearLabel={t('Clear / Redact Another File')}
        testId="protect-redact-result"
        onAdjustSettings={() => setResult(null)}
        onReset={handleResetAll}
      />
    );
  }

  const currentPageBoxes = boxes.filter((b) => b.pageNumber === currentPage);
  const enabledCount = boxes.filter((b) => b.enabled).length;

  return (
    <div className="grid grid-cols-1 gap-6 lg:grid-cols-[1fr_360px]">
      {/* Center / Main Column: Single-Page PDF Canvas & Interactive Draw/Edit Overlay */}
      <div inert={processing} className="rounded-xl border border-slate-200 bg-white p-4 sm:p-5 dark:border-slate-800 dark:bg-[#131A26]">
        {/* Top Viewer Controls */}
        <div className="mb-3 flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
          <div className="min-w-0">
            <div className="text-sm font-bold text-slate-900 dark:text-white">
              <FileName name={shownName} onRename={(typed) => rename(shownName, typed)} disabled={processing} />
            </div>
            <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
              {formatFileSize(sourceFile.size)} ·{' '}
              {t(
                currentPageBoxes.filter((b) => b.enabled).length === 1
                  ? '{n} redaction on this page'
                  : '{n} redactions on this page',
                { n: currentPageBoxes.filter((b) => b.enabled).length }
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Zoom Controls */}
            <div className="inline-flex items-center rounded-lg border border-slate-200 bg-slate-50 p-0.5 dark:border-slate-700 dark:bg-slate-800">
              <button
                type="button"
                aria-label={t('Zoom out')}
                onClick={() => setZoomScale((z) => Math.max(0.75, Math.round((z - 0.25) * 100) / 100))}
                disabled={zoomScale <= 0.75}
                className="rounded-md p-1.5 text-slate-600 hover:bg-white disabled:opacity-40 dark:text-slate-300 dark:hover:bg-slate-700"
              >
                <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                aria-label={t('Reset zoom to fit width')}
                onClick={() => setZoomScale(1)}
                className="px-2 text-[11px] font-semibold text-slate-700 hover:text-rose-600 dark:text-slate-200 tabular-nums"
              >
                {zoomScale === 1 ? t('Fit') : `${Math.round(zoomScale * 100)}%`}
              </button>
              <button
                type="button"
                aria-label={t('Zoom in')}
                onClick={() => setZoomScale((z) => Math.min(2, Math.round((z + 0.25) * 100) / 100))}
                disabled={zoomScale >= 2}
                className="rounded-md p-1.5 text-slate-600 hover:bg-white disabled:opacity-40 dark:text-slate-300 dark:hover:bg-slate-700"
              >
                <ZoomIn className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>

            {/* Pagination */}
            <button
              type="button"
              onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
              disabled={pageLoading || currentPage <= 1}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
              {t('Prev')}
            </button>
            <span className="px-1 text-xs font-semibold text-slate-600 dark:text-slate-300 tabular-nums">
              {pageLoading || totalPages === 0 ? t('Loading...') : t('Page {page} of {total}', { page: currentPage, total: totalPages })}
            </span>
            <button
              type="button"
              onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
              disabled={pageLoading || currentPage >= totalPages}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              {t('Next')}
              <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onClick={handleResetAll}
              disabled={processing}
              className="rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              {t('Change PDF')}
            </button>
          </div>
        </div>

        {/* Mode Selector Bar */}
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <div className="inline-flex items-center gap-1 rounded-lg bg-slate-100 p-1 dark:bg-slate-900">
            <button
              type="button"
              aria-pressed={drawMode}
              onClick={() => setDrawMode(true)}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors ${
                drawMode
                  ? 'bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-300'
              }`}
            >
              <Square className="h-3.5 w-3.5 fill-current" aria-hidden="true" />
              {t('Draw Redact Box')}
            </button>
            <button
              type="button"
              aria-pressed={!drawMode}
              onClick={() => setDrawMode(false)}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors ${
                !drawMode
                  ? 'bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-300'
              }`}
            >
              <MousePointer2 className="h-3.5 w-3.5" aria-hidden="true" />
              {t('Select / Edit Boxes')}
            </button>
          </div>

          <span className="text-[11px] text-slate-500 dark:text-slate-400">
            {drawMode
              ? t('Click and drag on page to draw black redaction rectangles')
              : t('Click any redaction box to move, resize, or delete it')}
          </span>
        </div>

        {/* Canvas + Interactive Redact Overlay */}
        <div className="relative flex min-h-[400px] items-center justify-center overflow-auto rounded-lg bg-slate-100 p-3 dark:bg-slate-950">
          {(pageLoading || pageRendering) && (
            <div className="absolute inset-0 z-20 flex items-center justify-center bg-white/60 dark:bg-slate-950/60">
              <span className="inline-flex items-center gap-1.5 rounded-md bg-white px-3 py-1.5 text-xs font-medium text-slate-600 shadow-xs dark:bg-slate-800 dark:text-slate-300">
                <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                {t('Rendering Page {page}...', { page: currentPage })}
              </span>
            </div>
          )}

          <div
            ref={overlayRef}
            data-testid="redact-page-overlay"
            onPointerDown={handleOverlayPointerDown}
            onPointerMove={handleOverlayPointerMove}
            onPointerUp={handleOverlayPointerUp}
            onPointerCancel={handleOverlayPointerUp}
            className={`relative inline-block max-w-full touch-none select-none shadow-sm ${
              drawMode ? 'cursor-crosshair' : 'cursor-default'
            }`}
          >
            <canvas
              ref={canvasRef}
              data-testid="redact-editor-canvas"
              className="block max-w-full rounded border border-slate-300 bg-white dark:border-slate-700"
            />

            {/* Draft Rectangle During Drag */}
            {draftRect && draftRect.wPct > 0 && draftRect.hPct > 0 && (
              <div
                style={{
                  left: `${draftRect.xPct * 100}%`,
                  top: `${draftRect.yPct * 100}%`,
                  width: `${draftRect.wPct * 100}%`,
                  height: `${draftRect.hPct * 100}%`,
                }}
                className="pointer-events-none absolute border border-rose-500 bg-black/85"
              />
            )}

            {/* Existing Redact Boxes */}
            {currentPageBoxes.map((box) => {
              const selected = selectedBoxId === box.id;
              return (
                <div
                  key={box.id}
                  data-testid={`redact-box-${box.source}`}
                  tabIndex={0}
                  onKeyDown={(e) => {
                    if (e.key === 'Delete' || e.key === 'Backspace') {
                      e.preventDefault();
                      handleDeleteBox(box.id);
                    }
                  }}
                  onPointerDown={(e) => handleBoxPointerDown(e, box, 'move')}
                  onPointerMove={handleBoxPointerMove}
                  onPointerUp={handleBoxPointerUp}
                  onPointerCancel={handleBoxPointerUp}
                  onClick={(e) => e.stopPropagation()}
                  style={{
                    left: `${box.xPct * 100}%`,
                    top: `${box.yPct * 100}%`,
                    width: `${box.wPct * 100}%`,
                    height: `${box.hPct * 100}%`,
                  }}
                  className={`group absolute touch-none cursor-move transition-shadow ${
                    box.enabled
                      ? selected
                        ? 'bg-black ring-2 ring-rose-500'
                        : 'bg-black/95 ring-1 ring-rose-500/60 hover:ring-rose-500'
                      : 'border border-dashed border-amber-500 bg-amber-500/15'
                  }`}
                >
                  <button
                    type="button"
                    aria-label={t('Delete redaction {name}', { name: box.label })}
                    onPointerDown={(e) => e.stopPropagation()}
                    onClick={(e) => {
                      e.stopPropagation();
                      handleDeleteBox(box.id);
                    }}
                    className="absolute -right-2 -top-2 flex h-4 w-4 items-center justify-center rounded-full bg-rose-600 text-white opacity-90 shadow-xs hover:bg-rose-700"
                  >
                    <X className="h-2.5 w-2.5" aria-hidden="true" />
                  </button>

                  <button
                    type="button"
                    aria-label={t('Resize redaction {name}', { name: box.label })}
                    onPointerDown={(e) => handleBoxPointerDown(e, box, 'resize')}
                    onPointerMove={handleBoxPointerMove}
                    onPointerUp={handleBoxPointerUp}
                    onPointerCancel={handleBoxPointerUp}
                    className="absolute -bottom-1 -right-1 h-3 w-3 cursor-nwse-resize rounded-xs border border-white bg-rose-600 shadow-xs"
                  />
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* Right Column: Search & Offline Smart Auto-Detect + Review Queue */}
      <div className="space-y-4">
        {/* Search Text */}
        <div inert={processing} className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <h2 className="text-sm font-bold text-slate-900 dark:text-white">
            {t('Search & Redact Text')}
          </h2>
          <p className="mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
            {t('Find any word or phrase across all pages in 1 click.')}
          </p>

          <form onSubmit={(e) => void handleSearchAndAdd(e)} className="mt-3 flex gap-2">
            <input
              type="text"
              aria-label={t('Search text to redact')}
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder={t('e.g. CONFIDENTIAL or name')}
              className="h-9 min-w-0 flex-1 rounded-lg border border-slate-300 bg-white px-3 text-xs text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
            />
            <button
              type="submit"
              disabled={extractingText}
              className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-slate-900 px-3 text-xs font-semibold text-white hover:bg-slate-800 disabled:opacity-50 dark:bg-white dark:text-slate-900 dark:hover:bg-slate-200 shrink-0"
            >
              <Search className="h-3.5 w-3.5" aria-hidden="true" />
              {t('Find & Mark')}
            </button>
          </form>

          {searchStatusMsg && (
            <p
              data-testid="redact-search-status"
              className="mt-2 text-xs font-medium text-slate-600 dark:text-slate-300"
            >
              {searchStatusMsg}
            </p>
          )}
        </div>

        {/* Quick Smart Detect (100% Offline Regex) */}
        <div inert={processing} className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <div className="flex items-center justify-between gap-2">
            <h2 className="text-sm font-bold text-slate-900 dark:text-white">
              {t('Quick Smart Detect')}
            </h2>
            <span className="text-[11px] font-medium text-emerald-600 dark:text-emerald-400">
              {t('Offline Regex')}
            </span>
          </div>
          <p className="mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
            {t('Auto-detect sensitive patterns to review before flattening.')}
          </p>

          <div className="mt-3 grid grid-cols-3 gap-2">
            <button
              type="button"
              disabled={extractingText}
              onClick={() => void handleSmartDetect('email')}
              className="flex flex-col items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2 py-2.5 text-[11px] font-semibold text-slate-700 hover:border-rose-300 hover:bg-rose-50/60 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:border-rose-700"
            >
              <Mail className="h-4 w-4 text-rose-600 dark:text-rose-400" aria-hidden="true" />
              {t('Emails')}
            </button>
            <button
              type="button"
              disabled={extractingText}
              onClick={() => void handleSmartDetect('phone')}
              className="flex flex-col items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2 py-2.5 text-[11px] font-semibold text-slate-700 hover:border-rose-300 hover:bg-rose-50/60 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:border-rose-700"
            >
              <Phone className="h-4 w-4 text-rose-600 dark:text-rose-400" aria-hidden="true" />
              {t('Phones')}
            </button>
            <button
              type="button"
              disabled={extractingText}
              onClick={() => void handleSmartDetect('id-card')}
              className="flex flex-col items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2 py-2.5 text-[11px] font-semibold text-slate-700 hover:border-rose-300 hover:bg-rose-50/60 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:border-rose-700"
            >
              <CreditCard className="h-4 w-4 text-rose-600 dark:text-rose-400" aria-hidden="true" />
              {t('IDs / Cards')}
            </button>
          </div>

          {detectStatusMsg && (
            <p
              data-testid="redact-detect-status"
              className="mt-2 text-xs font-medium text-slate-600 dark:text-slate-300"
            >
              {detectStatusMsg}
            </p>
          )}
        </div>

        {/* Review Queue & Permanent Redaction Action */}
        <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <div inert={processing}>
          <div className="flex min-h-8 flex-wrap items-center justify-between gap-2">
            <span className="text-xs font-bold text-slate-800 dark:text-slate-200 tabular-nums">
              {t('Queued Redactions ({n} active)', { n: enabledCount })}
            </span>
            <div className="flex items-center gap-3">
            {(canUndo || boxes.length > 0) && <UndoButton onUndo={handleUndo} disabled={!canUndo || processing} />}
            {boxes.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  setBoxes(() => []);
                  setSelectedBoxId(null);
                  setSearchStatusMsg(null);
                  setDetectStatusMsg(null);
                }}
                className="inline-flex items-center gap-1 text-xs font-medium text-slate-500 hover:text-rose-600 dark:text-slate-400 dark:hover:text-rose-400"
              >
                <Eraser className="h-3 w-3" aria-hidden="true" />
                {t('Clear All')}
              </button>
            )}
            </div>
          </div>

          {boxes.length === 0 ? (
            <p className="mt-2 text-xs leading-relaxed text-slate-500 dark:text-slate-400">
              {t('Draw a black box directly on the page or use Search / Smart Detect above. Uncheck any false positive before applying.')}
            </p>
          ) : (
            <ul
              data-testid="redact-review-list"
              className="mt-2.5 max-h-48 space-y-1.5 overflow-y-auto"
            >
              {boxes.map((box) => (
                <li
                  key={box.id}
                  className={`flex items-center justify-between gap-2 rounded-lg border px-2.5 py-1.5 text-xs ${
                    box.enabled
                      ? 'border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-900'
                      : 'border-slate-200/60 bg-slate-50/40 opacity-60 dark:border-slate-800 dark:bg-slate-950'
                  }`}
                >
                  <label className="flex cursor-pointer items-center gap-2 shrink-0">
                    <input
                      type="checkbox"
                      checked={box.enabled}
                      aria-label={t('Include redaction {name}', { name: box.label })}
                      onChange={() => handleToggleBoxEnabled(box.id)}
                      className="h-3.5 w-3.5 rounded accent-rose-600"
                    />
                  </label>
                  <button
                    type="button"
                    onClick={() => {
                      setCurrentPage(box.pageNumber);
                      setSelectedBoxId(box.id);
                    }}
                    className="min-w-0 flex-1 truncate text-left font-medium text-slate-700 dark:text-slate-200"
                  >
                    <span className="font-mono text-[11px] text-slate-400">
                      {t('P{page}', { page: box.pageNumber })}
                    </span>{' '}
                    {box.label}
                  </button>
                  <button
                    type="button"
                    onClick={() => handleDeleteBox(box.id)}
                    aria-label={t('Remove redaction {name}', { name: box.label })}
                    className="rounded p-1 text-slate-400 hover:bg-rose-100 hover:text-rose-600 dark:hover:bg-rose-950/60 dark:hover:text-rose-400"
                  >
                    <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </li>
              ))}
            </ul>
          )}
          </div>

          {error && (
            <div
              role="alert"
              className="mt-3 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800 dark:border-rose-900/80 dark:bg-rose-950/40 dark:text-rose-200"
            >
              {error}
              <FileTips troubles={troubles} />
            </div>
          )}

          {processing && (
            <div className="mt-3">
              <JobProgress message={statusMsg} progress={progress} onCancel={cancel} />
            </div>
          )}

          <button
            type="button"
            onClick={() => void handleApplyRedaction()}
            disabled={processing || enabledCount === 0}
            className="mt-4 inline-flex w-full items-center justify-center gap-2 rounded-lg bg-rose-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
          >
            <ShieldAlert className="h-4 w-4" aria-hidden="true" />
            {t('Apply Redaction')}
          </button>

          <p className="mt-2 text-[11px] leading-snug text-slate-500 dark:text-slate-400">
            {t('Redacted pages are burned into 2.0× pixel images with #000000 boxes—no selectable text or Ctrl+F data remains underneath. Untouched pages stay crisp vectors.')}
          </p>
        </div>
      </div>
    </div>
  );
};
