import React, { useEffect, useRef, useState } from 'react';
import type * as pdfjsLib from 'pdfjs-dist';
import {
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Download,
  Eye,
  Loader2,
  RotateCcw,
  ShieldCheck,
} from 'lucide-react';
import { formatFileSize, limitRenderScale, MAX_SCREEN_PIXELS } from '../utils/formatters';
import { openPdf } from '../utils/openPdf';
import {
  PROTECT_PREVIEW_MAX_BYTES,
  PROTECT_PREVIEW_MAX_PAGES,
  shouldAutoRenderProtectPreview,
} from '../utils/protectPdf';
import type { ProtectOutputResult } from '../utils/protectExtras';
import { ContinueWith } from './ContinueWith';
import { FileName } from './FileName';
import { PrintButton } from './PrintButton';
import { t } from '../utils/i18n';

interface ProtectPreviewCardProps {
  result: ProtectOutputResult;
  readyTitle: string;
  downloadLabel: string;
  clearLabel?: string;
  testId: string;
  /** Gets the name as it was typed. */
  onRename: (typed: string) => void;
  onAdjustSettings: () => void;
  onReset: () => void;
}

function releaseCanvas(canvas: HTMLCanvasElement | null) {
  if (!canvas) return;
  canvas.width = 0;
  canvas.height = 0;
}

export const ProtectPreviewCard: React.FC<ProtectPreviewCardProps> = ({
  result,
  readyTitle,
  downloadLabel,
  clearLabel = t('Clear / Protect Another File'),
  testId,
  onRename,
  onAdjustSettings,
  onReset,
}) => {
  const [manualPreviewUnlocked, setManualPreviewUnlocked] = useState<boolean>(false);
  const [previewPageNum, setPreviewPageNum] = useState<number>(1);
  const [previewTotalPages, setPreviewTotalPages] = useState<number>(result.pageCount);
  const [previewLoading, setPreviewLoading] = useState<boolean>(false);
  const [previewRendering, setPreviewRendering] = useState<boolean>(false);
  const [previewDocReadyTick, setPreviewDocReadyTick] = useState<number>(0);

  const previewPdfDocRef = useRef<pdfjsLib.PDFDocumentProxy | null>(null);
  const resultCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const activeBlobUrlsRef = useRef<Set<string>>(new Set());

  const revokeAllTrackedUrls = () => {
    activeBlobUrlsRef.current.forEach((url) => URL.revokeObjectURL(url));
    activeBlobUrlsRef.current.clear();
  };

  const destroyPreviewDoc = () => {
    const existing = previewPdfDocRef.current;
    previewPdfDocRef.current = null;
    if (existing) {
      void existing.cleanup().catch(() => {});
      void existing.loadingTask.destroy().catch(() => {});
    }
    releaseCanvas(resultCanvasRef.current);
  };

  useEffect(() => {
    return () => {
      destroyPreviewDoc();
      revokeAllTrackedUrls();
    };
  }, []);

  useEffect(() => {
    setManualPreviewUnlocked(false);
    setPreviewPageNum(1);
    setPreviewTotalPages(result.pageCount);
  }, [result.blob]);

  const autoPreviewEligible = shouldAutoRenderProtectPreview(
    result.blob.size,
    result.pageCount
  );
  const shouldRenderResultPreview = autoPreviewEligible || manualPreviewUnlocked;

  useEffect(() => {
    destroyPreviewDoc();
    if (!shouldRenderResultPreview) {
      return;
    }

    let cancelled = false;
    setPreviewLoading(true);
    setPreviewPageNum(1);
    setPreviewTotalPages(result.pageCount);

    const loadPreviewDoc = async () => {
      try {
        const buf = await result.blob.arrayBuffer();
        if (cancelled) return;
        const task = openPdf(new Uint8Array(buf));
        const doc = await task.promise;
        if (cancelled) {
          await doc.cleanup().catch(() => {});
          await doc.loadingTask.destroy().catch(() => {});
          return;
        }
        previewPdfDocRef.current = doc;
        setPreviewTotalPages(doc.numPages);
        setPreviewLoading(false);
        setPreviewDocReadyTick((t) => t + 1);
      } catch {
        if (!cancelled) {
          setPreviewLoading(false);
        }
      }
    };

    void loadPreviewDoc();

    return () => {
      cancelled = true;
      destroyPreviewDoc();
    };
  }, [result.blob, shouldRenderResultPreview]);

  useEffect(() => {
    if (!shouldRenderResultPreview) return;
    const doc = previewPdfDocRef.current;
    const canvas = resultCanvasRef.current;
    if (!doc || !canvas) return;

    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;
    setPreviewRendering(true);

    const renderPage = async () => {
      try {
        const safePage = Math.min(Math.max(1, previewPageNum), doc.numPages);
        const page = await doc.getPage(safePage);
        if (cancelled) {
          page.cleanup();
          return;
        }
        const baseVp = page.getViewport({ scale: 1 });
        const fitScale = Math.min(1.75, Math.max(0.75, 680 / Math.max(1, baseVp.width)));
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const viewport = page.getViewport({ scale: limitRenderScale(baseVp.width, baseVp.height, fitScale * dpr, MAX_SCREEN_PIXELS) });

        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error(t('Canvas unavailable.'));
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        renderTask = page.render({ canvas, canvasContext: ctx, viewport });
        await renderTask.promise;
        if (!cancelled) {
          setPreviewRendering(false);
        }
        page.cleanup();
      } catch {
        if (!cancelled) {
          setPreviewRendering(false);
        }
      }
    };

    void renderPage();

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
  }, [shouldRenderResultPreview, previewPageNum, previewDocReadyTick]);

  const handleDownload = () => {
    const tempUrl = URL.createObjectURL(result.blob);
    activeBlobUrlsRef.current.add(tempUrl);
    const link = document.createElement('a');
    link.href = tempUrl;
    link.download = result.fileName;
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.setTimeout(() => {
      URL.revokeObjectURL(tempUrl);
      activeBlobUrlsRef.current.delete(tempUrl);
    }, 60_000);
  };

  const handleClearAndReset = () => {
    destroyPreviewDoc();
    revokeAllTrackedUrls();
    onReset();
  };

  return (
    <div
      data-testid={testId}
      className="mx-auto max-w-4xl rounded-xl border border-emerald-200 bg-white p-6 dark:border-emerald-900/70 dark:bg-[#131A26]"
    >
      <div className="flex flex-col gap-4 lg:flex-row lg:flex-wrap lg:items-center lg:justify-between">
        <div className="flex min-w-0 flex-1 items-start gap-3 lg:basis-80">
          <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-emerald-50 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400">
            <CheckCircle2 className="h-6 w-6" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h2 className="text-base font-bold text-slate-900 dark:text-white">
              {readyTitle}
            </h2>
            <div className="mt-0.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-sm text-slate-600 dark:text-slate-300">
              <span className="min-w-0 max-w-full font-mono font-medium sm:max-w-sm">
                <FileName name={result.fileName} onRename={onRename} />
              </span>
              <span className="text-slate-400" aria-hidden="true">
                ·
              </span>
              <span className="font-mono tabular-nums whitespace-nowrap">
                {formatFileSize(result.blob.size)}
              </span>
              <span className="text-slate-400" aria-hidden="true">
                ·
              </span>
              <span className="tabular-nums whitespace-nowrap">
                {t(
                  result.pageCount === 1
                    ? '{stamped} of {total} page updated'
                    : '{stamped} of {total} pages updated',
                  { stamped: result.stampedPages, total: result.pageCount }
                )}
              </span>
            </div>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={handleDownload}
            className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700 transition-colors whitespace-nowrap shrink-0 shadow-xs"
          >
            <Download className="h-4 w-4" aria-hidden="true" />
            {downloadLabel}
          </button>

          <PrintButton result={result} />

          <button
            type="button"
            onClick={() => {
              destroyPreviewDoc();
              onAdjustSettings();
            }}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
          >
            {t('Adjust Settings')}
          </button>

          <button
            type="button"
            onClick={handleClearAndReset}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="h-4 w-4" aria-hidden="true" />
            {clearLabel}
          </button>
        </div>
      </div>

      {result.note && <p className="mt-3 text-xs text-amber-700 dark:text-amber-300">{result.note}</p>}

      <ContinueWith result={result} />

      {/* Result Preview with 25 MB / 50 Pages Lag-Protection Limit */}
      <div className="mt-5 border-t border-slate-100 pt-4 dark:border-slate-800">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <div className="text-xs font-semibold text-slate-600 dark:text-slate-300">
            {t('Result Preview')}
          </div>
          {shouldRenderResultPreview && (
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setPreviewPageNum((p) => Math.max(1, p - 1))}
                disabled={previewLoading || previewPageNum <= 1}
                className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
                {t('Prev')}
              </button>
              <span className="text-xs font-medium text-slate-600 dark:text-slate-300 tabular-nums">
                {t('Page {page} of {total}', { page: previewPageNum, total: previewTotalPages })}
              </span>
              <button
                type="button"
                onClick={() => setPreviewPageNum((p) => Math.min(previewTotalPages, p + 1))}
                disabled={previewLoading || previewPageNum >= previewTotalPages}
                className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                {t('Next')}
                <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>
          )}
        </div>

        {!shouldRenderResultPreview ? (
          <div
            data-testid="protect-preview-paused"
            className="flex flex-col items-center justify-center gap-3 rounded-lg border border-slate-200 bg-slate-50 px-4 py-8 text-center dark:border-slate-700 dark:bg-slate-900"
          >
            <ShieldCheck className="h-6 w-6 text-slate-400" aria-hidden="true" />
            <div className="max-w-md text-xs leading-relaxed text-slate-600 dark:text-slate-300">
              {t(
                'Auto-preview is paused for PDFs over {mb} MB or {pages} pages to keep your browser responsive. Your protected PDF is ready to download immediately.',
                { mb: Math.round(PROTECT_PREVIEW_MAX_BYTES / (1024 * 1024)), pages: PROTECT_PREVIEW_MAX_PAGES }
              )}
            </div>
            <button
              type="button"
              data-testid="manual-preview-page-1"
              onClick={() => setManualPreviewUnlocked(true)}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors"
            >
              <Eye className="h-3.5 w-3.5" aria-hidden="true" />
              {t('Preview Page 1')}
            </button>
          </div>
        ) : (
          <div className="relative flex min-h-[180px] items-center justify-center rounded-lg border border-slate-200 bg-slate-100 p-3 dark:border-slate-700 dark:bg-slate-950">
            {(previewLoading || previewRendering) && (
              <div className="absolute inset-0 z-10 flex items-center justify-center bg-white/60 dark:bg-slate-950/60">
                <span className="inline-flex items-center gap-1.5 rounded-md bg-white px-3 py-1.5 text-xs font-medium text-slate-600 shadow-xs dark:bg-slate-800 dark:text-slate-300">
                  <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                  {t('Rendering Page {page}...', { page: previewPageNum })}
                </span>
              </div>
            )}
            <canvas
              ref={resultCanvasRef}
              data-testid="protect-result-canvas"
              className="max-h-[460px] max-w-full rounded border border-slate-200 bg-white shadow-xs dark:border-slate-700"
            />
          </div>
        )}
      </div>
    </div>
  );
};
