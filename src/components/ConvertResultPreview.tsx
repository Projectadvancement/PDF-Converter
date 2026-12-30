import React, { useEffect, useRef, useState } from 'react';
import type * as pdfjsLib from 'pdfjs-dist';
import mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import { ChevronLeft, ChevronRight, Eye, EyeOff, Loader2 } from 'lucide-react';
import { getDefaultPreviewOpen, normalizePreviewText } from '../utils/formatters';
import { openPdf } from '../utils/openPdf';
import type { ConversionOutput } from '../utils/pdfEngine';
import { PROTECT_PREVIEW_MAX_BYTES } from '../utils/protectPdf';
import { errorText } from '../utils/errorText';
import { describePdfError } from '../utils/loadPdf';
import { t } from '../utils/i18n';

interface ConvertResultPreviewProps {
  result: ConversionOutput;
  /** Someone asked for this file by hand, so it opens right away. */
  openNow?: boolean;
  /** Fills the window of FilePreview, which has its own title and close button. */
  inWindow?: boolean;
}

type PreviewKind = 'pdf' | 'image' | 'excel' | 'docx' | 'text' | 'none';

interface ImageEntrySource {
  name: string;
  getBlob: () => Promise<Blob>;
}

interface ActiveThumb {
  index: number;
  name: string;
  url: string;
}

const THUMBS_PER_PAGE = 8;
const MAX_EXCEL_PREVIEW_ROWS = 25;

function detectPreviewKind(result: ConversionOutput): PreviewKind {
  const lower = result.fileName.toLowerCase();
  const mime = (result.mimeType || '').toLowerCase();

  if (mime === 'application/pdf' || lower.endsWith('.pdf') || result.zippedFiles?.[0]?.fileName.endsWith('.pdf')) {
    return 'pdf';
  }
  if (
    mime.startsWith('image/') ||
    lower.endsWith('.png') ||
    lower.endsWith('.jpg') ||
    lower.endsWith('.jpeg') ||
    lower.endsWith('.webp') ||
    (result.individualFiles && result.individualFiles.length > 0) ||
    result.isZip
  ) {
    return 'image';
  }
  if (
    lower.endsWith('.xlsx') ||
    lower.endsWith('.xls') ||
    mime.includes('spreadsheetml')
  ) {
    return 'excel';
  }
  if (lower.endsWith('.docx') || mime.includes('wordprocessingml')) {
    return 'docx';
  }
  if (
    mime.startsWith('text/') ||
    lower.endsWith('.txt') ||
    lower.endsWith('.md') ||
    lower.endsWith('.html')
  ) {
    return 'text';
  }
  return 'none';
}

function getOrientationLabel(w: number, h: number): string {
  if (w > h) return t('Landscape');
  if (h > w) return t('Portrait');
  return t('Square');
}

export const ConvertResultPreview: React.FC<ConvertResultPreviewProps> = ({ result, openNow, inWindow }) => {
  const kind = detectPreviewKind(result);
  // Split's ZIP holds one PDF per page: the viewer opens only the one on show.
  const pdfFiles = kind === 'pdf' ? result.zippedFiles : undefined;
  // Showing a big PDF needs its whole size in memory again, so that waits until someone asks for it.
  const startsOpen =
    openNow ||
    inWindow ||
    (!(kind === 'pdf' && (pdfFiles?.[0] ?? result).blob.size > PROTECT_PREVIEW_MAX_BYTES) &&
    getDefaultPreviewOpen(
      result.mimeType,
      result.fileName,
      Boolean(result.isZip),
      Boolean(result.individualFiles && result.individualFiles.length > 1)
    ));
  const [isOpen, setIsOpen] = useState<boolean>(startsOpen);

  // Reset open/page state cleanly whenever conversion result changes
  useEffect(() => {
    setIsOpen(startsOpen);
    setPdfPageNum(1);
  }, [result, startsOpen]);

  // ---------------- PDF Preview State ----------------
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const pdfDocRef = useRef<pdfjsLib.PDFDocumentProxy | null>(null);
  const [pdfTotalPages, setPdfTotalPages] = useState<number>(result.pageCount ?? 1);
  const [pdfPageNum, setPdfPageNum] = useState<number>(1);
  const [pdfLoading, setPdfLoading] = useState<boolean>(false);
  const [pdfRendering, setPdfRendering] = useState<boolean>(false);
  const [pdfPageMeta, setPdfPageMeta] = useState<{ w: number; h: number } | null>(null);
  const [pdfError, setPdfError] = useState<string | null>(null);
  const [pdfDocReadyTick, setPdfDocReadyTick] = useState<number>(0);
  const pdfFile = pdfFiles?.[pdfPageNum - 1];
  const pdfBlob = pdfFile?.blob ?? result.blob;

  useEffect(() => {
    if (kind !== 'pdf' || !isOpen) {
      const existing = pdfDocRef.current;
      pdfDocRef.current = null;
      if (existing) {
        void existing.cleanup().catch(() => {});
        void existing.loadingTask.destroy().catch(() => {});
      }
      if (canvasRef.current) {
        canvasRef.current.width = 0;
        canvasRef.current.height = 0;
      }
      setPdfPageMeta(null);
      setPdfPageNum(1);
      return;
    }

    let cancelled = false;
    setPdfLoading(true);
    setPdfError(null);
    setPdfTotalPages(result.pageCount ?? 1);

    const loadDoc = async () => {
      try {
        const buf = await pdfBlob.arrayBuffer();
        if (cancelled) return;
        const task = openPdf(new Uint8Array(buf));
        const doc = await task.promise;
        if (cancelled) {
          await doc.cleanup().catch(() => {});
          await task.destroy().catch(() => {});
          return;
        }
        pdfDocRef.current = doc;
        setPdfTotalPages(pdfFiles?.length ?? doc.numPages);
        setPdfLoading(false);
        setPdfDocReadyTick((t) => t + 1);
      } catch (err) {
        if (!cancelled) {
          setPdfError(describePdfError(err, pdfFile?.fileName ?? result.fileName));
          setPdfLoading(false);
        }
      }
    };

    void loadDoc();

    return () => {
      cancelled = true;
      const existing = pdfDocRef.current;
      pdfDocRef.current = null;
      if (existing) {
        void existing.cleanup().catch(() => {});
        void existing.loadingTask.destroy().catch(() => {});
      }
    };
  }, [kind, isOpen, result, pdfFiles, pdfBlob]);

  // Apart from the above, so that the old page stays up while the next PDF of a ZIP opens.
  useEffect(
    () => () => {
      if (canvasRef.current) {
        canvasRef.current.width = 0;
        canvasRef.current.height = 0;
      }
    },
    [kind, isOpen, result]
  );

  useEffect(() => {
    if (kind !== 'pdf' || !isOpen) return;
    const doc = pdfDocRef.current;
    const canvas = canvasRef.current;
    if (!doc || !canvas) return;

    let cancelled = false;
    let activeRenderTask: pdfjsLib.RenderTask | null = null;
    canvas.parentElement?.scrollTo(0, 0);
    setPdfRendering(true);
    setPdfError(null);

    const renderPage = async () => {
      try {
        const safePage = Math.min(Math.max(1, pdfPageNum), doc.numPages);
        const page = await doc.getPage(safePage);
        if (cancelled) {
          page.cleanup();
          return;
        }

        const baseViewport = page.getViewport({ scale: 1 });
        const fitScale = Math.min(1.75, Math.max(0.75, 680 / Math.max(1, baseViewport.width)));
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const viewport = page.getViewport({ scale: fitScale * dpr });

        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error(t('Canvas 2D context unavailable.'));

        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        activeRenderTask = page.render({ canvas, canvasContext: ctx, viewport });
        await activeRenderTask.promise;

        if (!cancelled) {
          setPdfPageMeta({
            w: Math.round(baseViewport.width),
            h: Math.round(baseViewport.height),
          });
          setPdfRendering(false);
        }
        page.cleanup();
      } catch (err) {
        if (cancelled) return;
        const msg = err instanceof Error ? err.message : String(err);
        if (!/cancelled/i.test(msg)) {
          setPdfError(t('Could not render PDF page preview.'));
        }
        setPdfRendering(false);
      }
    };

    void renderPage();

    return () => {
      cancelled = true;
      if (activeRenderTask) {
        try {
          activeRenderTask.cancel();
        } catch {
          // ignore
        }
      }
    };
  }, [kind, isOpen, pdfPageNum, pdfDocReadyTick]);

  // ---------------- Image Preview State ----------------
  const [imageSources, setImageSources] = useState<ImageEntrySource[]>([]);
  const [activeImageIdx, setActiveImageIdx] = useState<number>(0);
  const [activeImageUrl, setActiveImageUrl] = useState<string | null>(null);
  const [visibleThumbs, setVisibleThumbs] = useState<ActiveThumb[]>([]);
  const [imageDims, setImageDims] = useState<{ w: number; h: number } | null>(null);
  const [imageLoading, setImageLoading] = useState<boolean>(false);
  const [imageError, setImageError] = useState<string | null>(null);

  useEffect(() => {
    setActiveImageIdx(0);
    setImageDims(null);
    setImageError(null);

    if (kind !== 'image' || !isOpen) {
      setImageSources([]);
      return;
    }

    let cancelled = false;
    setImageLoading(true);

    const resolveSources = async () => {
      try {
        const files = result.zippedFiles ?? result.individualFiles;
        if (files?.length) {
          const list: ImageEntrySource[] = files.map((item) => ({
            name: item.fileName,
            getBlob: async () => item.blob,
          }));
          if (!cancelled) {
            setImageSources(list);
            setImageLoading(false);
          }
          return;
        }

        if (!cancelled) {
          setImageSources([
            {
              name: result.fileName,
              getBlob: async () => result.blob,
            },
          ]);
          setImageLoading(false);
        }
      } catch {
        if (!cancelled) {
          setImageError(t('Could not load image preview.'));
          setImageLoading(false);
        }
      }
    };

    void resolveSources();
    return () => {
      cancelled = true;
    };
  }, [kind, isOpen, result]);

  const thumbPageStart = Math.floor(activeImageIdx / THUMBS_PER_PAGE) * THUMBS_PER_PAGE;

  useEffect(() => {
    if (kind !== 'image' || !isOpen || imageSources.length === 0) {
      setActiveImageUrl(null);
      setVisibleThumbs([]);
      return;
    }

    let cancelled = false;
    const createdUrls: string[] = [];

    const loadVisibleUrls = async () => {
      try {
        const safeActive = Math.min(Math.max(0, activeImageIdx), imageSources.length - 1);
        const sliceEnd = Math.min(imageSources.length, thumbPageStart + THUMBS_PER_PAGE);
        const thumbs: ActiveThumb[] = [];
        let mainUrl: string | null = null;

        for (let idx = thumbPageStart; idx < sliceEnd; idx++) {
          const src = imageSources[idx];
          const blob = await src.getBlob();
          if (cancelled) return;
          const url = URL.createObjectURL(blob);
          createdUrls.push(url);
          thumbs.push({ index: idx, name: src.name, url });
          if (idx === safeActive) {
            mainUrl = url;
          }
        }

        if (!mainUrl) {
          const blob = await imageSources[safeActive].getBlob();
          if (cancelled) return;
          mainUrl = URL.createObjectURL(blob);
          createdUrls.push(mainUrl);
        }

        if (!cancelled) {
          setActiveImageUrl(mainUrl);
          setVisibleThumbs(thumbs);
        }
      } catch {
        if (!cancelled) {
          setImageError(t('Could not decode generated image preview.'));
        }
      }
    };

    void loadVisibleUrls();

    return () => {
      cancelled = true;
      createdUrls.forEach((url) => URL.revokeObjectURL(url));
      setActiveImageUrl(null);
      setVisibleThumbs([]);
    };
  }, [kind, isOpen, imageSources, activeImageIdx, thumbPageStart]);

  // ---------------- Excel / Word / Text Preview State ----------------
  const [excelPreview, setExcelPreview] = useState<{
    sheetName: string;
    rows: string[][];
    totalRows: number;
    maxCols: number;
  } | null>(null);
  const [textPreview, setTextPreview] = useState<{
    text: string;
    truncated: boolean;
  } | null>(null);
  const [docLoading, setDocLoading] = useState<boolean>(false);
  const [docError, setDocError] = useState<string | null>(null);

  useEffect(() => {
    setExcelPreview(null);
    setTextPreview(null);
    setDocError(null);

    if (!isOpen || (kind !== 'excel' && kind !== 'docx' && kind !== 'text')) {
      return;
    }

    let cancelled = false;
    setDocLoading(true);

    const loadDocContent = async () => {
      try {
        if (kind === 'excel') {
          const buf = await result.blob.arrayBuffer();
          if (cancelled) return;
          const wb = XLSX.read(buf, { type: 'array' });
          const firstSheetName = wb.SheetNames[0];
          if (!firstSheetName) {
            throw new Error(t('Spreadsheet contains no sheets.'));
          }
          const sheet = wb.Sheets[firstSheetName];
          const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
            header: 1,
            defval: '',
            blankrows: false,
          });
          const previewSlice = rawRows.slice(0, MAX_EXCEL_PREVIEW_ROWS).map((row) =>
            Array.isArray(row) ? row.map((cell) => String(cell ?? '')) : []
          );
          const maxCols = Math.max(
            1,
            ...previewSlice.map((r) => r.length)
          );
          const normalized = previewSlice.map((row) =>
            Array.from({ length: maxCols }, (_, i) => row[i] ?? '')
          );

          if (!cancelled) {
            setExcelPreview({
              sheetName: firstSheetName,
              rows: normalized,
              totalRows: rawRows.length,
              maxCols,
            });
            setDocLoading(false);
          }
          return;
        }

        if (kind === 'docx') {
          const buf = await result.blob.arrayBuffer();
          if (cancelled) return;
          const extracted = await mammoth.extractRawText({ arrayBuffer: buf });
          if (cancelled) return;
          const normalized = normalizePreviewText(
            extracted.value || result.previewText || '',
            3500
          );
          setTextPreview(normalized);
          setDocLoading(false);
          return;
        }

        // Plain Text / Markdown / HTML
        const rawText = await result.blob.text();
        if (cancelled) return;
        setTextPreview(normalizePreviewText(rawText, 3500));
        setDocLoading(false);
      } catch (err) {
        if (!cancelled) {
          setDocError(errorText(err, t('Unable to generate preview.')));
          setDocLoading(false);
        }
      }
    };

    void loadDocContent();

    return () => {
      cancelled = true;
    };
  }, [kind, isOpen, result]);

  if (kind === 'none') {
    return null;
  }

  return (
    <div
      data-testid="result-preview"
      className={inWindow ? '' : 'mt-4 border-t border-slate-100 pt-4 dark:border-slate-800'}
    >
      <div className={inWindow ? 'hidden' : 'flex flex-wrap items-center justify-between gap-2'}>
        <div className="flex flex-wrap items-center gap-2 text-xs font-semibold text-slate-600 dark:text-slate-300">
          <span>{t('Result Preview')}</span>
          {kind === 'pdf' && pdfPageMeta && isOpen && (
            <span className="font-normal text-slate-500 dark:text-slate-400 tabular-nums">
              · {pdfPageMeta.w} × {pdfPageMeta.h} pt ({getOrientationLabel(pdfPageMeta.w, pdfPageMeta.h)})
            </span>
          )}
          {kind === 'image' && imageDims && isOpen && (
            <span className="font-normal text-slate-500 dark:text-slate-400 tabular-nums">
              · {imageDims.w} × {imageDims.h} px ({getOrientationLabel(imageDims.w, imageDims.h)})
            </span>
          )}
        </div>

        <button
          type="button"
          aria-expanded={isOpen}
          onClick={() => setIsOpen((prev) => !prev)}
          className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors"
        >
          {isOpen ? (
            <>
              <EyeOff className="h-3.5 w-3.5" aria-hidden="true" />
              {t('Hide Preview')}
            </>
          ) : (
            <>
              <Eye className="h-3.5 w-3.5" aria-hidden="true" />
              {t('Show Preview')}
            </>
          )}
        </button>
      </div>

      {isOpen && (
        <div className="mt-3 rounded-lg border border-slate-200 bg-slate-50/70 p-3 dark:border-slate-700 dark:bg-slate-900/70">
          {/* 1. PDF Canvas Page-by-Page Preview */}
          {kind === 'pdf' && (
            <div>
              <div
                className={`mb-2.5 items-center justify-between gap-2 ${pdfError && pdfTotalPages === 1 ? 'hidden' : 'flex'}`}
              >
                <button
                  type="button"
                  onClick={() => setPdfPageNum((p) => Math.max(1, p - 1))}
                  disabled={pdfPageNum <= 1}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Prev')}
                </button>
                <span className="text-xs font-medium text-slate-600 dark:text-slate-300 tabular-nums">
                  {t('Page {page} of {total}', { page: pdfPageNum, total: pdfTotalPages })}
                  {pdfFile ? ` · ${pdfFile.fileName}` : ''}
                </span>
                <button
                  type="button"
                  onClick={() => setPdfPageNum((p) => Math.min(pdfTotalPages, p + 1))}
                  disabled={pdfPageNum >= pdfTotalPages}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  {t('Next')}
                  <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
              </div>

              {pdfError ? (
                <div className="py-6 text-center text-xs text-rose-600 dark:text-rose-400">
                  {pdfError}
                </div>
              ) : (
                <div
                  className={`relative flex min-h-[160px] items-center justify-center rounded-md bg-slate-100 p-2 dark:bg-slate-950 ${
                    inWindow ? 'max-h-[calc(100dvh-11rem)] overflow-auto overscroll-contain' : ''
                  }`}
                >
                  {(pdfLoading || pdfRendering) && (
                    <div className="absolute inset-0 z-10 flex items-center justify-center bg-white/60 dark:bg-slate-950/60">
                      <span className="inline-flex items-center gap-1.5 rounded-md bg-white px-2.5 py-1 text-xs font-medium text-slate-600 shadow-xs dark:bg-slate-800 dark:text-slate-300">
                        <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                        {t('Rendering page...')}
                      </span>
                    </div>
                  )}
                  <canvas
                    ref={canvasRef}
                    data-testid="pdf-preview-canvas"
                    className={`${inWindow ? 'm-auto' : 'max-h-[420px]'} max-w-full rounded border border-slate-200 bg-white shadow-xs dark:border-slate-700`}
                  />
                </div>
              )}
            </div>
          )}

          {/* 2. PNG / JPG Image Preview (Single, Direct Multiple, or ZIP) */}
          {kind === 'image' && (
            <div>
              {imageSources.length > 1 && (
                <div className="mb-2.5 flex flex-wrap items-center justify-between gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      setImageDims(null);
                      setActiveImageIdx((idx) => Math.max(0, idx - 1));
                    }}
                    disabled={activeImageIdx <= 0}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                  >
                    <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
                    {t('Prev')}
                  </button>
                  <span className="text-xs font-medium text-slate-600 dark:text-slate-300 tabular-nums">
                    {t('Image {n} of {total}', { n: activeImageIdx + 1, total: imageSources.length })}
                    {imageSources[activeImageIdx] ? ` · ${imageSources[activeImageIdx].name}` : ''}
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setImageDims(null);
                      setActiveImageIdx((idx) => Math.min(imageSources.length - 1, idx + 1));
                    }}
                    disabled={activeImageIdx >= imageSources.length - 1}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                  >
                    {t('Next')}
                    <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>
              )}

              {imageError ? (
                <div className="py-6 text-center text-xs text-rose-600 dark:text-rose-400">
                  {imageError}
                </div>
              ) : imageLoading || !activeImageUrl ? (
                <div className="flex min-h-[140px] items-center justify-center text-xs text-slate-500 dark:text-slate-400">
                  <Loader2 className="mr-1.5 h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                  {t('Loading image preview...')}
                </div>
              ) : (
                <div className="flex items-center justify-center rounded-md bg-white p-2 dark:bg-slate-950">
                  <img
                    src={activeImageUrl}
                    alt={t('{name} preview', { name: imageSources[activeImageIdx]?.name || result.fileName })}
                    onLoad={(e) => {
                      setImageDims({
                        w: e.currentTarget.naturalWidth,
                        h: e.currentTarget.naturalHeight,
                      });
                    }}
                    onError={() => setImageError(t('Could not load image preview.'))}
                    className={`${inWindow ? 'max-h-[calc(100dvh-9rem)]' : 'max-h-80'} max-w-full rounded object-contain`}
                  />
                </div>
              )}

              {visibleThumbs.length > 1 && (
                <div className="mt-3 grid grid-cols-4 gap-2 sm:grid-cols-8">
                  {visibleThumbs.map((thumb) => {
                    const selected = thumb.index === activeImageIdx;
                    return (
                      <button
                        key={`${thumb.index}-${thumb.name}`}
                        type="button"
                        onClick={() => {
                          setImageDims(null);
                          setActiveImageIdx(thumb.index);
                        }}
                        aria-label={t('Preview {name}', { name: thumb.name })}
                        aria-current={selected ? 'true' : undefined}
                        className={`overflow-hidden rounded-md border bg-white p-1 transition-colors dark:bg-slate-950 ${
                          selected
                            ? 'border-rose-600 ring-1 ring-rose-600 dark:border-rose-500 dark:ring-rose-500'
                            : 'border-slate-200 hover:border-slate-400 dark:border-slate-700 dark:hover:border-slate-500'
                        }`}
                      >
                        <img
                          src={thumb.url}
                          alt={t('{name} thumbnail', { name: thumb.name })}
                          className="h-14 w-full object-contain"
                        />
                      </button>
                    );
                  })}
                </div>
              )}
            </div>
          )}

          {/* 3. Excel Table Preview (First ~25 rows) */}
          {kind === 'excel' && (
            <div>
              {docError ? (
                <div className="py-4 text-center text-xs text-rose-600 dark:text-rose-400">
                  {docError}
                </div>
              ) : docLoading ? (
                <div className="flex min-h-[100px] items-center justify-center text-xs text-slate-500 dark:text-slate-400">
                  <Loader2 className="mr-1.5 h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                  {t('Loading spreadsheet preview...')}
                </div>
              ) : excelPreview && excelPreview.rows.length > 0 ? (
                <div>
                  <div className="mb-2 text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
                    {t('Sheet “{name}” · Showing {shown} of {total} rows', {
                      name: excelPreview.sheetName,
                      shown: excelPreview.rows.length,
                      total: excelPreview.totalRows,
                    })}
                  </div>
                  <div className="max-h-72 overflow-auto rounded-md border border-slate-200 bg-white dark:border-slate-700 dark:bg-slate-950">
                    <table className="min-w-full border-collapse text-left text-xs">
                      <thead className="sticky top-0 bg-slate-100 text-slate-700 dark:bg-slate-800 dark:text-slate-200">
                        <tr>
                          {excelPreview.rows[0].map((cell, cIdx) => (
                            <th
                              key={cIdx}
                              title={cell}
                              className="max-w-[200px] truncate border-b border-r border-slate-200 px-2.5 py-1.5 font-semibold last:border-r-0 dark:border-slate-700"
                            >
                              {cell || t('Col {n}', { n: cIdx + 1 })}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                        {excelPreview.rows.slice(1).map((row, rIdx) => (
                          <tr
                            key={rIdx}
                            className="hover:bg-slate-50 dark:hover:bg-slate-900/60"
                          >
                            {row.map((cell, cIdx) => (
                              <td
                                key={cIdx}
                                title={cell}
                                className="max-w-[200px] truncate border-r border-slate-100 px-2.5 py-1.5 text-slate-700 last:border-r-0 dark:border-slate-800 dark:text-slate-300"
                              >
                                {cell}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              ) : (
                <div className="py-4 text-center text-xs text-slate-500 dark:text-slate-400">
                  {t('No rows available to preview.')}
                </div>
              )}
            </div>
          )}

          {/* 4. Word (.docx) / Text / Markdown / HTML Preview */}
          {(kind === 'docx' || kind === 'text') && (
            <div>
              {docError ? (
                <div className="py-4 text-center text-xs text-rose-600 dark:text-rose-400">
                  {docError}
                </div>
              ) : docLoading ? (
                <div className="flex min-h-[100px] items-center justify-center text-xs text-slate-500 dark:text-slate-400">
                  <Loader2 className="mr-1.5 h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                  {t('Loading document preview...')}
                </div>
              ) : textPreview && textPreview.text ? (
                <pre
                  className={`max-h-64 overflow-y-auto whitespace-pre-wrap rounded-md border border-slate-200 bg-white p-3 text-xs leading-relaxed text-slate-700 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-300 ${
                    kind === 'docx' ? 'font-sans' : 'font-mono'
                  }`}
                >
                  {textPreview.text}
                  {textPreview.truncated ? `\n\n${t('… (preview truncated; download file for full content)')}` : ''}
                </pre>
              ) : (
                <div className="py-4 text-center text-xs text-slate-500 dark:text-slate-400">
                  {t('No readable text content found to preview.')}
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
