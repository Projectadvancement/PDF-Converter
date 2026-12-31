import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type * as pdfjsLib from 'pdfjs-dist';
import {
  Calendar,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Copy,
  Download,
  Droplets,
  Eraser,
  Eye,
  FileSignature,
  Hash,
  ImagePlus,
  Loader2,
  Lock,
  PenLine,
  RotateCcw,
  ShieldAlert,
  ShieldCheck,
  Sparkles,
  Trash2,
  Type,
  X,
} from 'lucide-react';
import { formatFileSize, limitRenderScale, MAX_SCREEN_PIXELS } from '../utils/formatters';
import { troublesOf } from '../utils/fileTrouble';
import { pdfError } from '../utils/loadPdf';
import { openPdf, openPdfForEditing } from '../utils/openPdf';
import {
  applyProtectStampsToPdf,
  clampStampRect,
  type PageSize,
  putStampOnAllPages,
  formatTodayStampText,
  normalizeUploadedPngToRam,
  type PlacedStamp,
  PROTECT_PREVIEW_MAX_BYTES,
  PROTECT_PREVIEW_MAX_PAGES,
  renderTypedSignatureToPng,
  resizeStampRect,
  shouldAutoRenderProtectPreview,
  trimCanvasToTransparentPng,
} from '../utils/protectPdf';
import { forgetSignature, loadSignature, type SavedSignature, saveSignature, toPngUrl } from '../utils/savedSignature';
import { createSamplePdf } from '../utils/sampleGenerator';
import { CleanTab } from './CleanTab';
import { ContinueWith } from './ContinueWith';
import { FileName } from './FileName';
import { JobProgress } from './JobProgress';
import { PrintButton } from './PrintButton';
import { DropZone } from './DropZone';
import { FileTips } from './FileTips';
import { PageNumbersTab } from './PageNumbersTab';
import { RedactTab } from './RedactTab';
import { StepHeader } from './StepHeader';
import { UndoButton } from './UndoButton';
import { WatermarkTab } from './WatermarkTab';
import { t } from '../utils/i18n';
import { useError } from '../utils/useError';
import { useJob } from '../utils/useJob';
import { useNewName } from '../utils/useNewName';
import { pageOfChange, useUndo } from '../utils/useUndo';

interface ProtectToolProps {
  /** A finished PDF passed on by another tool. */
  initialFiles?: File[];
  /** Opens on Redact instead of Sign. */
  startWithRedact?: boolean;
  onBack: () => void;
}

type ProtectSubTab = 'sign-stamp' | 'watermark' | 'page-numbers' | 'redact' | 'clean';
type StampCreatorTab = 'draw' | 'type' | 'upload' | 'text';

const PROTECT_SUB_TABS: Array<{
  id: ProtectSubTab;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  { id: 'sign-stamp', label: t('Sign & Stamp'), icon: FileSignature },
  { id: 'watermark', label: t('Watermark'), icon: Droplets },
  { id: 'page-numbers', label: t('Page Numbers'), icon: Hash },
  { id: 'redact', label: t('Redact'), icon: ShieldAlert },
  { id: 'clean', label: t('Clean'), icon: Sparkles },
];

const INK_COLORS: Array<{ id: string; label: string; hex: string }> = [
  { id: 'black', label: t('Black'), hex: '#0F172A' },
  { id: 'blue', label: t('Blue'), hex: '#1D4ED8' },
  { id: 'red', label: t('Red'), hex: '#DC2626' },
];

const FORGET_BUTTON =
  'rounded-md px-2 py-1 text-xs font-semibold text-rose-600 hover:bg-rose-50 dark:text-rose-400 dark:hover:bg-rose-950/40';

function releaseCanvas(canvas: HTMLCanvasElement | null) {
  if (!canvas) return;
  canvas.width = 0;
  canvas.height = 0;
}

function triggerCleanDownload(blob: Blob, fileName: string) {
  const tempUrl = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = tempUrl;
  link.download = fileName;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(tempUrl), 60_000);
}

export const ProtectTool: React.FC<ProtectToolProps> = ({ initialFiles, startWithRedact = false, onBack }) => {
  const [activeSubTab, setActiveSubTab] = useState<ProtectSubTab>(startWithRedact ? 'redact' : 'sign-stamp');
  const [extraTabStep, setExtraTabStep] = useState<1 | 2 | 3>(1);
  const [creatorTab, setCreatorTab] = useState<StampCreatorTab>('draw');
  const [inkHex, setInkHex] = useState<string>(INK_COLORS[0].hex);

  // Source PDF (kept strictly in RAM)
  const [sourceFile, setSourceFile] = useState<File | null>(initialFiles?.[0] ?? null);
  /**
   * The passed-on file opens in every sub-tab until something is done with it. After that it must not come
   * back: someone who has just covered names in it could take the uncovered file for the finished one.
   */
  const [passedOnFile, setPassedOnFile] = useState(sourceFile);
  const [totalPages, setTotalPages] = useState<number>(0);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [pageLoading, setPageLoading] = useState<boolean>(false);
  const [pageRendering, setPageRendering] = useState<boolean>(false);
  const [editorDocReadyTick, setEditorDocReadyTick] = useState<number>(0);
  const [error, setError, troubles] = useError();

  const editorPdfDocRef = useRef<pdfjsLib.PDFDocumentProxy | null>(null);
  const editorCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const overlayRef = useRef<HTMLDivElement | null>(null);
  const [overlaySize, setOverlaySize] = useState<{ width: number; height: number }>({
    width: 600,
    height: 800,
  });

  // Signature Draw Pad
  const padCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const isDrawingRef = useRef<boolean>(false);
  const lastPointRef = useRef<{ x: number; y: number } | null>(null);
  const [hasDrawnInk, setHasDrawnInk] = useState<boolean>(false);

  // Typed Signature
  const [typedName, setTypedName] = useState<string>('');

  // Uploaded PNG Signature (strictly in RAM)
  const [uploadedSig, setUploadedSig] = useState<{
    name: string;
    pngBytes: Uint8Array;
    aspectRatio: number;
    previewUrl: string;
  } | null>(null);

  // Stored on this device only after the box was ticked. One that is already stored stays until it is forgotten.
  const [savedSignature, setSavedSignature] = useState<SavedSignature | null>(loadSignature);
  const savedSignatureUrl = useMemo(() => savedSignature && toPngUrl(savedSignature.pngBytes), [savedSignature]);
  const [remember, setRemember] = useState(false);
  const rememberSignature = (signature: SavedSignature) => {
    setRemember(false);
    if (saveSignature(signature)) setSavedSignature(signature);
    else setError(t('This signature could not be remembered. The picture is too big, or your browser does not allow it.'));
  };
  const handleForgetSignature = () => {
    forgetSignature();
    setSavedSignature(null);
  };

  // Date & Custom Text Stamp
  const [customStampText, setCustomStampText] = useState<string>('');

  // Placed Stamps on Pages (RAM-only)
  const { list: stamps, canUndo, change: setStamps, reset: resetStamps, undo } = useUndo<PlacedStamp>();
  /** The pictures of all stamps, also of removed ones, because Undo can bring those back. */
  const stampUrls = useRef<string[]>([]);
  const uploadedSigRef = useRef(uploadedSig);
  uploadedSigRef.current = uploadedSig;
  const [selectedStampId, setSelectedStampId] = useState<string | null>(null);

  // Drag / Resize Interaction Refs
  const interactionRef = useRef<{
    type: 'drag' | 'resize';
    stampId: string;
    startClientX: number;
    startClientY: number;
    startRect: { xPct: number; yPct: number; wPct: number; hPct: number };
    aspectRatio: number | null;
    hasMoved?: boolean;
  } | null>(null);

  // Processing & Result State
  const { processing, progress, statusMsg, run, cancel } = useJob(setError, sourceFile ? [sourceFile] : []);
  const [protectedResult, setProtectedResult] = useState<{
    blob: Blob;
    fileName: string;
    pageCount: number;
    note?: string;
  } | null>(null);
  const { shownName, named, rename } = useNewName(sourceFile, setProtectedResult);

  // Result Preview State (with lag protection)
  const [manualPreviewUnlocked, setManualPreviewUnlocked] = useState<boolean>(false);
  const [previewPageNum, setPreviewPageNum] = useState<number>(1);
  const [previewTotalPages, setPreviewTotalPages] = useState<number>(1);
  const [previewLoading, setPreviewLoading] = useState<boolean>(false);
  const [previewRendering, setPreviewRendering] = useState<boolean>(false);
  const [previewDocReadyTick, setPreviewDocReadyTick] = useState<number>(0);
  const previewPdfDocRef = useRef<pdfjsLib.PDFDocumentProxy | null>(null);
  const resultCanvasRef = useRef<HTMLCanvasElement | null>(null);

  const revokeStampUrls = useCallback(() => {
    stampUrls.current.forEach((url) => URL.revokeObjectURL(url));
    stampUrls.current = [];
  }, []);

  // Unmount-only RAM & blob: URL cleanup
  useEffect(() => {
    return () => {
      revokeStampUrls();
      if (uploadedSigRef.current?.previewUrl) {
        URL.revokeObjectURL(uploadedSigRef.current.previewUrl);
      }
      const edDoc = editorPdfDocRef.current;
      editorPdfDocRef.current = null;
      if (edDoc) {
        void edDoc.cleanup().catch(() => {});
        void edDoc.loadingTask.destroy().catch(() => {});
      }
      const prDoc = previewPdfDocRef.current;
      previewPdfDocRef.current = null;
      if (prDoc) {
        void prDoc.cleanup().catch(() => {});
        void prDoc.loadingTask.destroy().catch(() => {});
      }
      releaseCanvas(editorCanvasRef.current);
      releaseCanvas(padCanvasRef.current);
      releaseCanvas(resultCanvasRef.current);
    };
  }, [revokeStampUrls]);

  // Keep overlay pixel dimensions synced for accurate text-stamp scaling preview
  useEffect(() => {
    const el = overlayRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const updateSize = () => {
      const rect = el.getBoundingClientRect();
      if (rect.width > 0 && rect.height > 0) {
        setOverlaySize({ width: rect.width, height: rect.height });
      }
    };
    updateSize();
    const obs = new ResizeObserver(updateSize);
    obs.observe(el);
    return () => obs.disconnect();
  }, [sourceFile, currentPage, editorDocReadyTick, protectedResult]);

  // Load source PDF for editor page-by-page rendering
  useEffect(() => {
    const prevDoc = editorPdfDocRef.current;
    editorPdfDocRef.current = null;
    if (prevDoc) {
      void prevDoc.cleanup().catch(() => {});
      void prevDoc.loadingTask.destroy().catch(() => {});
    }

    if (!sourceFile) {
      setTotalPages(0);
      setCurrentPage(1);
      releaseCanvas(editorCanvasRef.current);
      return;
    }

    let cancelled = false;
    setPageLoading(true);
    setError(null);

    const loadSourcePdf = async () => {
      try {
        const buf = await sourceFile.arrayBuffer();
        if (cancelled) return;
        const doc = await openPdfForEditing(new Uint8Array(buf));
        if (cancelled) {
          await doc.cleanup().catch(() => {});
          await doc.loadingTask.destroy().catch(() => {});
          return;
        }
        editorPdfDocRef.current = doc;
        setTotalPages(doc.numPages);
        setCurrentPage(1);
        setPageLoading(false);
        setEditorDocReadyTick((t) => t + 1);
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
    };
  }, [sourceFile]);

  // Render active page onto editor <canvas>
  useEffect(() => {
    const doc = editorPdfDocRef.current;
    const canvas = editorCanvasRef.current;
    if (!doc || !canvas || !sourceFile || protectedResult) return;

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
        const targetW = 760;
        const fitScale = Math.min(2.0, Math.max(0.85, targetW / Math.max(1, baseVp.width)));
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
          setPageRendering(false);
          const rect = canvas.getBoundingClientRect();
          if (rect.width > 0 && rect.height > 0) {
            setOverlaySize({ width: rect.width, height: rect.height });
          }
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
  }, [sourceFile, currentPage, editorDocReadyTick, protectedResult]);

  // Lag-protected Result Preview PDF loading
  const autoPreviewEligible = protectedResult
    ? shouldAutoRenderProtectPreview(protectedResult.blob.size, protectedResult.pageCount)
    : false;
  const shouldRenderResultPreview = Boolean(
    protectedResult && (autoPreviewEligible || manualPreviewUnlocked)
  );

  useEffect(() => {
    const prev = previewPdfDocRef.current;
    previewPdfDocRef.current = null;
    if (prev) {
      void prev.cleanup().catch(() => {});
      void prev.loadingTask.destroy().catch(() => {});
    }

    if (!protectedResult || !shouldRenderResultPreview) {
      releaseCanvas(resultCanvasRef.current);
      return;
    }

    let cancelled = false;
    setPreviewLoading(true);
    setPreviewPageNum(1);
    setPreviewTotalPages(protectedResult.pageCount);

    const loadPreviewDoc = async () => {
      try {
        const buf = await protectedResult.blob.arrayBuffer();
        if (cancelled) return;
        const task = openPdf(new Uint8Array(buf));
        const doc = await task.promise;
        if (cancelled) {
          await doc.cleanup().catch(() => {});
          await task.destroy().catch(() => {});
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
      const existing = previewPdfDocRef.current;
      previewPdfDocRef.current = null;
      if (existing) {
        void existing.cleanup().catch(() => {});
        void existing.loadingTask.destroy().catch(() => {});
      }
      releaseCanvas(resultCanvasRef.current);
    };
  }, [protectedResult?.blob, shouldRenderResultPreview]);

  useEffect(() => {
    if (!shouldRenderResultPreview) return;
    const doc = previewPdfDocRef.current;
    const canvas = resultCanvasRef.current;
    if (!doc || !canvas) return;

    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;
    setPreviewRendering(true);

    const renderPreviewPage = async () => {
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

    void renderPreviewPage();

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

  const handleResetAll = () => {
    revokeStampUrls();
    resetStamps();
    setSelectedStampId(null);

    if (uploadedSigRef.current?.previewUrl) {
      URL.revokeObjectURL(uploadedSigRef.current.previewUrl);
    }
    setUploadedSig(null);

    const edDoc = editorPdfDocRef.current;
    editorPdfDocRef.current = null;
    if (edDoc) {
      void edDoc.cleanup().catch(() => {});
      void edDoc.loadingTask.destroy().catch(() => {});
    }
    const prDoc = previewPdfDocRef.current;
    previewPdfDocRef.current = null;
    if (prDoc) {
      void prDoc.cleanup().catch(() => {});
      void prDoc.loadingTask.destroy().catch(() => {});
    }

    releaseCanvas(editorCanvasRef.current);
    releaseCanvas(resultCanvasRef.current);
    handleClearPad();

    setSourceFile(null);
    setTotalPages(0);
    setCurrentPage(1);
    setProtectedResult(null);
    setManualPreviewUnlocked(false);
    setTypedName('');
    setCustomStampText('');
    setError(null);
  };

  const handleFileSelected = (picked: File[]) => {
    const file = picked[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
      setError(t('Please choose a valid PDF (.pdf) file.'));
      return;
    }
    revokeStampUrls();
    resetStamps();
    setSelectedStampId(null);
    setProtectedResult(null);
    setManualPreviewUnlocked(false);
    setError(null);
    setSourceFile(file);
  };

  // ---------------- Signature Pad Pointer Handlers ----------------
  const getPadCoords = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = padCanvasRef.current;
    if (!canvas) return { x: 0, y: 0 };
    const rect = canvas.getBoundingClientRect();
    return {
      x: ((e.clientX - rect.left) / Math.max(1, rect.width)) * canvas.width,
      y: ((e.clientY - rect.top) / Math.max(1, rect.height)) * canvas.height,
    };
  };

  const handlePadPointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = padCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    canvas.setPointerCapture(e.pointerId);
    const pt = getPadCoords(e);
    isDrawingRef.current = true;
    lastPointRef.current = pt;

    ctx.strokeStyle = inkHex;
    ctx.fillStyle = inkHex;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.lineWidth = 4.2;

    ctx.beginPath();
    ctx.arc(pt.x, pt.y, 2.1, 0, Math.PI * 2);
    ctx.fill();
    setHasDrawnInk(true);
  };

  const handlePadPointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!isDrawingRef.current) return;
    const canvas = padCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    const pt = getPadCoords(e);
    const last = lastPointRef.current ?? pt;
    const midX = (last.x + pt.x) / 2;
    const midY = (last.y + pt.y) / 2;

    ctx.strokeStyle = inkHex;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.lineWidth = 4.2;

    ctx.beginPath();
    ctx.moveTo(last.x, last.y);
    ctx.quadraticCurveTo(last.x, last.y, midX, midY);
    ctx.lineTo(pt.x, pt.y);
    ctx.stroke();

    lastPointRef.current = pt;
  };

  const handlePadPointerUp = () => {
    isDrawingRef.current = false;
    lastPointRef.current = null;
  };

  const handleClearPad = () => {
    const canvas = padCanvasRef.current;
    if (canvas) {
      const ctx = canvas.getContext('2d');
      ctx?.clearRect(0, 0, canvas.width, canvas.height);
    }
    setHasDrawnInk(false);
  };

  // ---------------- Stamp Placement Helpers ----------------
  const placeImageStampOnPage = (
    pngBytes: Uint8Array,
    aspectRatio: number,
    label: string
  ) => {
    setError(null);
    const pageAspect = overlaySize.width / Math.max(1, overlaySize.height);
    const defaultW = Math.min(0.38, Math.max(0.18, 0.28));
    const computedH = (defaultW * pageAspect) / Math.max(0.25, aspectRatio);
    const safeRect = clampStampRect({
      xPct: 0.34,
      yPct: 0.62,
      wPct: defaultW,
      hPct: Math.min(0.32, Math.max(0.05, computedH)),
    });

    const blobCopy = new Uint8Array(pngBytes);
    const previewUrl = URL.createObjectURL(new Blob([blobCopy], { type: 'image/png' }));
    stampUrls.current.push(previewUrl);
    const id = `stamp-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;

    const next: PlacedStamp = {
      id,
      pageNumber: currentPage,
      kind: 'signature',
      label,
      xPct: safeRect.xPct,
      yPct: safeRect.yPct,
      wPct: safeRect.wPct,
      hPct: safeRect.hPct,
      pngBytes: blobCopy,
      previewUrl,
      colorHex: inkHex,
      aspectRatio,
    };

    setStamps((prev) => [...prev, next]);
    setSelectedStampId(id);
    if (remember) rememberSignature({ pngBytes: blobCopy, aspectRatio });
  };

  const handlePlaceDrawnSignature = async () => {
    const canvas = padCanvasRef.current;
    if (!canvas) return;
    const trimmed = await trimCanvasToTransparentPng(canvas, 10);
    if (!trimmed) {
      setError(t('Draw a signature on the pad before placing it.'));
      return;
    }
    placeImageStampOnPage(trimmed.pngBytes, trimmed.aspectRatio, t('Signature'));
  };

  const handlePlaceTypedSignature = async () => {
    if (!typedName.trim()) {
      setError(t('Type your name to generate a signature stamp.'));
      return;
    }
    const rendered = await renderTypedSignatureToPng(typedName, inkHex);
    if (!rendered) {
      setError(t('Could not render typed signature.'));
      return;
    }
    placeImageStampOnPage(rendered.pngBytes, rendered.aspectRatio, t('Signature ({name})', { name: typedName.trim() }));
  };

  const handleUploadSignaturePng = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.png') && file.type !== 'image/png') {
      setError(t('Please upload a PNG (.png) signature image.'));
      return;
    }
    try {
      setError(null);
      const normalized = await normalizeUploadedPngToRam(file);
      if (uploadedSig?.previewUrl) {
        URL.revokeObjectURL(uploadedSig.previewUrl);
      }
      const blobCopy = new Uint8Array(normalized.pngBytes);
      const previewUrl = URL.createObjectURL(
        new Blob([blobCopy], { type: 'image/png' })
      );
      setUploadedSig({
        name: file.name,
        pngBytes: blobCopy,
        aspectRatio: normalized.aspectRatio,
        previewUrl,
      });
    } catch {
      setError(t('Could not read the uploaded PNG signature image.'));
    }
  };

  const handlePlaceUploadedPng = () => {
    if (!uploadedSig) {
      setError(t('Upload a PNG signature image first.'));
      return;
    }
    placeImageStampOnPage(uploadedSig.pngBytes, uploadedSig.aspectRatio, uploadedSig.name);
  };

  const placeTextOrDateStamp = (kind: 'date' | 'text', text: string) => {
    const clean = text.trim();
    if (!clean) {
      setError(t('Enter text for your stamp before placing it.'));
      return;
    }
    setError(null);
    const widthPct = Math.min(0.45, Math.max(0.18, clean.length * 0.015 + 0.08));
    const safeRect = clampStampRect({
      xPct: 0.34,
      yPct: kind === 'date' ? 0.78 : 0.5,
      wPct: widthPct,
      hPct: 0.055,
    });
    const id = `stamp-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
    const next: PlacedStamp = {
      id,
      pageNumber: currentPage,
      kind,
      label: kind === 'date' ? t('Date ({date})', { date: clean }) : clean,
      xPct: safeRect.xPct,
      yPct: safeRect.yPct,
      wPct: safeRect.wPct,
      hPct: safeRect.hPct,
      text: clean,
      colorHex: inkHex,
      aspectRatio: 4,
    };
    setStamps((prev) => [...prev, next]);
    setSelectedStampId(id);
  };

  const handleDeleteStamps = (gone: PlacedStamp[]) => {
    const ids = new Set(gone.map(({ id }) => id));
    setStamps((prev) => prev.filter(({ id }) => !ids.has(id)));
    if (selectedStampId && ids.has(selectedStampId)) setSelectedStampId(null);
  };

  const [copyingStamp, setCopyingStamp] = useState(false);
  const handlePutOnAllPages = async (stamp: PlacedStamp) => {
    const doc = editorPdfDocRef.current;
    if (!doc) return;
    setError(null);
    setCopyingStamp(true);
    try {
      const sizes: PageSize[] = [];
      for (let page = 1; page <= doc.numPages; page++) {
        const { width, height } = (await doc.getPage(page)).getViewport({ scale: 1 });
        sizes.push({ width, height });
      }
      // Unless another file was opened meanwhile.
      if (editorPdfDocRef.current === doc) setStamps((prev) => putStampOnAllPages(prev, stamp.id, sizes));
    } catch {
      if (editorPdfDocRef.current === doc) setError(t('Unable to render this PDF page.'));
    } finally {
      setCopyingStamp(false);
    }
  };

  const handleClearAllStamps = () => {
    setStamps(() => []);
    setSelectedStampId(null);
  };

  const handleUndo = () => {
    const step = undo();
    if (!step) return;
    setCurrentPage(pageOfChange(stamps, step, currentPage));
    setError(null);
  };

  // ---------------- Drag & Resize Pointer Handlers ----------------
  const handleStampPointerDown = (
    e: React.PointerEvent<HTMLElement>,
    stamp: PlacedStamp,
    mode: 'drag' | 'resize'
  ) => {
    e.stopPropagation();
    e.preventDefault();
    setSelectedStampId(stamp.id);
    e.currentTarget.setPointerCapture(e.pointerId);

    interactionRef.current = {
      type: mode,
      stampId: stamp.id,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startRect: {
        xPct: stamp.xPct,
        yPct: stamp.yPct,
        wPct: stamp.wPct,
        hPct: stamp.hPct,
      },
      aspectRatio: stamp.kind === 'signature' ? stamp.aspectRatio : null,
    };
  };

  const handleStampPointerMove = (e: React.PointerEvent<HTMLElement>) => {
    const active = interactionRef.current;
    if (!active) return;
    const container = overlayRef.current;
    if (!container) return;
    const rect = container.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return;

    const deltaXPct = (e.clientX - active.startClientX) / rect.width;
    const deltaYPct = (e.clientY - active.startClientY) / rect.height;
    // A click alone is no step for Undo.
    if (!active.hasMoved && !deltaXPct && !deltaYPct) return;
    active.hasMoved = true;

    setStamps((prev) =>
      prev.map((item) => {
        if (item.id !== active.stampId) return item;
        if (active.type === 'drag') {
          const moved = clampStampRect({
            ...active.startRect,
            xPct: active.startRect.xPct + deltaXPct,
            yPct: active.startRect.yPct + deltaYPct,
          });
          return { ...item, ...moved };
        }
        const pageAspect = rect.width / rect.height;
        const resized = resizeStampRect(
          active.startRect,
          deltaXPct,
          pageAspect,
          active.aspectRatio
        );
        return { ...item, ...resized };
      }), active
    );
  };

  const handleStampPointerUp = () => {
    interactionRef.current = null;
  };

  // ---------------- Apply & Save Protected PDF ----------------
  const handleApplyAndProtect = async () => {
    if (!sourceFile) return;
    if (stamps.length === 0) {
      setError(t('Place at least one signature, date, or text stamp on a page first.'));
      return;
    }

    setProtectedResult(null);
    setManualPreviewUnlocked(false);
    await run(
      t('Preparing protected PDF...'),
      (report) => applyProtectStampsToPdf(sourceFile, stamps, report),
      (output) => setProtectedResult(named(output)),
      t('Failed to apply stamps to PDF.')
    );
  };

  const dropPassedOnFile = useCallback(() => setPassedOnFile(null), []);
  const handleExtraTabStep = useCallback((step: 1 | 2 | 3) => {
    setExtraTabStep(step);
    if (step !== 2) setPassedOnFile(null);
  }, []);
  useEffect(() => {
    if (activeSubTab === 'sign-stamp' && (!sourceFile || stamps.length > 0)) setPassedOnFile(null);
  }, [activeSubTab, sourceFile, stamps]);

  const todayFormatted = formatTodayStampText();
  const currentStep: 1 | 2 | 3 = protectedResult ? 3 : sourceFile ? 2 : 1;
  const currentPageStamps = stamps.filter((s) => s.pageNumber === currentPage);
  // The copies of one stamp share a line in the list.
  const stampGroups = new Map<string, PlacedStamp[]>();
  for (const stamp of stamps) {
    const key = stamp.groupId ?? stamp.id;
    stampGroups.set(key, [...(stampGroups.get(key) ?? []), stamp]);
  }

  const handleSelectSubTab = (nextTab: ProtectSubTab) => {
    if (nextTab === activeSubTab) return;
    if (activeSubTab === 'sign-stamp') {
      handleResetAll();
    }
    if (nextTab === 'sign-stamp') setSourceFile(passedOnFile);
    setExtraTabStep(1);
    setActiveSubTab(nextTab);
  };

  const activeHeaderStep: 1 | 2 | 3 =
    activeSubTab === 'sign-stamp' ? currentStep : extraTabStep;

  const activeHeaderDesc =
    activeSubTab === 'watermark'
      ? t('Apply diagonal or tiled text watermarks across pages with custom opacity, size, color, and cover-skip options in RAM.')
      : activeSubTab === 'page-numbers'
        ? t('Stamp clean page numbers in any corner or margin with flexible formats and cover-skip options in RAM.')
        : activeSubTab === 'redact'
          ? t('Permanently black out sensitive regions, searched text, emails, phones, and IDs by flattening redacted pages cleanly in RAM.')
          : activeSubTab === 'clean'
            ? t('Strip hidden author details, attached files, scripts, and leftover data from a PDF before sharing it, cleanly in RAM.')
            : t('Sign PDFs with drawn, typed, or uploaded PNG signatures and add date or text stamps cleanly in RAM.');

  const activeStep2Label =
    activeSubTab === 'watermark'
      ? t('Configure Watermark')
      : activeSubTab === 'page-numbers'
        ? t('Configure Page Numbers')
        : activeSubTab === 'redact'
          ? t('Mark & Redact')
          : activeSubTab === 'clean'
            ? t('Choose What to Remove')
            : t('Sign & Place Stamps');

  return (
    <section className="mx-auto max-w-6xl px-4 py-8 sm:px-6">
      <StepHeader
        title={t('Protect PDF')}
        description={activeHeaderDesc}
        currentStep={activeHeaderStep}
        step2Label={activeStep2Label}
        onBack={onBack}
      />

      {/* Protect Tool Sub-Tabs */}
      <div className="mb-6 flex flex-wrap items-center justify-between gap-3 rounded-xl border border-slate-200 bg-white px-4 py-2.5 dark:border-slate-800 dark:bg-[#131A26]">
        <div role="tablist" aria-label={t('Protect tools')} className="flex flex-wrap items-center gap-2">
          {PROTECT_SUB_TABS.map((tab) => {
            const active = activeSubTab === tab.id;
            const TabIcon = tab.icon;
            return (
              <button
                key={tab.id}
                type="button"
                role="tab"
                aria-selected={active}
                onClick={() => handleSelectSubTab(tab.id)}
                disabled={processing}
                className={`inline-flex items-center gap-2 rounded-lg px-3.5 py-2 text-xs font-semibold transition-colors disabled:opacity-60 ${
                  active
                    ? 'bg-rose-600 text-white shadow-xs'
                    : 'text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800'
                }`}
              >
                <TabIcon className="h-3.5 w-3.5" aria-hidden="true" />
                {tab.label}
              </button>
            );
          })}
        </div>

        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-500 dark:text-slate-400">
          <Lock className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
          {savedSignature ? t('Files never saved · Signature remembered on this device') : t('RAM-only · Files never saved')}
          {savedSignature && (
            <button type="button" onClick={handleForgetSignature} className={FORGET_BUTTON}>
              {t('Forget')}
            </button>
          )}
        </span>
      </div>

      {activeSubTab === 'watermark' && (
        <WatermarkTab initialFile={passedOnFile} onStepChange={handleExtraTabStep} />
      )}

      {activeSubTab === 'page-numbers' && (
        <PageNumbersTab initialFile={passedOnFile} onStepChange={handleExtraTabStep} />
      )}

      {activeSubTab === 'redact' && (
        <RedactTab initialFile={passedOnFile} onStepChange={handleExtraTabStep} onMarked={dropPassedOnFile} />
      )}

      {activeSubTab === 'clean' && (
        <CleanTab initialFile={passedOnFile} onStepChange={handleExtraTabStep} />
      )}

      {activeSubTab === 'sign-stamp' && (
      <>
      {/* Step 1: Drop or Choose PDF */}
      {!sourceFile ? (
        <div className="mx-auto max-w-4xl space-y-4">
          <DropZone
            accept=".pdf,application/pdf"
            multiple={false}
            title={t('Drop your PDF file to sign or stamp')}
            subtitle={t('Draw, type, or upload a PNG signature and place stamps directly onto any page')}
            sampleLabel={t('Try with Sample PDF')}
            onUseSample={async () => handleFileSelected([await createSamplePdf('Service Agreement', 3)])}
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
      ) : protectedResult ? (
        /* Step 3: Result Preview (with 25 MB / 50 pages lag guard) & Download */
        <div
          data-testid="protect-result-card"
          className="mx-auto max-w-4xl rounded-xl border border-emerald-200 bg-white p-6 dark:border-emerald-900/70 dark:bg-[#131A26]"
        >
          <div className="flex flex-col gap-4 lg:flex-row lg:flex-wrap lg:items-center lg:justify-between">
            <div className="flex min-w-0 flex-1 items-start gap-3 lg:basis-80">
              <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-emerald-50 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400">
                <CheckCircle2 className="h-6 w-6" aria-hidden="true" />
              </div>
              <div className="min-w-0">
                <h2 className="text-base font-bold text-slate-900 dark:text-white">
                  {t('Protected PDF Ready')}
                </h2>
                <div className="mt-0.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-sm text-slate-600 dark:text-slate-300">
                  <div className="min-w-0 max-w-full font-mono font-medium sm:max-w-sm">
                    <FileName
                      name={protectedResult.fileName}
                      onRename={(typed) => rename(protectedResult.fileName, typed)}
                    />
                  </div>
                  <span className="text-slate-400" aria-hidden="true">
                    ·
                  </span>
                  <span className="font-mono tabular-nums whitespace-nowrap">
                    {formatFileSize(protectedResult.blob.size)}
                  </span>
                  <span className="text-slate-400" aria-hidden="true">
                    ·
                  </span>
                  <span className="tabular-nums whitespace-nowrap">
                    {t(protectedResult.pageCount === 1 ? '{n} page' : '{n} pages', { n: protectedResult.pageCount })}
                  </span>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                onClick={() => triggerCleanDownload(protectedResult.blob, protectedResult.fileName)}
                className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700 transition-colors whitespace-nowrap shrink-0 shadow-xs"
              >
                <Download className="h-4 w-4" aria-hidden="true" />
                {t('Download Protected PDF')}
              </button>

              <PrintButton result={protectedResult} />

              <button
                type="button"
                onClick={() => {
                  setProtectedResult(null);
                  setManualPreviewUnlocked(false);
                }}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
              >
                {t('Adjust Stamps')}
              </button>

              <button
                type="button"
                onClick={handleResetAll}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
              >
                <RotateCcw className="h-4 w-4" aria-hidden="true" />
                {t('Clear / Protect Another File')}
              </button>
            </div>
          </div>

          {protectedResult.note && (
            <p className="mt-3 text-xs text-amber-700 dark:text-amber-300">{protectedResult.note}</p>
          )}

          <ContinueWith result={protectedResult} />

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
      ) : (
        /* Step 2: Interactive Stamp Creator & PDF Page Canvas */
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-[350px_1fr]">
          {/* Left Panel: Create Signature / Date / Text Stamp */}
          <div className="space-y-4">
            <div inert={processing} className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
              <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                {t('Create Signature or Stamp')}
              </h2>

              {savedSignature && savedSignatureUrl && (
                <div
                  data-testid="saved-signature"
                  className="mt-3 space-y-2 rounded-lg border border-slate-200 bg-slate-50 p-2.5 dark:border-slate-700 dark:bg-slate-900"
                >
                  <div className="flex items-center justify-between gap-2 text-xs font-semibold text-slate-600 dark:text-slate-300">
                    {t('Your signature, saved on this device')}
                    <button type="button" onClick={handleForgetSignature} className={FORGET_BUTTON}>
                      {t('Forget')}
                    </button>
                  </div>
                  <div className="rounded-md bg-white p-2">
                    <img
                      src={savedSignatureUrl}
                      alt={t('Your signature, saved on this device')}
                      className="mx-auto max-h-16 max-w-full object-contain"
                    />
                  </div>
                  <button
                    type="button"
                    onClick={() => placeImageStampOnPage(savedSignature.pngBytes, savedSignature.aspectRatio, t('Signature'))}
                    className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg bg-rose-600 px-3 py-2 text-xs font-semibold text-white hover:bg-rose-700 transition-colors"
                  >
                    <PenLine className="h-3.5 w-3.5" aria-hidden="true" />
                    {t('Place Signature on Page {page}', { page: currentPage })}
                  </button>
                </div>
              )}

              {/* Creator Type Tabs */}
              <div
                role="tablist"
                aria-label={t('Signature and stamp types')}
                className="mt-3 grid grid-cols-4 gap-1 rounded-lg bg-slate-100 p-1 dark:bg-slate-900"
              >
                <button
                  type="button"
                  role="tab"
                  aria-selected={creatorTab === 'draw'}
                  onClick={() => setCreatorTab('draw')}
                  className={`flex flex-col items-center gap-1 rounded-md px-1.5 py-2 text-[11px] font-semibold transition-colors ${
                    creatorTab === 'draw'
                      ? 'bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white'
                  }`}
                >
                  <PenLine className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Draw')}
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={creatorTab === 'type'}
                  onClick={() => setCreatorTab('type')}
                  className={`flex flex-col items-center gap-1 rounded-md px-1.5 py-2 text-[11px] font-semibold transition-colors ${
                    creatorTab === 'type'
                      ? 'bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white'
                  }`}
                >
                  <Type className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Type')}
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={creatorTab === 'upload'}
                  onClick={() => setCreatorTab('upload')}
                  className={`flex flex-col items-center gap-1 rounded-md px-1.5 py-2 text-[11px] font-semibold transition-colors ${
                    creatorTab === 'upload'
                      ? 'bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white'
                  }`}
                >
                  <ImagePlus className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Upload PNG')}
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={creatorTab === 'text'}
                  onClick={() => setCreatorTab('text')}
                  className={`flex flex-col items-center gap-1 rounded-md px-1.5 py-2 text-[11px] font-semibold transition-colors ${
                    creatorTab === 'text'
                      ? 'bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white'
                  }`}
                >
                  <Calendar className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Date / Text')}
                </button>
              </div>

              {/* Ink Color Selector (Draw, Type, Date/Text) */}
              {creatorTab !== 'upload' && (
                <div className="mt-3 flex items-center justify-between gap-2">
                  <span className="text-xs font-medium text-slate-500 dark:text-slate-400">
                    {t('Ink Color')}
                  </span>
                  <div className="flex items-center gap-1.5">
                    {INK_COLORS.map((c) => {
                      const active = inkHex === c.hex;
                      return (
                        <button
                          key={c.id}
                          type="button"
                          aria-label={t('{color} ink', { color: c.label })}
                          aria-pressed={active}
                          onClick={() => setInkHex(c.hex)}
                          className={`inline-flex items-center gap-1.5 rounded-md border px-2 py-1 text-xs font-medium transition-colors ${
                            active
                              ? 'border-rose-600 bg-rose-50 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                              : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                          }`}
                        >
                          <span
                            className="h-2.5 w-2.5 rounded-full"
                            style={{ backgroundColor: c.hex }}
                            aria-hidden="true"
                          />
                          {c.label}
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}

              {/* Tab 1: Draw Signature Pad */}
              {creatorTab === 'draw' && (
                <div className="mt-3 space-y-2.5">
                  <div className="rounded-lg border border-slate-300 bg-white p-1 dark:border-slate-700">
                    <canvas
                      ref={padCanvasRef}
                      data-testid="signature-draw-pad"
                      width={560}
                      height={200}
                      onPointerDown={handlePadPointerDown}
                      onPointerMove={handlePadPointerMove}
                      onPointerUp={handlePadPointerUp}
                      onPointerCancel={handlePadPointerUp}
                      className="h-32 w-full touch-none rounded cursor-crosshair bg-white"
                    />
                  </div>
                  <div className="flex items-center justify-between gap-2">
                    <button
                      type="button"
                      onClick={handleClearPad}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                    >
                      <Eraser className="h-3.5 w-3.5" aria-hidden="true" />
                      {t('Clear')}
                    </button>
                    <button
                      type="button"
                      onClick={() => void handlePlaceDrawnSignature()}
                      className="inline-flex flex-1 items-center justify-center gap-1.5 rounded-lg bg-rose-600 px-3 py-2 text-xs font-semibold text-white hover:bg-rose-700 transition-colors"
                    >
                      <PenLine className="h-3.5 w-3.5" aria-hidden="true" />
                      {t('Place Signature on Page {page}', { page: currentPage })}
                    </button>
                  </div>
                  {!hasDrawnInk && (
                    <p className="text-[11px] text-slate-400 dark:text-slate-500">
                      {t('Sign inside the white box above using your mouse, trackpad, or finger.')}
                    </p>
                  )}
                </div>
              )}

              {/* Tab 2: Type Signature */}
              {creatorTab === 'type' && (
                <div className="mt-3 space-y-3">
                  <div>
                    <label
                      htmlFor="typed-signature-input"
                      className="block text-xs font-semibold text-slate-600 dark:text-slate-300"
                    >
                      {t('Full Name or Initials')}
                    </label>
                    <input
                      id="typed-signature-input"
                      type="text"
                      value={typedName}
                      onChange={(e) => setTypedName(e.target.value)}
                      placeholder={t('e.g. Alex Morgan')}
                      className="mt-1.5 h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
                    />
                  </div>
                  <div className="flex h-20 items-center justify-center rounded-lg border border-slate-200 bg-white px-3 dark:border-slate-700">
                    <span
                      style={{
                        color: inkHex,
                        fontFamily:
                          '"Brush Script MT", "Segoe Script", "Snell Roundhand", Georgia, cursive',
                        fontStyle: 'italic',
                      }}
                      className="truncate text-3xl font-semibold select-none"
                    >
                      {typedName.trim() || t('Signature Preview')}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => void handlePlaceTypedSignature()}
                    className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg bg-rose-600 px-3 py-2.5 text-xs font-semibold text-white hover:bg-rose-700 transition-colors"
                  >
                    <Type className="h-3.5 w-3.5" aria-hidden="true" />
                    {t('Place Typed Signature on Page {page}', { page: currentPage })}
                  </button>
                </div>
              )}

              {/* Tab 3: Upload PNG Signature */}
              {creatorTab === 'upload' && (
                <div className="mt-3 space-y-3">
                  <label className="flex cursor-pointer flex-col items-center justify-center rounded-lg border-2 border-dashed border-slate-300 bg-slate-50 px-3 py-5 text-center hover:border-rose-400 dark:border-slate-700 dark:bg-slate-900">
                    <ImagePlus className="h-6 w-6 text-rose-600 dark:text-rose-400" aria-hidden="true" />
                    <span className="mt-1.5 text-xs font-semibold text-slate-700 dark:text-slate-200">
                      {uploadedSig ? t('Replace Signature PNG') : t('Choose Transparent PNG')}
                    </span>
                    <span className="mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
                      {remember ? t('Will be saved on this device') : t('Kept in RAM only — never saved to disk')}
                    </span>
                    <input
                      type="file"
                      accept="image/png,.png"
                      onChange={(e) => void handleUploadSignaturePng(e)}
                      className="sr-only"
                    />
                  </label>

                  {uploadedSig && (
                    <div className="space-y-2.5 rounded-lg border border-slate-200 bg-white p-2.5 dark:border-slate-700 dark:bg-slate-950">
                      <img
                        src={uploadedSig.previewUrl}
                        alt={uploadedSig.name}
                        className="mx-auto max-h-20 max-w-full object-contain"
                      />
                      <button
                        type="button"
                        onClick={handlePlaceUploadedPng}
                        className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg bg-rose-600 px-3 py-2 text-xs font-semibold text-white hover:bg-rose-700 transition-colors"
                      >
                        {t('Place PNG on Page {page}', { page: currentPage })}
                      </button>
                    </div>
                  )}
                </div>
              )}

              {creatorTab !== 'text' && !savedSignature && (
                <label className="mt-3 flex cursor-pointer items-start gap-2 border-t border-slate-100 pt-3 text-xs dark:border-slate-800">
                  <input
                    type="checkbox"
                    checked={remember}
                    onChange={(e) => {
                      setRemember(e.target.checked);
                      // Ticked after placing one: that is the signature they mean.
                      const placed = stamps.findLast(({ kind }) => kind === 'signature');
                      if (e.target.checked && placed?.pngBytes) {
                        rememberSignature({ pngBytes: placed.pngBytes, aspectRatio: placed.aspectRatio });
                      }
                    }}
                    className="mt-0.5 h-4 w-4 shrink-0 accent-rose-600"
                  />
                  <span>
                    <span className="font-semibold text-slate-700 dark:text-slate-200">
                      {t('Remember my signature on this device')}
                    </span>
                    <span className="mt-0.5 block text-slate-500 dark:text-slate-400">
                      {t('It is never sent anywhere. Leave this off on a shared computer: anyone who opens the app here could use it.')}
                    </span>
                  </span>
                </label>
              )}

              {/* Tab 4: Date / Custom Text Stamp */}
              {creatorTab === 'text' && (
                <div className="mt-3 space-y-3">
                  <button
                    type="button"
                    onClick={() => placeTextOrDateStamp('date', todayFormatted)}
                    className="inline-flex w-full items-center justify-center gap-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2.5 text-xs font-semibold text-rose-700 hover:bg-rose-100 dark:border-rose-900 dark:bg-rose-950/40 dark:text-rose-300 dark:hover:bg-rose-950/70 transition-colors"
                  >
                    <Calendar className="h-3.5 w-3.5" aria-hidden="true" />
                    {t("Add Today's Date ({date})", { date: todayFormatted })}
                  </button>

                  <div className="border-t border-slate-100 pt-3 dark:border-slate-800">
                    <label
                      htmlFor="custom-text-stamp-input"
                      className="block text-xs font-semibold text-slate-600 dark:text-slate-300"
                    >
                      {t('Custom Text Stamp')}
                    </label>
                    <input
                      id="custom-text-stamp-input"
                      type="text"
                      value={customStampText}
                      onChange={(e) => setCustomStampText(e.target.value)}
                      placeholder={t('e.g. Alex Morgan or APPROVED')}
                      className="mt-1.5 h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
                    />
                    <button
                      type="button"
                      onClick={() => placeTextOrDateStamp('text', customStampText)}
                      className="mt-2.5 inline-flex w-full items-center justify-center gap-1.5 rounded-lg bg-rose-600 px-3 py-2 text-xs font-semibold text-white hover:bg-rose-700 transition-colors"
                    >
                      {t('Place Text Stamp on Page {page}', { page: currentPage })}
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Active Stamps List & Apply CTA */}
            <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
              <div inert={processing}>
              <div className="flex min-h-8 flex-wrap items-center justify-between gap-2">
                <span className="text-xs font-bold text-slate-800 dark:text-slate-200">
                  {t('Placed Stamps ({n})', { n: stamps.length })}
                </span>
                <div className="flex items-center gap-3">
                {(canUndo || stamps.length > 0) && (
                  <UndoButton onUndo={handleUndo} disabled={!canUndo || processing} />
                )}
                {stamps.length > 0 && (
                  <button
                    type="button"
                    onClick={handleClearAllStamps}
                    className="text-xs font-medium text-slate-500 hover:text-rose-600 dark:text-slate-400 dark:hover:text-rose-400"
                  >
                    {t('Remove All')}
                  </button>
                )}
                </div>
              </div>

              {stamps.length === 0 ? (
                <p className="mt-2 text-xs text-slate-500 dark:text-slate-400">
                  {t('No stamps placed yet. Create a signature, date, or text stamp above, then drag and resize it directly on the page.')}
                </p>
              ) : (
                <ul className="mt-2.5 max-h-60 space-y-1.5 overflow-y-auto">
                  {[...stampGroups].map(([key, copies]) => {
                    const onThisPage = copies.find((copy) => copy.pageNumber === currentPage);
                    const s = onThisPage ?? copies[0];
                    return (
                      <li
                        key={key}
                        className={`rounded-lg border px-2.5 py-1.5 text-xs ${
                          onThisPage
                            ? 'border-rose-200 bg-rose-50/50 dark:border-rose-900/60 dark:bg-rose-950/20'
                            : 'border-slate-200 bg-slate-50 dark:border-slate-800 dark:bg-slate-900'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-2">
                          <button
                            type="button"
                            onClick={() => {
                              setCurrentPage(s.pageNumber);
                              setSelectedStampId(s.id);
                            }}
                            className="min-w-0 flex-1 truncate text-left font-medium text-slate-700 dark:text-slate-200"
                          >
                            <span className="font-mono text-[11px] text-slate-400">
                              {copies.length === 1
                                ? t('P{page}', { page: s.pageNumber })
                                : copies.length === totalPages
                                  ? t('All pages')
                                  : t('{n} pages', { n: copies.length })}
                            </span>{' '}
                            {s.label}
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDeleteStamps(copies)}
                            disabled={processing}
                            aria-label={
                              copies.length === 1
                                ? t('Remove {name} on page {page}', { name: s.label, page: s.pageNumber })
                                : t('Remove {name} from all pages', { name: s.label })
                            }
                            className="rounded p-1 text-slate-400 hover:bg-rose-100 hover:text-rose-600 dark:hover:bg-rose-950/60 dark:hover:text-rose-400"
                          >
                            <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        </div>
                        {totalPages > 1 && (
                          <button
                            type="button"
                            onClick={() => void handlePutOnAllPages(s)}
                            disabled={processing || copyingStamp}
                            className="mt-1 mb-0.5 inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2 py-1 font-semibold text-rose-700 hover:border-rose-300 hover:bg-rose-50 disabled:opacity-50 dark:border-slate-700 dark:bg-slate-800 dark:text-rose-300 dark:hover:border-rose-800 dark:hover:bg-rose-950/40"
                          >
                            <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                            {t('Put on all pages')}
                          </button>
                        )}
                        {copies.length > 1 && (
                          <p className="mt-1 text-[11px] leading-snug text-slate-500 dark:text-slate-400">
                            {t('If you move it on one page, press the button again to use that spot on every page.')}
                          </p>
                        )}
                      </li>
                    );
                  })}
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
                onClick={() => void handleApplyAndProtect()}
                disabled={processing || stamps.length === 0}
                className="mt-4 inline-flex w-full items-center justify-center gap-2 rounded-lg bg-rose-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
              >
                <ShieldCheck className="h-4 w-4" aria-hidden="true" />
                {t('Apply & Protect PDF')}
              </button>
            </div>
          </div>

          {/* Right Panel: Single-Page Canvas & Interactive Draggable/Resizable Stamps */}
          <div inert={processing} className="rounded-xl border border-slate-200 bg-white p-4 sm:p-5 dark:border-slate-800 dark:bg-[#131A26]">
            {/* File & Pagination Controls */}
            <div className="mb-4 flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3 dark:border-slate-800">
              <div className="min-w-0">
                <div className="text-sm font-bold text-slate-900 dark:text-white">
                  <FileName name={shownName} onRename={(typed) => rename(shownName, typed)} disabled={processing} />
                </div>
                <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                  {formatFileSize(sourceFile.size)} · {t(currentPageStamps.length === 1 ? '{n} stamp on this page' : '{n} stamps on this page', {
                      n: currentPageStamps.length,
                    })}
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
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
                  {t('Page {page} of {total}', { page: currentPage, total: Math.max(1, totalPages) })}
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

            {/* Canvas + Interactive Stamp Overlay */}
            <div className="relative flex min-h-[380px] items-center justify-center overflow-hidden rounded-lg bg-slate-100 p-3 dark:bg-slate-950">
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
                onClick={() => setSelectedStampId(null)}
                className="relative inline-block max-w-full select-none shadow-sm"
              >
                <canvas
                  ref={editorCanvasRef}
                  data-testid="protect-editor-canvas"
                  className="block max-h-[640px] max-w-full rounded border border-slate-300 bg-white dark:border-slate-700"
                />

                {/* Stamp Overlay Layer */}
                <div className="absolute inset-0">
                  {currentPageStamps.map((stamp) => {
                    const selected = selectedStampId === stamp.id;
                    const boxW = stamp.wPct * overlaySize.width;
                    const boxH = stamp.hPct * overlaySize.height;
                    const previewFontSize = Math.max(
                      8,
                      Math.min(
                        boxH * 0.56,
                        (boxW * 0.9) / Math.max(1, (stamp.text?.length ?? 1) * 0.58)
                      )
                    );

                    return (
                      <div
                        key={stamp.id}
                        data-testid={`placed-stamp-${stamp.kind}`}
                        tabIndex={0}
                        onKeyDown={(e) => {
                          if (e.key === 'Delete' || e.key === 'Backspace') {
                            e.preventDefault();
                            handleDeleteStamps([stamp]);
                          }
                        }}
                        onPointerDown={(e) => handleStampPointerDown(e, stamp, 'drag')}
                        onPointerMove={handleStampPointerMove}
                        onPointerUp={handleStampPointerUp}
                        onPointerCancel={handleStampPointerUp}
                        onClick={(e) => e.stopPropagation()}
                        style={{
                          left: `${stamp.xPct * 100}%`,
                          top: `${stamp.yPct * 100}%`,
                          width: `${stamp.wPct * 100}%`,
                          height: `${stamp.hPct * 100}%`,
                        }}
                        className={`group absolute touch-none cursor-move rounded border transition-shadow ${
                          selected
                            ? 'border-rose-600 bg-rose-500/5 ring-2 ring-rose-500/40'
                            : 'border-dashed border-rose-500/70 bg-rose-500/[0.03] hover:border-rose-600'
                        }`}
                      >
                        {stamp.kind === 'signature' && stamp.previewUrl ? (
                          <img
                            src={stamp.previewUrl}
                            alt={stamp.label}
                            draggable={false}
                            className="pointer-events-none h-full w-full select-none object-contain"
                          />
                        ) : (
                          <div
                            style={{
                              color: stamp.colorHex,
                              fontSize: `${previewFontSize}px`,
                            }}
                            className="pointer-events-none flex h-full w-full items-center justify-center overflow-hidden px-1 font-sans font-bold leading-none whitespace-nowrap select-none"
                          >
                            {stamp.text}
                          </div>
                        )}

                        {/* Delete Button */}
                        <button
                          type="button"
                          aria-label={t('Delete {name}', { name: stamp.label })}
                          onPointerDown={(e) => e.stopPropagation()}
                          onClick={(e) => {
                            e.stopPropagation();
                            handleDeleteStamps([stamp]);
                          }}
                          className="absolute -right-2.5 -top-2.5 flex h-5 w-5 items-center justify-center rounded-full bg-rose-600 text-white shadow-xs hover:bg-rose-700"
                        >
                          <X className="h-3 w-3" aria-hidden="true" />
                        </button>

                        {/* Resize Handle */}
                        <button
                          type="button"
                          aria-label={t('Resize {name}', { name: stamp.label })}
                          onPointerDown={(e) => handleStampPointerDown(e, stamp, 'resize')}
                          onPointerMove={handleStampPointerMove}
                          onPointerUp={handleStampPointerUp}
                          onPointerCancel={handleStampPointerUp}
                          className="absolute -bottom-1.5 -right-1.5 h-3.5 w-3.5 cursor-nwse-resize rounded-sm border border-white bg-rose-600 shadow-xs"
                        />
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
      </>
      )}
    </section>
  );
};
