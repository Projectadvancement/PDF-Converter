import { StandardFonts, degrees, rgb } from 'pdf-lib';
import {
  needsUnicodePdfFont,
  parseHexRgbColor,
  sanitizeUnicodePdfText,
  sanitizeWinAnsiText,
} from './formatters';
import { AppError } from './errorText';
import { brokenSignatureNote, isSigned, loadPdfForEditing, savePdf } from './loadPdf';
import { t } from './i18n';

export const PROTECT_PREVIEW_MAX_BYTES = 25 * 1024 * 1024;
export const PROTECT_PREVIEW_MAX_PAGES = 50;

export interface PdfVisibleBox {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface VisualStampRect {
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
}

export interface PageSize {
  width: number;
  height: number;
}

export interface PlacedStamp {
  id: string;
  pageNumber: number;
  kind: 'signature' | 'date' | 'text';
  label: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  pngBytes?: Uint8Array;
  previewUrl?: string;
  text?: string;
  colorHex: string;
  aspectRatio: number;
  /** The same for all copies that "Put on all pages" made of one stamp. */
  groupId?: string;
}

export interface MappedPdfPlacement {
  x: number;
  y: number;
  width: number;
  height: number;
  rotateDegrees: 0 | 90 | 180 | 270;
}

export interface MappedPdfTextPlacement {
  x: number;
  y: number;
  fontSize: number;
  rotateDegrees: 0 | 90 | 180 | 270;
}

export function normalizePageRotation(angle: number): 0 | 90 | 180 | 270 {
  const normalized = ((Math.round(angle) % 360) + 360) % 360;
  if (normalized === 90 || normalized === 180 || normalized === 270) {
    return normalized;
  }
  return 0;
}

export function resolveVisiblePageBox(
  mediaBox: PdfVisibleBox,
  cropBox?: PdfVisibleBox | null
): PdfVisibleBox {
  if (!cropBox || cropBox.width <= 0 || cropBox.height <= 0) {
    return { ...mediaBox };
  }
  const left = Math.max(mediaBox.x, cropBox.x);
  const bottom = Math.max(mediaBox.y, cropBox.y);
  const right = Math.min(mediaBox.x + mediaBox.width, cropBox.x + cropBox.width);
  const top = Math.min(mediaBox.y + mediaBox.height, cropBox.y + cropBox.height);
  if (right > left && top > bottom) {
    return {
      x: left,
      y: bottom,
      width: right - left,
      height: top - bottom,
    };
  }
  return { ...cropBox };
}

export function getUprightPageDimensions(
  box: PdfVisibleBox,
  rotation: number
): { width: number; height: number } {
  const rot = normalizePageRotation(rotation);
  if (rot === 90 || rot === 270) {
    return { width: box.height, height: box.width };
  }
  return { width: box.width, height: box.height };
}

/**
 * Converts a point in upright preview display coordinates (dx from left, dy down from top)
 * into unrotated PDF user-space coordinates while honoring CropBox/MediaBox offsets and
 * clockwise page /Rotate (0, 90, 180, 270).
 */
export function mapVisualPointToPdf(
  dx: number,
  dy: number,
  box: PdfVisibleBox,
  rotation: number
): { x: number; y: number } {
  const rot = normalizePageRotation(rotation);
  if (rot === 90) {
    return {
      x: box.x + dy,
      y: box.y + dx,
    };
  }
  if (rot === 180) {
    return {
      x: box.x + box.width - dx,
      y: box.y + dy,
    };
  }
  if (rot === 270) {
    return {
      x: box.x + box.width - dy,
      y: box.y + box.height - dx,
    };
  }
  return {
    x: box.x + dx,
    y: box.y + box.height - dy,
  };
}

/**
 * Maps an upright percentage rectangle (origin top-left) onto PDF-lib drawImage coordinates
 * (anchor = visual bottom-left corner in PDF user-space + counter-clockwise draw rotation).
 */
export function mapVisualRectToPdfImage(
  rect: VisualStampRect,
  box: PdfVisibleBox,
  rotation: number
): MappedPdfPlacement {
  const rot = normalizePageRotation(rotation);
  const { width: dispW, height: dispH } = getUprightPageDimensions(box, rot);

  const clamped = clampStampRect(rect);
  const dx = clamped.xPct * dispW;
  const dy = clamped.yPct * dispH;
  const dw = clamped.wPct * dispW;
  const dh = clamped.hPct * dispH;

  // Visual bottom-left corner is (dx, dy + dh) in upright display coordinates
  const anchor = mapVisualPointToPdf(dx, dy + dh, box, rot);
  return {
    x: anchor.x,
    y: anchor.y,
    width: dw,
    height: dh,
    rotateDegrees: rot,
  };
}

/**
 * Maps an upright percentage rectangle onto PDF-lib drawText baseline coordinates
 * centered cleanly inside the placed stamp rectangle across 0/90/180/270 rotations.
 */
export function mapVisualRectToPdfText(
  rect: VisualStampRect,
  box: PdfVisibleBox,
  rotation: number,
  measureWidth: (size: number) => number
): MappedPdfTextPlacement {
  const rot = normalizePageRotation(rotation);
  const { width: dispW, height: dispH } = getUprightPageDimensions(box, rot);

  const clamped = clampStampRect(rect);
  const dx = clamped.xPct * dispW;
  const dy = clamped.yPct * dispH;
  const dw = clamped.wPct * dispW;
  const dh = clamped.hPct * dispH;

  let fontSize = Math.max(6, Math.min(72, dh * 0.56));
  const rawWidth = Math.max(1, measureWidth(fontSize));
  const maxTextWidth = Math.max(8, dw * 0.92);
  if (rawWidth > maxTextWidth) {
    fontSize = Math.max(6, fontSize * (maxTextWidth / rawWidth));
  }
  const actualWidth = measureWidth(fontSize);

  const visualStartX = dx + Math.max(0, (dw - actualWidth) / 2);
  const visualBaselineY = dy + (dh + fontSize * 0.72) / 2;
  const anchor = mapVisualPointToPdf(visualStartX, visualBaselineY, box, rot);

  return {
    x: anchor.x,
    y: anchor.y,
    fontSize,
    rotateDegrees: rot,
  };
}

export function clampStampRect(rect: VisualStampRect): VisualStampRect {
  const wPct = Math.min(0.95, Math.max(0.05, rect.wPct));
  const hPct = Math.min(0.95, Math.max(0.03, rect.hPct));
  const xPct = Math.min(1 - wPct, Math.max(0, rect.xPct));
  const yPct = Math.min(1 - hPct, Math.max(0, rect.yPct));
  return { xPct, yPct, wPct, hPct };
}

/**
 * The same stamp on a page of another size: as big on paper as before, and as close to the same edges.
 * It only shrinks where the page is too small for it.
 */
export function fitStampToPage(rect: VisualStampRect, from: PageSize, to: PageSize): VisualStampRect {
  const width = rect.wPct * from.width;
  const height = rect.hPct * from.height;
  const shrink = Math.min(1, (0.95 * to.width) / width, (0.95 * to.height) / height);
  const wPct = (width * shrink) / to.width;
  const hPct = (height * shrink) / to.height;
  const place = (start: number, size: number, newSize: number) => (size < 1 ? (start / (1 - size)) * (1 - newSize) : 0);
  return { xPct: place(rect.xPct, rect.wPct, wPct), yPct: place(rect.yPct, rect.hPct, hPct), wPct, hPct };
}

/** Copies one stamp to the same spot on every page. Copies made from it earlier are replaced. */
export function putStampOnAllPages(stamps: PlacedStamp[], stampId: string, pageSizes: PageSize[]): PlacedStamp[] {
  const source = stamps.find(({ id }) => id === stampId);
  const from = source && pageSizes[source.pageNumber - 1];
  if (!source || !from) return stamps;
  const groupId = source.groupId ?? source.id;
  const copies = pageSizes.flatMap((to, i) =>
    i + 1 === source.pageNumber
      ? []
      : { ...source, ...fitStampToPage(source, from, to), id: `${groupId}-page-${i + 1}`, pageNumber: i + 1, groupId }
  );
  return stamps.flatMap((stamp) =>
    stamp === source ? [{ ...source, groupId }, ...copies] : stamp.groupId === groupId ? [] : stamp
  );
}

export function resizeStampRect(
  startRect: VisualStampRect,
  deltaXPct: number,
  pageAspectRatio: number, // dispW / dispH
  stampAspectRatio: number | null // null = free height/width ratio, or locked ratio
): VisualStampRect {
  const minW = 0.06;
  const maxW = Math.max(minW, 1 - startRect.xPct);
  let nextW = Math.min(maxW, Math.max(minW, startRect.wPct + deltaXPct));

  let nextH: number;
  if (stampAspectRatio && stampAspectRatio > 0 && pageAspectRatio > 0) {
    // In upright page space: (nextW * dispW) / (nextH * dispH) = stampAspectRatio
    // => nextH = nextW * (dispW / dispH) / stampAspectRatio
    nextH = (nextW * pageAspectRatio) / stampAspectRatio;
    const maxH = Math.max(0.03, 1 - startRect.yPct);
    if (nextH > maxH) {
      nextH = maxH;
      nextW = Math.min(maxW, Math.max(minW, (nextH * stampAspectRatio) / pageAspectRatio));
    }
  } else {
    const scale = nextW / Math.max(0.01, startRect.wPct);
    const maxH = Math.max(0.03, 1 - startRect.yPct);
    nextH = Math.min(maxH, Math.max(0.03, startRect.hPct * scale));
  }

  return clampStampRect({
    xPct: startRect.xPct,
    yPct: startRect.yPct,
    wPct: nextW,
    hPct: nextH,
  });
}

export function shouldAutoRenderProtectPreview(
  outputBytes: number,
  pageCount: number
): boolean {
  return outputBytes <= PROTECT_PREVIEW_MAX_BYTES && pageCount <= PROTECT_PREVIEW_MAX_PAGES;
}

export function formatTodayStampText(date: Date = new Date()): string {
  return date.toLocaleDateString('en-US', {
    year: 'numeric',
    month: 'short',
    day: 'numeric',
  });
}

export function trimCanvasToTransparentPng(
  sourceCanvas: HTMLCanvasElement,
  paddingPx = 8
): Promise<{ pngBytes: Uint8Array; aspectRatio: number } | null> {
  return new Promise((resolve, reject) => {
    const width = sourceCanvas.width;
    const height = sourceCanvas.height;
    if (width <= 0 || height <= 0) {
      resolve(null);
      return;
    }
    const ctx = sourceCanvas.getContext('2d');
    if (!ctx) {
      resolve(null);
      return;
    }
    const { data } = ctx.getImageData(0, 0, width, height);
    let minX = width;
    let minY = height;
    let maxX = -1;
    let maxY = -1;

    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        const alpha = data[(y * width + x) * 4 + 3];
        if (alpha > 8) {
          if (x < minX) minX = x;
          if (x > maxX) maxX = x;
          if (y < minY) minY = y;
          if (y > maxY) maxY = y;
        }
      }
    }

    if (maxX < minX || maxY < minY) {
      resolve(null);
      return;
    }

    const cropX = Math.max(0, minX - paddingPx);
    const cropY = Math.max(0, minY - paddingPx);
    const cropW = Math.min(width - cropX, maxX - minX + 1 + paddingPx * 2);
    const cropH = Math.min(height - cropY, maxY - minY + 1 + paddingPx * 2);

    const outCanvas = document.createElement('canvas');
    outCanvas.width = Math.max(1, cropW);
    outCanvas.height = Math.max(1, cropH);
    const outCtx = outCanvas.getContext('2d');
    if (!outCtx) {
      outCanvas.width = 0;
      outCanvas.height = 0;
      resolve(null);
      return;
    }
    outCtx.drawImage(sourceCanvas, cropX, cropY, cropW, cropH, 0, 0, cropW, cropH);
    outCanvas.toBlob(
      async (blob) => {
        outCanvas.width = 0;
        outCanvas.height = 0;
        if (!blob) {
          reject(new AppError(t('Failed to export signature PNG.')));
          return;
        }
        const buf = await blob.arrayBuffer();
        resolve({
          pngBytes: new Uint8Array(buf),
          aspectRatio: cropW / Math.max(1, cropH),
        });
      },
      'image/png'
    );
  });
}

export async function renderTypedSignatureToPng(
  name: string,
  colorHex: string
): Promise<{ pngBytes: Uint8Array; aspectRatio: number } | null> {
  const cleaned = name.trim();
  if (!cleaned) return null;

  const canvas = document.createElement('canvas');
  canvas.width = 920;
  canvas.height = 240;
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    canvas.width = 0;
    canvas.height = 0;
    return null;
  }

  try {
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    let fontSize = 96;
    const fontFamily = '"Brush Script MT", "Segoe Script", "Snell Roundhand", Georgia, cursive';
    ctx.font = `italic 600 ${fontSize}px ${fontFamily}`;
    const measured = ctx.measureText(cleaned).width;
    if (measured > canvas.width - 80) {
      fontSize = Math.max(36, Math.floor(fontSize * ((canvas.width - 80) / measured)));
      ctx.font = `italic 600 ${fontSize}px ${fontFamily}`;
    }
    ctx.fillStyle = colorHex;
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'center';
    ctx.fillText(cleaned, canvas.width / 2, canvas.height / 2);

    return await trimCanvasToTransparentPng(canvas, 14);
  } finally {
    canvas.width = 0;
    canvas.height = 0;
  }
}

export async function normalizeUploadedPngToRam(
  file: File
): Promise<{ pngBytes: Uint8Array; aspectRatio: number }> {
  const canvas = document.createElement('canvas');
  let bitmap: ImageBitmap | null = null;
  try {
    bitmap = await createImageBitmap(file, { imageOrientation: 'from-image' });
    const w = Math.max(1, bitmap.width);
    const h = Math.max(1, bitmap.height);
    const scale = Math.min(1, 1400 / Math.max(w, h));
    canvas.width = Math.max(1, Math.round(w * scale));
    canvas.height = Math.max(1, Math.round(h * scale));
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new AppError(t('Canvas unavailable.'));
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    const trimmed = await trimCanvasToTransparentPng(canvas, 4);
    if (trimmed) {
      return trimmed;
    }
    const blob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob((b) => (b ? resolve(b) : reject(new AppError(t('Could not encode PNG.')))), 'image/png');
    });
    return {
      pngBytes: new Uint8Array(await blob.arrayBuffer()),
      aspectRatio: canvas.width / Math.max(1, canvas.height),
    };
  } finally {
    bitmap?.close();
    canvas.width = 0;
    canvas.height = 0;
  }
}

export async function applyProtectStampsToPdf(
  sourceFile: File,
  stamps: PlacedStamp[],
  onProgress?: (pct: number, msg: string) => void
): Promise<{ blob: Blob; fileName: string; pageCount: number; note?: string }> {
  if (stamps.length === 0) {
    throw new AppError(t('Place at least one signature, date, or text stamp before saving.'));
  }

  onProgress?.(12, t('Loading PDF document in memory...'));
  const pdfDoc = await loadPdfForEditing(sourceFile);
  const note = brokenSignatureNote(isSigned(pdfDoc) ? [sourceFile.name] : []);
  const pages = pdfDoc.getPages();
  const totalPages = pages.length;

  const unicode = stamps.some((stamp) => stamp.text && needsUnicodePdfFont(stamp.text));
  const cleanText = unicode ? sanitizeUnicodePdfText : sanitizeWinAnsiText;
  // Imported here because the font files need Vite, and most tests load this module without it.
  const textFont = unicode
    ? await (await import('./pdfFonts')).embedPdfFont(pdfDoc, 'bold', true)
    : await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const embeddedPngCache = new Map<Uint8Array, Awaited<ReturnType<typeof pdfDoc.embedPng>>>();

  for (let i = 0; i < stamps.length; i++) {
    const stamp = stamps[i];
    onProgress?.(
      Math.round(25 + (i / Math.max(1, stamps.length)) * 60),
      t('Applying stamp {n} of {total}...', { n: i + 1, total: stamps.length })
    );

    const pageIndex = stamp.pageNumber - 1;
    if (pageIndex < 0 || pageIndex >= totalPages) continue;

    const page = pages[pageIndex];
    const visibleBox = resolveVisiblePageBox(page.getMediaBox(), page.getCropBox());
    const rotation = normalizePageRotation(page.getRotation().angle);

    if (stamp.kind === 'signature' && stamp.pngBytes) {
      let embedded = embeddedPngCache.get(stamp.pngBytes);
      if (!embedded) {
        embedded = await pdfDoc.embedPng(stamp.pngBytes);
        embeddedPngCache.set(stamp.pngBytes, embedded);
      }
      const mapped = mapVisualRectToPdfImage(
        {
          xPct: stamp.xPct,
          yPct: stamp.yPct,
          wPct: stamp.wPct,
          hPct: stamp.hPct,
        },
        visibleBox,
        rotation
      );
      page.drawImage(embedded, {
        x: mapped.x,
        y: mapped.y,
        width: mapped.width,
        height: mapped.height,
        rotate: degrees(mapped.rotateDegrees),
      });
    } else if ((stamp.kind === 'date' || stamp.kind === 'text') && stamp.text) {
      const safeText = cleanText(stamp.text);
      if (!safeText.trim()) continue;
      const mappedText = mapVisualRectToPdfText(
        {
          xPct: stamp.xPct,
          yPct: stamp.yPct,
          wPct: stamp.wPct,
          hPct: stamp.hPct,
        },
        visibleBox,
        rotation,
        (size) => textFont.widthOfTextAtSize(safeText, size)
      );
      const parsedColor = parseHexRgbColor(stamp.colorHex) ?? { r: 0.06, g: 0.09, b: 0.16 };
      page.drawText(safeText, {
        x: mappedText.x,
        y: mappedText.y,
        size: mappedText.fontSize,
        font: textFont,
        color: rgb(parsedColor.r, parsedColor.g, parsedColor.b),
        rotate: degrees(mappedText.rotateDegrees),
      });
    }
  }

  onProgress?.(92, t('Building protected PDF...'));
  const blob = await savePdf(pdfDoc);
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, t('Done'));
  return {
    blob,
    note,
    fileName: `${baseName}-protected.pdf`,
    pageCount: totalPages,
  };
}
