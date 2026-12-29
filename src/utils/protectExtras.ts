import { type PDFPage, StandardFonts, degrees, rgb } from 'pdf-lib';
import { parseHexRgbColor, sanitizeWinAnsiText } from './formatters';
import { loadPdfForEditing } from './loadPdf';
import {
  getUprightPageDimensions,
  mapVisualPointToPdf,
  normalizePageRotation,
  type PdfVisibleBox,
  resolveVisiblePageBox,
  trimCanvasToTransparentPng,
} from './protectPdf';
import { t } from './i18n';

export type WatermarkStyle = 'diagonal' | 'tiled';

export interface WatermarkOptions {
  text: string;
  style: WatermarkStyle;
  opacityPct: number; // 10..60
  fontSize: number; // 16..120
  colorHex: string;
  skipCoverPage: boolean;
}

export const WATERMARK_COLOR_CHOICES: Array<{ id: string; label: string; hex: string }> = [
  { id: 'gray', label: t('Gray'), hex: '#64748B' },
  { id: 'red', label: t('Red'), hex: '#DC2626' },
  { id: 'blue', label: t('Blue'), hex: '#1D4ED8' },
  { id: 'black', label: t('Black'), hex: '#0F172A' },
];

export type PageNumberPosition =
  | 'top-left'
  | 'top-center'
  | 'top-right'
  | 'bottom-left'
  | 'bottom-center'
  | 'bottom-right';

export type PageNumberFormat = 'number' | 'fraction' | 'page-number' | 'page-of-total';

export interface PageNumberOptions {
  position: PageNumberPosition;
  format: PageNumberFormat;
  skipCoverPage: boolean;
  fontSize: number; // 8..24
  colorHex: string;
}

export const PAGE_NUMBER_COLOR_CHOICES: Array<{ id: string; label: string; hex: string }> = [
  { id: 'black', label: t('Black'), hex: '#0F172A' },
  { id: 'gray', label: t('Gray'), hex: '#64748B' },
];

export const PAGE_NUMBER_POSITIONS: Array<{ id: PageNumberPosition; label: string }> = [
  { id: 'top-left', label: t('Top Left') },
  { id: 'top-center', label: t('Top Center') },
  { id: 'top-right', label: t('Top Right') },
  { id: 'bottom-left', label: t('Bottom Left') },
  { id: 'bottom-center', label: t('Bottom Center') },
  { id: 'bottom-right', label: t('Bottom Right') },
];

export interface ProtectOutputResult {
  blob: Blob;
  fileName: string;
  pageCount: number;
  stampedPages: number;
}

export function clampWatermarkOpacity(opacityPct: number): number {
  const clampedPct = Math.min(60, Math.max(10, Number.isFinite(opacityPct) ? opacityPct : 25));
  return Math.round(clampedPct) / 100;
}

export function clampWatermarkFontSize(fontSize: number): number {
  return Math.min(120, Math.max(16, Math.round(Number.isFinite(fontSize) ? fontSize : 48)));
}

export function clampPageNumberFontSize(fontSize: number): number {
  return Math.min(24, Math.max(8, Math.round(Number.isFinite(fontSize) ? fontSize : 11)));
}

/**
 * Computes PDF drawText anchor (x, y) and rotation so text centered at upright visual
 * point (cx, cy) appears rotated counter-clockwise by `visualAngleDeg` relative to upright page,
 * honoring arbitrary /Rotate (0/90/180/270) and CropBox/MediaBox offsets.
 */
export function computeRotatedTextCenterPlacement(
  cx: number,
  cy: number,
  visualAngleDeg: number,
  box: PdfVisibleBox,
  pageRotation: number,
  requestedFontSize: number,
  measureWidth: (size: number) => number,
  maxSpanWidth?: number
): { x: number; y: number; fontSize: number; rotateDegrees: number } {
  const rot = normalizePageRotation(pageRotation);
  let fontSize = Math.max(8, requestedFontSize);

  if (maxSpanWidth && maxSpanWidth > 0) {
    const rawWidth = Math.max(1, measureWidth(fontSize));
    if (rawWidth > maxSpanWidth) {
      fontSize = Math.max(8, fontSize * (maxSpanWidth / rawWidth));
    }
  }

  const textWidth = Math.max(1, measureWidth(fontSize));
  const capHeight = fontSize * 0.72;
  const rad = (visualAngleDeg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);

  // Offset from baseline start to text bounding box center in upright X-right, Y-down space
  const dxOrigin = cx - ((textWidth / 2) * cos - (capHeight / 2) * sin);
  const dyOrigin = cy + ((textWidth / 2) * sin + (capHeight / 2) * cos);

  const anchor = mapVisualPointToPdf(dxOrigin, dyOrigin, box, rot);
  return {
    x: anchor.x,
    y: anchor.y,
    fontSize,
    rotateDegrees: (rot + visualAngleDeg + 360) % 360,
  };
}

export function computeTiledWatermarkCenters(
  dispW: number,
  dispH: number,
  textWidth: number,
  fontSize: number
): Array<{ cx: number; cy: number }> {
  const stepX = Math.max(textWidth + 56, dispW / 3, 120);
  const stepY = Math.max(fontSize * 3.1, dispH / 4, 110);
  const centers: Array<{ cx: number; cy: number }> = [];

  let rowIdx = 0;
  for (let cy = stepY * 0.45; cy <= dispH + stepY * 0.2; cy += stepY) {
    const rowShift = rowIdx % 2 === 1 ? stepX * 0.5 : 0;
    for (let cx = stepX * 0.4 - rowShift; cx <= dispW + stepX * 0.2; cx += stepX) {
      if (cx < -textWidth * 0.35 || cx > dispW + textWidth * 0.35) continue;
      if (cy < -fontSize || cy > dispH + fontSize) continue;
      centers.push({ cx, cy });
    }
    rowIdx++;
  }

  if (centers.length === 0) {
    centers.push({ cx: dispW / 2, cy: dispH / 2 });
  }
  return centers;
}

export function formatPageNumberLabel(
  pageNumber: number,
  totalPages: number,
  format: PageNumberFormat
): string {
  switch (format) {
    case 'number':
      return String(pageNumber);
    case 'fraction':
      return `${pageNumber} / ${totalPages}`;
    case 'page-number':
      return `Page ${pageNumber}`;
    case 'page-of-total':
      return `Page ${pageNumber} of ${totalPages}`;
  }
}

export function computePageNumberPlacement(
  position: PageNumberPosition,
  box: PdfVisibleBox,
  pageRotation: number,
  fontSize: number,
  textWidth: number
): { x: number; y: number; fontSize: number; rotateDegrees: 0 | 90 | 180 | 270 } {
  const rot = normalizePageRotation(pageRotation);
  const { width: dispW, height: dispH } = getUprightPageDimensions(box, rot);

  const marginX = Math.max(22, Math.min(40, dispW * 0.05));
  const marginY = Math.max(18, Math.min(34, dispH * 0.04));

  let dx = marginX;
  if (position.endsWith('center')) {
    dx = Math.max(marginX, (dispW - textWidth) / 2);
  } else if (position.endsWith('right')) {
    dx = Math.max(marginX, dispW - marginX - textWidth);
  }

  const dy = position.startsWith('top')
    ? marginY + fontSize * 0.72
    : Math.max(marginY + fontSize, dispH - marginY);

  const anchor = mapVisualPointToPdf(dx, dy, box, rot);
  return {
    x: anchor.x,
    y: anchor.y,
    fontSize,
    rotateDegrees: rot,
  };
}

async function renderWatermarkTextPng(text: string, colorHex: string) {
  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error(t('Canvas 2D context unavailable.'));
  try {
    const fontCss = 'bold 160px Arial, "Helvetica Neue", sans-serif';
    ctx.font = fontCss;
    canvas.width = Math.ceil(ctx.measureText(text).width) + 40;
    canvas.height = 260;
    ctx.font = fontCss; // resizing a canvas resets its font
    ctx.fillStyle = colorHex;
    ctx.textBaseline = 'middle';
    ctx.fillText(text, 20, canvas.height / 2);
    const png = await trimCanvasToTransparentPng(canvas, 2);
    if (!png) throw new Error(t('Could not draw the watermark text.'));
    return png;
  } finally {
    canvas.width = 0;
    canvas.height = 0;
  }
}

export async function applyWatermarkToPdf(
  sourceFile: File,
  options: WatermarkOptions,
  onProgress?: (pct: number, msg: string) => void
): Promise<ProtectOutputResult> {
  const safeText = sanitizeWinAnsiText(options.text).trim();
  if (!safeText) {
    throw new Error(t('Enter watermark text before applying.'));
  }

  onProgress?.(10, t('Loading PDF in memory...'));
  const srcBytes = await sourceFile.arrayBuffer();
  const pdfDoc = await loadPdfForEditing(srcBytes, sourceFile.name);
  const pages = pdfDoc.getPages();
  const totalPages = pages.length;

  const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const opacity = clampWatermarkOpacity(options.opacityPct);
  const requestedFontSize = clampWatermarkFontSize(options.fontSize);
  const parsedColor = parseHexRgbColor(options.colorHex) ?? { r: 0.39, g: 0.45, b: 0.55 };
  const color = rgb(parsedColor.r, parsedColor.g, parsedColor.b);

  // Helvetica only covers Latin-1, so letters such as Vietnamese "ả" or "ớ" become "?".
  // When the sanitizer had to add a "?", draw a picture of the real text instead.
  const countQuestionMarks = (s: string) => s.split('?').length - 1;
  const textPng =
    countQuestionMarks(safeText) > countQuestionMarks(options.text)
      ? await renderWatermarkTextPng(
          options.text.trim(),
          parseHexRgbColor(options.colorHex) ? options.colorHex : '#64738C'
        )
      : null;
  const textImage = textPng ? await pdfDoc.embedPng(textPng.pngBytes) : null;
  // The picture fills the same box drawText centers on: cap height (0.72 x font size) tall.
  const measureWidth = (size: number) =>
    textPng ? textPng.aspectRatio * size * 0.72 : font.widthOfTextAtSize(safeText, size);
  const drawWatermark = (
    page: PDFPage,
    placement: ReturnType<typeof computeRotatedTextCenterPlacement>
  ) => {
    const common = { x: placement.x, y: placement.y, opacity, rotate: degrees(placement.rotateDegrees) };
    if (textImage) {
      page.drawImage(textImage, {
        ...common,
        width: measureWidth(placement.fontSize),
        height: placement.fontSize * 0.72,
      });
    } else {
      page.drawText(safeText, { ...common, size: placement.fontSize, font, color });
    }
  };

  let stampedPages = 0;

  for (let i = 0; i < totalPages; i++) {
    onProgress?.(
      Math.round(20 + ((i + 1) / Math.max(1, totalPages)) * 68),
      t('Watermarking page {page} of {total}...', { page: i + 1, total: totalPages })
    );

    if (options.skipCoverPage && i === 0) {
      continue;
    }

    const page = pages[i];
    const visibleBox = resolveVisiblePageBox(page.getMediaBox(), page.getCropBox());
    const rotation = normalizePageRotation(page.getRotation().angle);
    const { width: dispW, height: dispH } = getUprightPageDimensions(visibleBox, rotation);

    if (options.style === 'diagonal') {
      const diagonalSpan = Math.hypot(dispW, dispH);
      const placement = computeRotatedTextCenterPlacement(
        dispW / 2,
        dispH / 2,
        45,
        visibleBox,
        rotation,
        requestedFontSize,
        measureWidth,
        diagonalSpan * 0.84
      );

      drawWatermark(page, placement);
    } else {
      const tileFontSize = Math.min(requestedFontSize, Math.max(14, Math.round(dispW * 0.14)));
      const textWidth = measureWidth(tileFontSize);
      const centers = computeTiledWatermarkCenters(dispW, dispH, textWidth, tileFontSize);
      const tileAngle = 35;

      for (const center of centers) {
        const placement = computeRotatedTextCenterPlacement(
          center.cx,
          center.cy,
          tileAngle,
          visibleBox,
          rotation,
          tileFontSize,
          measureWidth
        );
        drawWatermark(page, placement);
      }
    }

    stampedPages++;
  }

  onProgress?.(93, t('Finalizing watermarked PDF...'));
  const outBytes = await pdfDoc.save({ useObjectStreams: true });
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, t('Done'));

  return {
    blob: new Blob([new Uint8Array(outBytes)], { type: 'application/pdf' }),
    fileName: `${baseName}-watermarked.pdf`,
    pageCount: totalPages,
    stampedPages,
  };
}

export async function applyPageNumbersToPdf(
  sourceFile: File,
  options: PageNumberOptions,
  onProgress?: (pct: number, msg: string) => void
): Promise<ProtectOutputResult> {
  onProgress?.(10, t('Loading PDF in memory...'));
  const srcBytes = await sourceFile.arrayBuffer();
  const pdfDoc = await loadPdfForEditing(srcBytes, sourceFile.name);
  const pages = pdfDoc.getPages();
  const totalPages = pages.length;

  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontSize = clampPageNumberFontSize(options.fontSize);
  const parsedColor = parseHexRgbColor(options.colorHex) ?? { r: 0.06, g: 0.09, b: 0.16 };
  const color = rgb(parsedColor.r, parsedColor.g, parsedColor.b);

  let stampedPages = 0;

  for (let i = 0; i < totalPages; i++) {
    onProgress?.(
      Math.round(20 + ((i + 1) / Math.max(1, totalPages)) * 68),
      t('Numbering page {page} of {total}...', { page: i + 1, total: totalPages })
    );

    if (options.skipCoverPage && i === 0) {
      continue;
    }

    const page = pages[i];
    const visibleBox = resolveVisiblePageBox(page.getMediaBox(), page.getCropBox());
    const rotation = normalizePageRotation(page.getRotation().angle);

    const label = formatPageNumberLabel(i + 1, totalPages, options.format);
    const textWidth = font.widthOfTextAtSize(label, fontSize);
    const placement = computePageNumberPlacement(
      options.position,
      visibleBox,
      rotation,
      fontSize,
      textWidth
    );

    page.drawText(label, {
      x: placement.x,
      y: placement.y,
      size: placement.fontSize,
      font,
      color,
      rotate: degrees(placement.rotateDegrees),
    });

    stampedPages++;
  }

  onProgress?.(93, t('Finalizing numbered PDF...'));
  const outBytes = await pdfDoc.save({ useObjectStreams: true });
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, t('Done'));

  return {
    blob: new Blob([new Uint8Array(outBytes)], { type: 'application/pdf' }),
    fileName: `${baseName}-numbered.pdf`,
    pageCount: totalPages,
    stampedPages,
  };
}
