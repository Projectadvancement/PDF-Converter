import { PDFDocument, PageSizes, StandardFonts, degrees, rgb } from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import JSZip from 'jszip';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import mammoth from 'mammoth';
import { marked } from 'marked';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import * as XLSX from 'xlsx';
import {
  blocksToMarkdown,
  detectHasTransparentPixel,
  type DevicePerformance,
  type DocBlock,
  type DocumentQualityTier,
  type DocumentTierProfile,
  emuToPdfPoints,
  formatConvertedImageFileName,
  formatPageImageFileName,
  getDocumentTierProfile,
  getImageToPdfPlan,
  getPdfImageRenderScale,
  groupPdfTextItemsToLines,
  groupPdfTextItemsToTableRows,
  htmlToBlocks,
  type ImageOutputMode,
  linesToMarkdown,
  parseHexRgbColor,
  resolvePptxTargetPath,
  sanitizeWinAnsiText,
  type SourceFormat,
  stripExtension,
  type TargetFormat,
} from './formatters';
import {
  type CompressionLevel,
  chooseBestCompressedCandidate,
  getCompressionPreset,
} from './compressionPresets';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

export class ScannedPdfError extends Error {
  constructor(
    message = 'This PDF appears to be a scanned image with no selectable text. Text extraction requires selectable text rather than embedded page images.'
  ) {
    super(message);
    this.name = 'ScannedPdfError';
  }
}

export interface PageThumbnail {
  pageNumber: number;
  dataUrl: string;
  width: number;
  height: number;
}

export interface IndividualFileOutput {
  fileName: string;
  blob: Blob;
  mimeType: string;
  pageNumber: number;
}

export interface ConversionOutput {
  blob: Blob;
  fileName: string;
  mimeType: string;
  isZip?: boolean;
  pageCount?: number;
  note?: string;
  previewText?: string;
  previewImageUrls?: string[];
  individualFiles?: IndividualFileOutput[];
}

export interface CompressionOutput extends ConversionOutput {
  originalSize: number;
  compressedSize: number;
  savedBytes: number;
  savedPercent: number;
}

export type { CompressionLevel };
export type ImagePageSize = 'fit' | 'a4';

export interface SplitOptions {
  selectedPages: number[];
  rotations: Record<number, number>;
  mode: 'extract-single' | 'split-zip';
}

export interface ConvertOptions {
  imagePageSize?: ImagePageSize;
  imageQuality?: number;
  performanceMode?: DevicePerformance;
  imageOutputMode?: ImageOutputMode;
  documentTier?: DocumentQualityTier;
}

function escapeHtmlText(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function yieldToMain(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

function releaseCanvas(canvas: HTMLCanvasElement) {
  canvas.width = 0;
  canvas.height = 0;
}

function canvasToBlob(canvas: HTMLCanvasElement, mime: string, quality?: number): Promise<Blob> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (blob) resolve(blob);
        else reject(new Error('Failed to encode canvas output.'));
      },
      mime,
      quality
    );
  });
}

async function loadPdfJsDocument(data: ArrayBuffer) {
  const copy = new Uint8Array(data).slice();
  const task = pdfjsLib.getDocument({
    data: copy,
    useSystemFonts: true,
  });
  return task.promise;
}

async function closePdfJsDocument(pdfDoc: pdfjsLib.PDFDocumentProxy) {
  try {
    await pdfDoc.cleanup();
  } catch {
    // Ignore cleanup errors
  }
  try {
    await pdfDoc.loadingTask.destroy();
  } catch {
    // Ignore destroy errors
  }
}

export async function getPdfPageCount(file: File): Promise<number> {
  const buf = await file.arrayBuffer();
  const doc = await loadPdfJsDocument(buf);
  const count = doc.numPages;
  await closePdfJsDocument(doc);
  return count;
}

export async function renderPdfThumbnails(
  file: File,
  onProgress?: (pct: number, thumb: PageThumbnail, total: number) => void
): Promise<PageThumbnail[]> {
  const buf = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf);
  const total = pdfDoc.numPages;
  const thumbs: PageThumbnail[] = [];

  try {
    for (let i = 1; i <= total; i++) {
      const page = await pdfDoc.getPage(i);
      const baseViewport = page.getViewport({ scale: 1 });
      const targetWidth = 220;
      const scale = Math.min(0.65, targetWidth / Math.max(1, baseViewport.width));
      const viewport = page.getViewport({ scale });

      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round(viewport.width));
      canvas.height = Math.max(1, Math.round(viewport.height));
      const ctx = canvas.getContext('2d', { alpha: false });
      if (!ctx) throw new Error('Could not initialize 2D canvas context.');

      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);

      await page.render({ canvas, canvasContext: ctx, viewport }).promise;
      const dataUrl = canvas.toDataURL('image/jpeg', 0.72);
      const thumb: PageThumbnail = {
        pageNumber: i,
        dataUrl,
        width: Math.round(baseViewport.width),
        height: Math.round(baseViewport.height),
      };
      thumbs.push(thumb);

      releaseCanvas(canvas);
      page.cleanup();
      onProgress?.(Math.round((i / total) * 100), thumb, total);
      await yieldToMain();
    }
  } finally {
    await closePdfJsDocument(pdfDoc);
  }

  return thumbs;
}

export async function mergePdfFiles(
  files: File[],
  onProgress?: (pct: number, msg: string) => void
): Promise<ConversionOutput> {
  if (files.length < 2) {
    throw new Error('Select at least 2 PDF files to merge.');
  }
  const merged = await PDFDocument.create();
  let totalPages = 0;

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    onProgress?.(Math.round((i / files.length) * 85), `Reading ${file.name}...`);
    const bytes = await file.arrayBuffer();
    const src = await PDFDocument.load(bytes, { ignoreEncryption: true });
    const indices = src.getPageIndices();
    const copied = await merged.copyPages(src, indices);
    for (const page of copied) {
      merged.addPage(page);
      totalPages++;
    }
    await yieldToMain();
  }

  onProgress?.(94, 'Building merged PDF...');
  const outBytes = await merged.save({ useObjectStreams: true });
  const blob = new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
  onProgress?.(100, 'Done');

  return {
    blob,
    fileName: `${stripExtension(files[0].name)}-merged.pdf`,
    mimeType: 'application/pdf',
    pageCount: totalPages,
  };
}

export async function splitOrModifyPdf(
  file: File,
  options: SplitOptions,
  onProgress?: (pct: number, msg: string) => void
): Promise<ConversionOutput> {
  if (options.selectedPages.length === 0) {
    throw new Error('Select at least one page to keep or extract.');
  }

  onProgress?.(15, 'Loading PDF pages...');
  const bytes = await file.arrayBuffer();
  const srcDoc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const totalPages = srcDoc.getPageCount();
  const validPages = options.selectedPages.filter((p) => p >= 1 && p <= totalPages);

  if (validPages.length === 0) {
    throw new Error('No valid pages selected.');
  }

  const baseName = stripExtension(file.name);

  if (options.mode === 'split-zip' && validPages.length > 1) {
    const zip = new JSZip();
    for (let i = 0; i < validPages.length; i++) {
      const pageNum = validPages[i];
      onProgress?.(
        Math.round(20 + (i / validPages.length) * 70),
        `Extracting page ${pageNum}...`
      );
      const singleDoc = await PDFDocument.create();
      const [copied] = await singleDoc.copyPages(srcDoc, [pageNum - 1]);
      const extraRot = options.rotations[pageNum] ?? 0;
      if (extraRot !== 0) {
        const current = copied.getRotation().angle;
        copied.setRotation(degrees((current + extraRot) % 360));
      }
      singleDoc.addPage(copied);
      const singleBytes = await singleDoc.save({ useObjectStreams: true });
      zip.file(`${baseName}-page-${String(pageNum).padStart(3, '0')}.pdf`, singleBytes);
      await yieldToMain();
    }

    onProgress?.(95, 'Packaging ZIP archive...');
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    onProgress?.(100, 'Done');
    return {
      blob: zipBlob,
      fileName: `${baseName}-split-pages.zip`,
      mimeType: 'application/zip',
      isZip: true,
      pageCount: validPages.length,
    };
  }

  const outDoc = await PDFDocument.create();
  for (let i = 0; i < validPages.length; i++) {
    const pageNum = validPages[i];
    onProgress?.(
      Math.round(20 + (i / validPages.length) * 70),
      `Adding page ${pageNum}...`
    );
    const [copied] = await outDoc.copyPages(srcDoc, [pageNum - 1]);
    const extraRot = options.rotations[pageNum] ?? 0;
    if (extraRot !== 0) {
      const current = copied.getRotation().angle;
      copied.setRotation(degrees((current + extraRot) % 360));
    }
    outDoc.addPage(copied);
    await yieldToMain();
  }

  onProgress?.(94, 'Saving PDF...');
  const outBytes = await outDoc.save({ useObjectStreams: true });
  const blob = new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
  onProgress?.(100, 'Done');

  return {
    blob,
    fileName: `${baseName}-extracted.pdf`,
    mimeType: 'application/pdf',
    pageCount: validPages.length,
  };
}

async function buildLosslessRepackedPdfBlob(
  buf: ArrayBuffer
): Promise<{ blob: Blob; pageCount: number }> {
  const src = await PDFDocument.load(buf, { ignoreEncryption: true });
  src.setTitle('');
  src.setAuthor('');
  src.setSubject('');
  src.setKeywords([]);
  src.setProducer('PDF Converter');
  src.setCreator('PDF Converter');
  const outDoc = await PDFDocument.create();
  const copied = await outDoc.copyPages(src, src.getPageIndices());
  for (const p of copied) outDoc.addPage(p);
  const outBytes = await outDoc.save({
    useObjectStreams: true,
    addDefaultPage: false,
  });
  return {
    blob: new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' }),
    pageCount: outDoc.getPageCount(),
  };
}

export async function compressPdfFile(
  file: File,
  level: CompressionLevel,
  onProgress?: (pct: number, msg: string) => void
): Promise<CompressionOutput> {
  const originalSize = file.size;
  let buf: ArrayBuffer | null = await file.arrayBuffer();
  const baseName = stripExtension(file.name);
  const preset = getCompressionPreset(level);

  const pdfJsDoc = await loadPdfJsDocument(buf);
  const total = pdfJsDoc.numPages;
  const outDoc = await PDFDocument.create();

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(
        Math.round(10 + ((i - 1) / total) * 78),
        `Compressing page ${i} of ${total} (~${preset.dpi} DPI)...`
      );
      const page = await pdfJsDoc.getPage(i);
      const canvas = document.createElement('canvas');
      try {
        const origViewport = page.getViewport({ scale: 1 });
        const renderViewport = page.getViewport({ scale: preset.scale });

        canvas.width = Math.max(1, Math.round(renderViewport.width));
        canvas.height = Math.max(1, Math.round(renderViewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error('Canvas 2D context unavailable.');

        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        await page.render({ canvas, canvasContext: ctx, viewport: renderViewport }).promise;
        const jpgBlob = await canvasToBlob(canvas, 'image/jpeg', preset.jpegQuality);
        const jpgBytes = await jpgBlob.arrayBuffer();

        const embedded = await outDoc.embedJpg(jpgBytes);
        const outPage = outDoc.addPage([origViewport.width, origViewport.height]);
        outPage.drawImage(embedded, {
          x: 0,
          y: 0,
          width: origViewport.width,
          height: origViewport.height,
        });
      } finally {
        releaseCanvas(canvas);
        page.cleanup();
      }
      await yieldToMain();
    }
  } finally {
    await closePdfJsDocument(pdfJsDoc);
  }

  onProgress?.(91, 'Writing compressed PDF...');
  const outBytes = await outDoc.save({ useObjectStreams: true });
  const rasterBlob = new Blob([outBytes.buffer as ArrayBuffer], {
    type: 'application/pdf',
  });

  if (rasterBlob.size < originalSize) {
    buf = null;
    const savedBytes = originalSize - rasterBlob.size;
    const savedPercent =
      originalSize > 0 ? Math.round((savedBytes / originalSize) * 100) : 0;
    onProgress?.(100, 'Done');
    return {
      blob: rasterBlob,
      fileName: `${baseName}-compressed.pdf`,
      mimeType: 'application/pdf',
      pageCount: total,
      originalSize,
      compressedSize: rasterBlob.size,
      savedBytes,
      savedPercent,
    };
  }

  // Compression safeguard: raster output was >= original size, so fall back to lossless re-pack
  onProgress?.(96, 'Applying lossless size safeguard...');
  const repacked = await buildLosslessRepackedPdfBlob(buf);
  buf = null;

  const decision = chooseBestCompressedCandidate({
    originalSize,
    rasterSize: rasterBlob.size,
    repackedSize: repacked.blob.size,
  });

  const finalBlob =
    decision.kind === 'repacked'
      ? repacked.blob
      : file.slice(0, originalSize, 'application/pdf');

  onProgress?.(100, 'Done');

  return {
    blob: finalBlob,
    fileName: `${baseName}-compressed.pdf`,
    mimeType: 'application/pdf',
    pageCount: repacked.pageCount || total,
    originalSize,
    compressedSize: finalBlob.size,
    savedBytes: decision.savedBytes,
    savedPercent: decision.savedPercent,
    note:
      decision.savedBytes > 0
        ? 'Preserved original crisp text and vector graphics with lossless re-packing (rasterizing would have increased file size).'
        : 'Preserved your original PDF size — this file is already tightly packed and cannot be made smaller without inflating size.',
  };
}

async function extractPdfStructuredPages(
  file: File,
  onProgress?: (pct: number, msg: string) => void,
  profile: DocumentTierProfile = getDocumentTierProfile('standard')
): Promise<string[][]> {
  let buf: ArrayBuffer | null = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf);
  buf = null;
  const total = pdfDoc.numPages;
  const pagesLines: string[][] = [];
  let totalCharCount = 0;

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(
        Math.round(10 + (i / total) * 75),
        `Extracting text from page ${i} of ${total}...`
      );
      const page = await pdfDoc.getPage(i);
      const textContent = await page.getTextContent();
      const coords = textContent.items
        .filter((item): item is { str: string; transform: number[]; width: number; height: number; dir: string; fontName: string; hasEOL: boolean } => 'str' in item)
        .map((item) => ({
          str: item.str,
          x: item.transform?.[4] ?? 0,
          y: item.transform?.[5] ?? 0,
          height: Math.abs(item.height || item.transform?.[0] || 11),
          width: item.width ?? 0,
        }));

      const lines = groupPdfTextItemsToLines(coords);
      for (const l of lines) {
        totalCharCount += l.replace(/\s+/g, '').length;
      }
      pagesLines.push(lines);
      page.cleanup();
      if (profile.aggressiveCleanup) {
        await pdfDoc.cleanup();
      }
      await yieldToMain();
    }
  } finally {
    await closePdfJsDocument(pdfDoc);
  }

  if (total > 0 && totalCharCount < 10) {
    throw new ScannedPdfError(
      'This PDF appears to be a scanned image with no selectable text. Try converting it to PNG/JPG images instead, or run OCR first.'
    );
  }

  return pagesLines;
}

async function extractPdfTableRows(
  file: File,
  onProgress?: (pct: number, msg: string) => void,
  profile: DocumentTierProfile = getDocumentTierProfile('standard')
): Promise<{ rows: (string | number)[][]; pageCount: number }> {
  let buf: ArrayBuffer | null = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf);
  buf = null;
  const total = pdfDoc.numPages;
  const allRows: (string | number)[][] = [];
  let totalCharCount = 0;

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(
        Math.round(10 + ((i - 1) / Math.max(1, total)) * 70),
        `Extracting table data from page ${i} of ${total}...`
      );
      const page = await pdfDoc.getPage(i);
      const textContent = await page.getTextContent();
      const coords = textContent.items
        .filter(
          (
            item
          ): item is {
            str: string;
            transform: number[];
            width: number;
            height: number;
            dir: string;
            fontName: string;
            hasEOL: boolean;
          } => 'str' in item
        )
        .map((item) => ({
          str: item.str,
          x: item.transform?.[4] ?? 0,
          y: item.transform?.[5] ?? 0,
          height: Math.abs(item.height || item.transform?.[0] || 11),
          width: item.width ?? 0,
        }));

      const pageRows = groupPdfTextItemsToTableRows(coords);
      for (const row of pageRows) {
        for (const cell of row) {
          totalCharCount += String(cell).replace(/\s+/g, '').length;
        }
        allRows.push(row);
      }
      page.cleanup();
      if (profile.aggressiveCleanup) {
        await pdfDoc.cleanup();
      }
      await yieldToMain();
    }
  } finally {
    await closePdfJsDocument(pdfDoc);
  }

  if (total > 0 && totalCharCount < 10) {
    throw new ScannedPdfError(
      'This PDF appears to be a scanned image with no selectable text. Table extraction to Excel requires selectable text rather than embedded page images.'
    );
  }

  return { rows: allRows, pageCount: total };
}

async function renderBlocksToPdfBlob(
  blocks: DocBlock[],
  title: string,
  onProgress?: (pct: number, msg: string) => void,
  profile: DocumentTierProfile = getDocumentTierProfile('standard')
): Promise<{ blob: Blob; pageCount: number }> {
  const pdfDoc = await PDFDocument.create();
  if (title) pdfDoc.setTitle(sanitizeWinAnsiText(title));
  const regularFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const monoFont = await pdfDoc.embedFont(StandardFonts.Courier);

  const [pageW, pageH] = PageSizes.A4;
  const marginX = profile.pdfMarginPt;
  const marginTop = profile.pdfMarginPt + 4;
  const marginBottom = profile.pdfMarginPt + 2;
  const maxWidth = pageW - marginX * 2;
  const lhScale = profile.pdfLineHeightScale;

  let page = pdfDoc.addPage(PageSizes.A4);
  let y = pageH - marginTop;

  const ensureSpace = (needed: number) => {
    if (y - needed < marginBottom) {
      page = pdfDoc.addPage(PageSizes.A4);
      y = pageH - marginTop;
    }
  };

  const wrapText = (
    text: string,
    font: typeof regularFont,
    size: number,
    availWidth: number
  ): string[] => {
    const clean = sanitizeWinAnsiText(text);
    const words = clean.split(/\s+/).filter(Boolean);
    if (words.length === 0) return [];
    const lines: string[] = [];
    let current = '';

    for (const word of words) {
      const candidate = current ? `${current} ${word}` : word;
      if (font.widthOfTextAtSize(candidate, size) <= availWidth) {
        current = candidate;
      } else {
        if (current) lines.push(current);
        if (font.widthOfTextAtSize(word, size) <= availWidth) {
          current = word;
        } else {
          // Break very long unspaced token
          let slice = '';
          for (const ch of word) {
            if (font.widthOfTextAtSize(slice + ch, size) > availWidth) {
              lines.push(slice);
              slice = ch;
            } else {
              slice += ch;
            }
          }
          current = slice;
        }
      }
    }
    if (current) lines.push(current);
    return lines;
  };

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    if (i % 10 === 0) {
      onProgress?.(Math.round(35 + (i / Math.max(1, blocks.length)) * 55), 'Paginating PDF...');
    }

    if (block.type === 'h1') {
      const size = profile.tier === 'ultra' ? 21 : 20;
      const lineHeight = 27 * lhScale;
      const lines = wrapText(block.text, boldFont, size, maxWidth);
      y -= 6;
      for (const line of lines) {
        ensureSpace(lineHeight);
        page.drawText(line, {
          x: marginX,
          y,
          size,
          font: boldFont,
          color: rgb(0.08, 0.1, 0.14),
        });
        y -= lineHeight;
      }
      y -= 6;
    } else if (block.type === 'h2') {
      const size = profile.tier === 'ultra' ? 15.5 : 15;
      const lineHeight = 21 * lhScale;
      const lines = wrapText(block.text, boldFont, size, maxWidth);
      y -= 5;
      for (const line of lines) {
        ensureSpace(lineHeight);
        page.drawText(line, {
          x: marginX,
          y,
          size,
          font: boldFont,
          color: rgb(0.12, 0.15, 0.2),
        });
        y -= lineHeight;
      }
      y -= 4;
    } else if (block.type === 'h3') {
      const size = 12.5;
      const lineHeight = 18 * lhScale;
      const lines = wrapText(block.text, boldFont, size, maxWidth);
      y -= 3;
      for (const line of lines) {
        ensureSpace(lineHeight);
        page.drawText(line, {
          x: marginX,
          y,
          size,
          font: boldFont,
          color: rgb(0.18, 0.22, 0.28),
        });
        y -= lineHeight;
      }
      y -= 3;
    } else if (block.type === 'li') {
      const size = profile.tier === 'eco' ? 10.5 : 11;
      const lineHeight = 16.5 * lhScale;
      const indent = 14;
      const lines = wrapText(block.text, regularFont, size, maxWidth - indent);
      lines.forEach((line, idx) => {
        ensureSpace(lineHeight);
        if (idx === 0) {
          page.drawText('*', {
            x: marginX + 2,
            y,
            size,
            font: boldFont,
            color: profile.skipGraphics ? rgb(0.16, 0.2, 0.25) : rgb(0.88, 0.11, 0.28),
          });
        }
        page.drawText(line, {
          x: marginX + indent,
          y,
          size,
          font: regularFont,
          color: rgb(0.16, 0.2, 0.25),
        });
        y -= lineHeight;
      });
      y -= 3;
    } else if (block.type === 'code') {
      const size = 9.5;
      const lineHeight = 14 * lhScale;
      const codeLines = block.text.split('\n');
      for (const rawLine of codeLines) {
        const wrapped = wrapText(rawLine || ' ', monoFont, size, maxWidth - 16);
        const toDraw = wrapped.length > 0 ? wrapped : [' '];
        for (const line of toDraw) {
          ensureSpace(lineHeight);
          page.drawText(line, {
            x: marginX + 8,
            y,
            size,
            font: monoFont,
            color: rgb(0.15, 0.18, 0.24),
          });
          y -= lineHeight;
        }
      }
      y -= 6;
    } else {
      const size = profile.tier === 'eco' ? 10.5 : 11;
      const lineHeight = 16.5 * lhScale;
      const lines = wrapText(block.text, regularFont, size, maxWidth);
      for (const line of lines) {
        ensureSpace(lineHeight);
        page.drawText(line, {
          x: marginX,
          y,
          size,
          font: regularFont,
          color: rgb(0.16, 0.2, 0.25),
        });
        y -= lineHeight;
      }
      y -= 6;
    }
  }

  if (profile.tier === 'pro' || profile.tier === 'ultra') {
    const pages = pdfDoc.getPages();
    const totalPages = pages.length;
    for (let p = 0; p < totalPages; p++) {
      const footerText = `Page ${p + 1} of ${totalPages}`;
      const footerW = regularFont.widthOfTextAtSize(footerText, 8.5);
      pages[p].drawText(footerText, {
        x: (pageW - footerW) / 2,
        y: Math.max(20, marginBottom * 0.45),
        size: 8.5,
        font: regularFont,
        color: rgb(0.45, 0.5, 0.58),
      });
    }
  }

  onProgress?.(94, 'Finalizing PDF...');
  const bytes = await pdfDoc.save({ useObjectStreams: profile.useObjectStreams });
  return {
    blob: new Blob([bytes.buffer as ArrayBuffer], { type: 'application/pdf' }),
    pageCount: pdfDoc.getPageCount(),
  };
}

function markdownToBlocks(mdText: string): DocBlock[] {
  const tokens = marked.lexer(mdText);
  const blocks: DocBlock[] = [];

  for (const token of tokens) {
    if (token.type === 'heading') {
      const t = token.depth === 1 ? 'h1' : token.depth === 2 ? 'h2' : 'h3';
      blocks.push({ type: t, text: token.text });
    } else if (token.type === 'list') {
      for (const item of token.items) {
        blocks.push({ type: 'li', text: item.text.replace(/\n+/g, ' ').trim() });
      }
    } else if (token.type === 'code') {
      blocks.push({ type: 'code', text: token.text });
    } else if (token.type === 'blockquote') {
      blocks.push({ type: 'p', text: token.text.trim() });
    } else if (token.type === 'paragraph') {
      blocks.push({ type: 'p', text: token.text.replace(/\n+/g, ' ').trim() });
    } else if (token.type === 'text' && 'text' in token && token.text.trim()) {
      blocks.push({ type: 'p', text: token.text.trim() });
    }
  }

  if (blocks.length === 0 && mdText.trim()) {
    for (const para of mdText.split(/\n{2,}/)) {
      const trimmed = para.trim();
      if (trimmed) blocks.push({ type: 'p', text: trimmed });
    }
  }
  return blocks;
}

function plainTextToBlocks(txt: string): DocBlock[] {
  const blocks: DocBlock[] = [];
  for (const para of txt.split(/\r?\n\r?\n/)) {
    const cleaned = para.replace(/\r?\n/g, ' ').trim();
    if (cleaned) blocks.push({ type: 'p', text: cleaned });
  }
  return blocks;
}

async function blocksToDocxBlob(
  blocks: DocBlock[],
  profile: DocumentTierProfile = getDocumentTierProfile('standard')
): Promise<Blob> {
  const isEco = profile.tier === 'eco';
  const isUltra = profile.tier === 'ultra';
  const isProOrUltra = profile.tier === 'pro' || isUltra;
  const lineSpacing = isEco ? 240 : isUltra ? 300 : isProOrUltra ? 276 : undefined;
  const pageMargin = isEco ? 1080 : isUltra ? 1620 : 1440;

  const children = blocks.map((block) => {
    if (block.type === 'h1') {
      return new Paragraph({
        heading: isEco ? undefined : HeadingLevel.HEADING_1,
        spacing: { before: isEco ? 120 : 240, after: isEco ? 60 : 120 },
        children: [new TextRun({ text: block.text, bold: true, size: isUltra ? 34 : 32 })],
      });
    }
    if (block.type === 'h2') {
      return new Paragraph({
        heading: isEco ? undefined : HeadingLevel.HEADING_2,
        spacing: { before: isEco ? 100 : 200, after: isEco ? 50 : 100 },
        children: [new TextRun({ text: block.text, bold: true, size: isUltra ? 28 : 26 })],
      });
    }
    if (block.type === 'h3') {
      return new Paragraph({
        heading: isEco ? undefined : HeadingLevel.HEADING_3,
        spacing: { before: isEco ? 80 : 160, after: isEco ? 40 : 80 },
        children: [new TextRun({ text: block.text, bold: true, size: 22 })],
      });
    }
    if (block.type === 'li') {
      return new Paragraph({
        bullet: isEco ? undefined : { level: 0 },
        spacing: { after: isEco ? 40 : 80, ...(lineSpacing ? { line: lineSpacing } : {}) },
        children: [new TextRun({ text: isEco ? `- ${block.text}` : block.text, size: 22 })],
      });
    }
    if (block.type === 'code') {
      return new Paragraph({
        spacing: { before: isEco ? 60 : 100, after: isEco ? 60 : 120 },
        children: [new TextRun({ text: block.text, font: 'Courier New', size: 20 })],
      });
    }
    return new Paragraph({
      spacing: { after: isEco ? 80 : 140, ...(lineSpacing ? { line: lineSpacing } : {}) },
      children: [new TextRun({ text: block.text, size: 22 })],
    });
  });

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            margin: {
              top: pageMargin,
              right: pageMargin,
              bottom: pageMargin,
              left: pageMargin,
            },
          },
        },
        children:
          children.length > 0
            ? children
            : [new Paragraph({ children: [new TextRun('')] })],
      },
    ],
  });
  return Packer.toBlob(doc);
}

async function decodeImageFallbackElement(file: File): Promise<HTMLImageElement> {
  const url = URL.createObjectURL(file);
  try {
    return await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error(`Could not decode image: ${file.name}`));
      el.src = url;
    });
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function imageFileToCompatibleBytes(
  file: File,
  profile: DocumentTierProfile = getDocumentTierProfile('standard')
): Promise<{ type: 'png' | 'jpg'; bytes: ArrayBuffer; width: number; height: number }> {
  const lower = file.name.toLowerCase();
  const isPngOrWebp =
    lower.endsWith('.png') ||
    file.type === 'image/png' ||
    lower.endsWith('.webp') ||
    file.type === 'image/webp';

  let bitmap: ImageBitmap | null = null;
  let fallbackImg: HTMLImageElement | null = null;
  const uprightCanvas = document.createElement('canvas');
  const outputCanvas = document.createElement('canvas');

  try {
    if (typeof createImageBitmap === 'function') {
      try {
        bitmap = await createImageBitmap(file, { imageOrientation: 'from-image' });
      } catch {
        try {
          bitmap = await createImageBitmap(file);
        } catch {
          fallbackImg = await decodeImageFallbackElement(file);
        }
      }
    } else {
      fallbackImg = await decodeImageFallbackElement(file);
    }

    const uprightW = Math.max(
      1,
      bitmap ? bitmap.width : fallbackImg ? fallbackImg.naturalWidth || fallbackImg.width : 1
    );
    const uprightH = Math.max(
      1,
      bitmap ? bitmap.height : fallbackImg ? fallbackImg.naturalHeight || fallbackImg.height : 1
    );

    // Draw onto an upright <canvas> (width = bitmap.width, height = bitmap.height) first
    // so EXIF orientation is normalized consistently before tier scaling & embedding.
    uprightCanvas.width = uprightW;
    uprightCanvas.height = uprightH;
    const uprightCtx = uprightCanvas.getContext('2d', {
      alpha: isPngOrWebp && profile.tier !== 'eco',
      willReadFrequently: isPngOrWebp && (profile.tier === 'standard' || profile.tier === 'pro'),
    });
    if (!uprightCtx) throw new Error('Canvas unavailable.');

    if (!(isPngOrWebp && profile.tier !== 'eco')) {
      uprightCtx.fillStyle = '#FFFFFF';
      uprightCtx.fillRect(0, 0, uprightW, uprightH);
    }
    if (bitmap) {
      uprightCtx.drawImage(bitmap, 0, 0, uprightW, uprightH);
    } else if (fallbackImg) {
      uprightCtx.drawImage(fallbackImg, 0, 0, uprightW, uprightH);
    }

    let hasAlpha = false;
    if (isPngOrWebp && (profile.tier === 'standard' || profile.tier === 'pro')) {
      const imgData = uprightCtx.getImageData(0, 0, uprightW, uprightH);
      hasAlpha = detectHasTransparentPixel(imgData.data);
    } else if (isPngOrWebp && profile.tier === 'ultra') {
      hasAlpha = true;
    }

    const plan = getImageToPdfPlan(uprightW, uprightH, isPngOrWebp, hasAlpha, profile.tier);
    let sourceCanvas: HTMLCanvasElement = uprightCanvas;

    if (plan.targetWidth !== uprightW || plan.targetHeight !== uprightH) {
      outputCanvas.width = plan.targetWidth;
      outputCanvas.height = plan.targetHeight;
      const outCtx = outputCanvas.getContext('2d', {
        alpha: plan.outputMime === 'image/png',
      });
      if (!outCtx) throw new Error('Canvas unavailable.');
      if (plan.outputMime === 'image/jpeg') {
        outCtx.fillStyle = '#FFFFFF';
        outCtx.fillRect(0, 0, plan.targetWidth, plan.targetHeight);
      }
      outCtx.imageSmoothingEnabled = true;
      outCtx.imageSmoothingQuality =
        profile.highPrecisionAssets || profile.tier === 'standard' ? 'high' : 'medium';
      outCtx.drawImage(uprightCanvas, 0, 0, plan.targetWidth, plan.targetHeight);
      sourceCanvas = outputCanvas;
    } else if (plan.outputMime === 'image/jpeg' && isPngOrWebp && profile.tier !== 'eco') {
      // Composite white behind opaque PNG before JPEG encoding
      uprightCtx.globalCompositeOperation = 'destination-over';
      uprightCtx.fillStyle = '#FFFFFF';
      uprightCtx.fillRect(0, 0, uprightW, uprightH);
      uprightCtx.globalCompositeOperation = 'source-over';
    }

    if (plan.outputMime === 'image/png') {
      const pngBlob = await canvasToBlob(sourceCanvas, 'image/png');
      return {
        type: 'png',
        bytes: await pngBlob.arrayBuffer(),
        width: plan.targetWidth,
        height: plan.targetHeight,
      };
    }

    const jpgBlob = await canvasToBlob(sourceCanvas, 'image/jpeg', plan.jpegQuality);
    return {
      type: 'jpg',
      bytes: await jpgBlob.arrayBuffer(),
      width: plan.targetWidth,
      height: plan.targetHeight,
    };
  } finally {
    bitmap?.close();
    releaseCanvas(uprightCanvas);
    releaseCanvas(outputCanvas);
  }
}

export async function convertFiles(
  files: File[],
  sourceFormat: SourceFormat,
  targetFormat: TargetFormat,
  options: ConvertOptions = {},
  onProgress?: (pct: number, msg: string) => void
): Promise<ConversionOutput> {
  if (files.length === 0) {
    throw new Error('Choose at least one file to convert.');
  }

  const primary = files[0];
  const baseName = stripExtension(primary.name);
  const resolvedTier: DocumentQualityTier =
    options.documentTier ?? (options.performanceMode === 'strong' ? 'pro' : 'standard');
  const docProfile = getDocumentTierProfile(resolvedTier);

  // 1. Images (JPG / PNG / WebP) -> PDF
  if (
    (sourceFormat === 'png' || sourceFormat === 'jpg' || sourceFormat === 'webp') &&
    targetFormat === 'pdf'
  ) {
    const pdfDoc = await PDFDocument.create();
    const pageSizeMode = options.imagePageSize ?? 'a4';

    for (let i = 0; i < files.length; i++) {
      const imgFile = files[i];
      onProgress?.(
        Math.round(10 + (i / files.length) * 80),
        `Embedding image ${i + 1} of ${files.length}...`
      );
      const decoded = await imageFileToCompatibleBytes(imgFile, docProfile);
      const embedded =
        decoded.type === 'jpg'
          ? await pdfDoc.embedJpg(decoded.bytes)
          : await pdfDoc.embedPng(decoded.bytes);

      if (pageSizeMode === 'fit') {
        const page = pdfDoc.addPage([decoded.width, decoded.height]);
        page.drawImage(embedded, {
          x: 0,
          y: 0,
          width: decoded.width,
          height: decoded.height,
        });
      } else {
        const isLandscape = decoded.width > decoded.height;
        const [a4W, a4H] = isLandscape
          ? [PageSizes.A4[1], PageSizes.A4[0]]
          : PageSizes.A4;
        const page = pdfDoc.addPage([a4W, a4H]);
        const margin = docProfile.tier === 'eco' ? 24 : docProfile.tier === 'ultra' ? 40 : 36;
        const availW = a4W - margin * 2;
        const availH = a4H - margin * 2;
        const ratio = Math.min(availW / decoded.width, availH / decoded.height);
        const drawW = decoded.width * ratio;
        const drawH = decoded.height * ratio;
        page.drawImage(embedded, {
          x: (a4W - drawW) / 2,
          y: (a4H - drawH) / 2,
          width: drawW,
          height: drawH,
        });
      }
      await yieldToMain();
    }

    onProgress?.(95, 'Saving PDF...');
    const pdfBytes = await pdfDoc.save({ useObjectStreams: docProfile.useObjectStreams });
    onProgress?.(100, 'Done');
    return {
      blob: new Blob([pdfBytes.buffer as ArrayBuffer], { type: 'application/pdf' }),
      fileName: files.length > 1 ? `${baseName}-images.pdf` : `${baseName}.pdf`,
      mimeType: 'application/pdf',
      pageCount: files.length,
    };
  }

  // 1b. Image <-> Image (PNG <-> JPG) via HTML5 Canvas
  if (
    (sourceFormat === 'png' || sourceFormat === 'jpg' || sourceFormat === 'webp') &&
    (targetFormat === 'png' || targetFormat === 'jpg')
  ) {
    const ext = targetFormat;
    const mime = targetFormat === 'png' ? 'image/png' : 'image/jpeg';
    const quality = targetFormat === 'jpg' ? options.imageQuality ?? docProfile.canvasQuality : undefined;
    const outputMode: ImageOutputMode = options.imageOutputMode ?? 'individual';
    const usedNames = new Set<string>();

    const convertSingleImageViaCanvas = async (file: File): Promise<Blob> => {
      const srcUrl = URL.createObjectURL(file);
      const canvas = document.createElement('canvas');
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error(`Could not decode image: ${file.name}`));
          el.src = srcUrl;
        });

        const naturalW = Math.max(1, img.naturalWidth || img.width);
        const naturalH = Math.max(1, img.naturalHeight || img.height);
        const ecoCap = docProfile.tier === 'eco' ? Math.min(1, 1600 / Math.max(naturalW, naturalH)) : 1;
        const width = Math.max(1, Math.round(naturalW * ecoCap));
        const height = Math.max(1, Math.round(naturalH * ecoCap));
        canvas.width = width;
        canvas.height = height;

        if (targetFormat === 'jpg') {
          const ctx = canvas.getContext('2d', { alpha: false });
          if (!ctx) throw new Error('Canvas unavailable.');
          if (docProfile.highPrecisionAssets) {
            ctx.imageSmoothingEnabled = true;
            ctx.imageSmoothingQuality = 'high';
          }
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
        } else {
          const ctx = canvas.getContext('2d');
          if (!ctx) throw new Error('Canvas unavailable.');
          if (docProfile.highPrecisionAssets) {
            ctx.imageSmoothingEnabled = true;
            ctx.imageSmoothingQuality = 'high';
          }
          ctx.clearRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
        }

        return await canvasToBlob(canvas, mime, quality);
      } finally {
        releaseCanvas(canvas);
        URL.revokeObjectURL(srcUrl);
      }
    };

    if (files.length === 1) {
      onProgress?.(40, `Converting ${primary.name} to ${ext.toUpperCase()}...`);
      const outBlob = await convertSingleImageViaCanvas(primary);
      const outName = formatConvertedImageFileName(primary.name, ext, usedNames);
      onProgress?.(100, 'Done');
      return {
        blob: outBlob,
        fileName: outName,
        mimeType: mime,
        pageCount: 1,
      };
    }

    if (outputMode === 'individual') {
      const individualFiles: IndividualFileOutput[] = [];
      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        onProgress?.(
          Math.round(10 + (i / files.length) * 85),
          `Converting image ${i + 1} of ${files.length}...`
        );
        const outBlob = await convertSingleImageViaCanvas(file);
        individualFiles.push({
          fileName: formatConvertedImageFileName(file.name, ext, usedNames),
          blob: outBlob,
          mimeType: mime,
          pageNumber: i + 1,
        });
        await yieldToMain();
      }

      onProgress?.(100, 'Done');
      return {
        blob: individualFiles[0].blob,
        fileName: individualFiles[0].fileName,
        mimeType: mime,
        isZip: false,
        pageCount: files.length,
        individualFiles,
      };
    }

    const zip = new JSZip();
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      onProgress?.(
        Math.round(10 + (i / files.length) * 80),
        `Converting image ${i + 1} of ${files.length}...`
      );
      const outBlob = await convertSingleImageViaCanvas(file);
      const outName = formatConvertedImageFileName(file.name, ext, usedNames);
      zip.file(outName, outBlob);
      await yieldToMain();
    }

    onProgress?.(94, 'Packaging ZIP archive...');
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    onProgress?.(100, 'Done');
    return {
      blob: zipBlob,
      fileName: `${baseName}-${ext}-images.zip`,
      mimeType: 'application/zip',
      isZip: true,
      pageCount: files.length,
    };
  }

  // 2. PDF -> PNG / JPG
  if (sourceFormat === 'pdf' && (targetFormat === 'png' || targetFormat === 'jpg')) {
    let buf: ArrayBuffer | null = await primary.arrayBuffer();
    const pdfDoc = await loadPdfJsDocument(buf);
    buf = null;
    const total = pdfDoc.numPages;
    const mime = targetFormat === 'png' ? 'image/png' : 'image/jpeg';
    const ext = targetFormat;
    const quality = targetFormat === 'jpg' ? options.imageQuality ?? docProfile.canvasQuality : undefined;
    const renderScale = getPdfImageRenderScale(resolvedTier);
    const outputMode: ImageOutputMode = options.imageOutputMode ?? 'individual';

    try {
      if (total === 1) {
        onProgress?.(40, 'Rendering page 1...');
        const page = await pdfDoc.getPage(1);
        const viewport = page.getViewport({ scale: renderScale });
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error('Canvas unavailable.');
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvas, canvasContext: ctx, viewport }).promise;
        const blob = await canvasToBlob(canvas, mime, quality);
        releaseCanvas(canvas);
        page.cleanup();
        if (docProfile.aggressiveCleanup) {
          await pdfDoc.cleanup();
        }
        onProgress?.(100, 'Done');
        return {
          blob,
          fileName: formatPageImageFileName(baseName, 1, 1, ext),
          mimeType: mime,
          pageCount: 1,
        };
      }

      if (outputMode === 'individual') {
        const individualFiles: IndividualFileOutput[] = [];

        for (let i = 1; i <= total; i++) {
          onProgress?.(
            Math.round(10 + ((i - 1) / total) * 85),
            `Rendering page ${i} of ${total}...`
          );
          const page = await pdfDoc.getPage(i);
          const viewport = page.getViewport({ scale: renderScale });
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.round(viewport.width));
          canvas.height = Math.max(1, Math.round(viewport.height));
          const ctx = canvas.getContext('2d', { alpha: false });
          if (!ctx) throw new Error('Canvas unavailable.');
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          await page.render({ canvas, canvasContext: ctx, viewport }).promise;
          const blob = await canvasToBlob(canvas, mime, quality);
          individualFiles.push({
            fileName: formatPageImageFileName(baseName, i, total, ext),
            blob,
            mimeType: mime,
            pageNumber: i,
          });
          releaseCanvas(canvas);
          page.cleanup();
          if (docProfile.aggressiveCleanup) {
            await pdfDoc.cleanup();
          }
          await yieldToMain();
        }

        onProgress?.(100, 'Done');
        return {
          blob: individualFiles[0].blob,
          fileName: individualFiles[0].fileName,
          mimeType: mime,
          isZip: false,
          pageCount: total,
          individualFiles,
        };
      }

      const zip = new JSZip();

      for (let i = 1; i <= total; i++) {
        onProgress?.(
          Math.round(10 + ((i - 1) / total) * 80),
          `Rendering page ${i} of ${total}...`
        );
        const page = await pdfDoc.getPage(i);
        const viewport = page.getViewport({ scale: renderScale });
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error('Canvas unavailable.');
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvas, canvasContext: ctx, viewport }).promise;
        const blob = await canvasToBlob(canvas, mime, quality);
        zip.file(formatPageImageFileName(baseName, i, total, ext), blob);
        releaseCanvas(canvas);
        page.cleanup();
        if (docProfile.aggressiveCleanup) {
          await pdfDoc.cleanup();
        }
        await yieldToMain();
      }

      onProgress?.(94, 'Packaging ZIP archive...');
      const zipBlob = await zip.generateAsync({ type: 'blob' });
      onProgress?.(100, 'Done');
      return {
        blob: zipBlob,
        fileName: `${baseName}-${ext}-pages.zip`,
        mimeType: 'application/zip',
        isZip: true,
        pageCount: total,
      };
    } finally {
      await closePdfJsDocument(pdfDoc);
    }
  }

  // 3. PDF -> TXT / Markdown / DOCX / XLSX
  if (
    sourceFormat === 'pdf' &&
    (targetFormat === 'txt' ||
      targetFormat === 'md' ||
      targetFormat === 'docx' ||
      targetFormat === 'xlsx')
  ) {
    if (targetFormat === 'xlsx') {
      const { rows, pageCount } = await extractPdfTableRows(primary, onProgress, docProfile);
      if (rows.length === 0) {
        throw new Error('No tabular or text data could be extracted from this PDF.');
      }

      onProgress?.(88, 'Building Excel (.xlsx) workbook...');
      const wb = XLSX.utils.book_new();
      if (docProfile.tier === 'ultra') {
        wb.Props = { Title: baseName, Application: 'PDF Converter' };
      }
      const ws = XLSX.utils.aoa_to_sheet(rows);
      if (!docProfile.textFirst) {
        const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
        const pad = docProfile.tier === 'ultra' ? 5 : docProfile.tier === 'pro' ? 4 : 2;
        const maxWidthCap = docProfile.tier === 'ultra' ? 60 : 48;
        ws['!cols'] = Array.from({ length: maxCols }, (_, colIdx) => {
          let maxLen = 10;
          for (const row of rows) {
            const val = row[colIdx];
            if (val !== undefined && val !== null) {
              maxLen = Math.max(maxLen, String(val).length + pad);
            }
          }
          return { wch: Math.min(maxWidthCap, maxLen) };
        });
      }

      XLSX.utils.book_append_sheet(wb, ws, 'Extracted Data');
      const outBuffer = XLSX.write(wb, {
        bookType: 'xlsx',
        type: 'array',
        compression: docProfile.tier === 'eco',
      }) as ArrayBuffer;
      const xlsxBlob = new Blob([outBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const previewText = rows
        .slice(0, 15)
        .map((r) => r.join(' | '))
        .join('\n')
        .slice(0, 600);

      onProgress?.(100, 'Done');
      return {
        blob: xlsxBlob,
        fileName: `${baseName}.xlsx`,
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        pageCount,
        previewText,
      };
    }

    const pagesLines = await extractPdfStructuredPages(primary, onProgress, docProfile);

    if (targetFormat === 'txt') {
      const txt = pagesLines.map((lines) => lines.join('\n')).join('\n\n---\n\n').trim();
      onProgress?.(100, 'Done');
      return {
        blob: new Blob([txt], { type: 'text/plain;charset=utf-8' }),
        fileName: `${baseName}.txt`,
        mimeType: 'text/plain',
        pageCount: pagesLines.length,
        previewText: txt.slice(0, 600),
      };
    }

    if (targetFormat === 'md') {
      const md = docProfile.textFirst
        ? pagesLines.map((lines) => lines.join('\n')).join('\n\n---\n\n').trim()
        : pagesLines.map((lines) => linesToMarkdown(lines)).join('\n\n---\n\n').trim();
      onProgress?.(100, 'Done');
      return {
        blob: new Blob([md], { type: 'text/markdown;charset=utf-8' }),
        fileName: `${baseName}.md`,
        mimeType: 'text/markdown',
        pageCount: pagesLines.length,
        previewText: md.slice(0, 600),
      };
    }

    // PDF -> DOCX
    onProgress?.(90, 'Building Word (.docx) document...');
    const blocks: DocBlock[] = [];
    if (docProfile.textFirst) {
      for (const lines of pagesLines) {
        const pageText = lines.join('\n').trim();
        if (pageText) blocks.push(...plainTextToBlocks(pageText));
      }
    } else {
      for (const lines of pagesLines) {
        const md = linesToMarkdown(lines);
        blocks.push(...markdownToBlocks(md));
      }
    }
    const docxBlob = await blocksToDocxBlob(blocks, docProfile);
    onProgress?.(100, 'Done');
    return {
      blob: docxBlob,
      fileName: `${baseName}.docx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      pageCount: pagesLines.length,
    };
  }

  // 4. DOCX -> HTML / TXT / Markdown / PDF
  if (sourceFormat === 'docx') {
    onProgress?.(25, 'Reading Word (.docx) document...');
    let arrayBuffer: ArrayBuffer | null = await primary.arrayBuffer();

    if (targetFormat === 'txt' || docProfile.textFirst) {
      const result = await mammoth.extractRawText({ arrayBuffer });
      arrayBuffer = null;
      const txt = result.value.trim();
      if (!txt) {
        throw new Error('This Word document contains no readable text.');
      }

      if (targetFormat === 'txt') {
        onProgress?.(100, 'Done');
        return {
          blob: new Blob([txt], { type: 'text/plain;charset=utf-8' }),
          fileName: `${baseName}.txt`,
          mimeType: 'text/plain',
          previewText: txt.slice(0, 600),
        };
      }

      if (targetFormat === 'html') {
        const bodyHtml = plainTextToBlocks(txt)
          .map((b) => `<p>${escapeHtmlText(b.text)}</p>`)
          .join('\n');
        const ecoHtml = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>${escapeHtmlText(baseName)}</title>
<style>body{font-family:sans-serif;line-height:1.5;max-width:720px;margin:2rem auto;padding:0 1rem;}</style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
        onProgress?.(100, 'Done');
        return {
          blob: new Blob([ecoHtml], { type: 'text/html;charset=utf-8' }),
          fileName: `${baseName}.html`,
          mimeType: 'text/html',
          previewText: txt.slice(0, 600),
        };
      }

      if (targetFormat === 'md') {
        const md = linesToMarkdown(txt.split(/\r?\n/));
        onProgress?.(100, 'Done');
        return {
          blob: new Blob([md], { type: 'text/markdown;charset=utf-8' }),
          fileName: `${baseName}.md`,
          mimeType: 'text/markdown',
          previewText: md.slice(0, 600),
        };
      }

      if (targetFormat === 'pdf') {
        const ecoBlocks = plainTextToBlocks(txt);
        const { blob, pageCount } = await renderBlocksToPdfBlob(
          ecoBlocks,
          baseName,
          onProgress,
          docProfile
        );
        onProgress?.(100, 'Done');
        return {
          blob,
          fileName: `${baseName}.pdf`,
          mimeType: 'application/pdf',
          pageCount,
        };
      }
    }

    const htmlResult = await mammoth.convertToHtml({ arrayBuffer: arrayBuffer! });
    arrayBuffer = null;
    const bodyHtml = htmlResult.value;

    if (targetFormat === 'html') {
      const maxWidthPx =
        docProfile.tier === 'ultra' ? 860 : docProfile.tier === 'pro' ? 820 : 760;
      const printCss =
        docProfile.tier === 'pro' || docProfile.tier === 'ultra'
          ? `  @media print { body { margin: 0; max-width: none; } }`
          : '';
      const standaloneHtml = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>${escapeHtmlText(baseName)}</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; line-height: 1.65; color: #0f172a; max-width: ${maxWidthPx}px; margin: 3rem auto; padding: 0 1.5rem; }
  h1, h2, h3 { line-height: 1.25; margin-top: 1.75rem; }
  table { border-collapse: collapse; width: 100%; margin: 1.5rem 0; }
  th, td { border: 1px solid #cbd5e1; padding: 0.5rem 0.75rem; text-align: left; }
  img { max-width: 100%; height: auto; }
${printCss}
</style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
      onProgress?.(100, 'Done');
      return {
        blob: new Blob([standaloneHtml], { type: 'text/html;charset=utf-8' }),
        fileName: `${baseName}.html`,
        mimeType: 'text/html',
        previewText: bodyHtml.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 600),
      };
    }

    const blocks = htmlToBlocks(bodyHtml);
    if (blocks.length === 0) {
      throw new Error('This Word document contains no extractable text.');
    }

    if (targetFormat === 'md') {
      const md = blocksToMarkdown(blocks);
      onProgress?.(100, 'Done');
      return {
        blob: new Blob([md], { type: 'text/markdown;charset=utf-8' }),
        fileName: `${baseName}.md`,
        mimeType: 'text/markdown',
        previewText: md.slice(0, 600),
      };
    }

    if (targetFormat === 'pdf') {
      const { blob, pageCount } = await renderBlocksToPdfBlob(
        blocks,
        baseName,
        onProgress,
        docProfile
      );
      onProgress?.(100, 'Done');
      return {
        blob,
        fileName: `${baseName}.pdf`,
        mimeType: 'application/pdf',
        pageCount,
      };
    }
  }

  // 5. TXT / Markdown -> PDF / DOCX / HTML
  if (sourceFormat === 'txt' || sourceFormat === 'md') {
    onProgress?.(20, 'Reading text content...');
    const rawText = await primary.text();
    if (!rawText.trim()) {
      throw new Error('The uploaded text file is empty.');
    }

    if (sourceFormat === 'md' && targetFormat === 'html') {
      const rendered = await marked.parse(rawText);
      const maxWidthPx =
        docProfile.tier === 'eco'
          ? 700
          : docProfile.tier === 'ultra'
            ? 860
            : docProfile.tier === 'pro'
              ? 820
              : 760;
      const standaloneHtml = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>${escapeHtmlText(baseName)}</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; line-height: 1.65; color: #0f172a; max-width: ${maxWidthPx}px; margin: 3rem auto; padding: 0 1.5rem; }
  pre, code { background: #f1f5f9; border-radius: 6px; padding: 0.15rem 0.35rem; font-family: ui-monospace, monospace; }
  pre { padding: 1rem; overflow-x: auto; }
</style>
</head>
<body>
${rendered}
</body>
</html>`;
      onProgress?.(100, 'Done');
      return {
        blob: new Blob([standaloneHtml], { type: 'text/html;charset=utf-8' }),
        fileName: `${baseName}.html`,
        mimeType: 'text/html',
      };
    }

    const blocks =
      sourceFormat === 'md' && !docProfile.textFirst
        ? markdownToBlocks(rawText)
        : sourceFormat === 'md'
          ? markdownToBlocks(rawText)
          : plainTextToBlocks(rawText);

    if (targetFormat === 'pdf') {
      const { blob, pageCount } = await renderBlocksToPdfBlob(
        blocks,
        baseName,
        onProgress,
        docProfile
      );
      onProgress?.(100, 'Done');
      return {
        blob,
        fileName: `${baseName}.pdf`,
        mimeType: 'application/pdf',
        pageCount,
      };
    }

    if (targetFormat === 'docx') {
      onProgress?.(70, 'Building Word (.docx) document...');
      const docxBlob = await blocksToDocxBlob(blocks, docProfile);
      onProgress?.(100, 'Done');
      return {
        blob: docxBlob,
        fileName: `${baseName}.docx`,
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      };
    }
  }

  // 6. Excel / CSV (.xlsx / .xls / .csv) -> PDF via xlsx + jspdf + jspdf-autotable
  if (
    (sourceFormat === 'xlsx' || sourceFormat === 'xls' || sourceFormat === 'csv') &&
    targetFormat === 'pdf'
  ) {
    onProgress?.(20, 'Reading spreadsheet locally...');
    let workbook: XLSX.WorkBook;
    if (sourceFormat === 'csv') {
      const text = await primary.text();
      workbook = XLSX.read(text, { type: 'string' });
    } else {
      let rawBuf: ArrayBuffer | null = await primary.arrayBuffer();
      workbook = XLSX.read(rawBuf, { type: 'array' });
      rawBuf = null;
    }

    interface ParsedSheet {
      name: string;
      rows: string[][];
      maxCols: number;
    }

    const parsedSheets: ParsedSheet[] = [];
    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;
      const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
        header: 1,
        defval: '',
        blankrows: false,
      });

      const cleanedRows: string[][] = [];
      let maxCols = 0;

      for (const rawRow of rawRows) {
        if (!Array.isArray(rawRow)) continue;
        let lastNonEmpty = -1;
        const strRow = rawRow.map((cell, idx) => {
          const val = sanitizeWinAnsiText(String(cell ?? '').trim());
          if (val.length > 0) lastNonEmpty = idx;
          return val;
        });
        if (lastNonEmpty >= 0) {
          maxCols = Math.max(maxCols, lastNonEmpty + 1);
          cleanedRows.push(strRow);
        }
      }

      if (cleanedRows.length > 0 && maxCols > 0) {
        const normalizedRows = cleanedRows.map((row) =>
          Array.from({ length: maxCols }, (_, i) => row[i] ?? '')
        );
        parsedSheets.push({ name: sheetName, rows: normalizedRows, maxCols });
      }
      if (docProfile.aggressiveCleanup) {
        delete workbook.Sheets[sheetName];
      }
    }

    if (parsedSheets.length === 0) {
      throw new Error('This spreadsheet contains no readable rows or cells.');
    }

    onProgress?.(55, 'Rendering wrapped PDF tables...');
    const landscapeThreshold = docProfile.tier === 'ultra' ? 5 : 6;
    const firstOrientation =
      parsedSheets[0].maxCols > landscapeThreshold ? 'landscape' : 'portrait';
    const doc = new jsPDF({
      orientation: firstOrientation,
      unit: 'pt',
      format: 'a4',
      compress: docProfile.tier !== 'ultra',
    });

    const isEco = docProfile.tier === 'eco';
    const isPro = docProfile.tier === 'pro';
    const isUltra = docProfile.tier === 'ultra';
    const marginH = isEco ? 24 : isUltra ? 36 : 32;

    for (let s = 0; s < parsedSheets.length; s++) {
      const sheet = parsedSheets[s];
      const orientation = sheet.maxCols > landscapeThreshold ? 'landscape' : 'portrait';
      if (s > 0) {
        doc.addPage('a4', orientation);
      }

      onProgress?.(
        Math.round(55 + (s / parsedSheets.length) * 35),
        `Formatting sheet "${sheet.name}"...`
      );

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(isEco ? 10.5 : isUltra ? 13 : 12);
      doc.setTextColor(15, 23, 42);
      const sheetLabel =
        parsedSheets.length > 1
          ? `${sanitizeWinAnsiText(baseName)} -- ${sanitizeWinAnsiText(sheet.name)}`
          : sanitizeWinAnsiText(baseName);
      doc.text(sheetLabel, marginH, isEco ? 28 : 34);

      const hasHeader = sheet.rows.length > 1;
      const baseFontSize = isEco
        ? sheet.maxCols > 8
          ? 6.5
          : 7.5
        : isUltra
          ? sheet.maxCols > 8
            ? 8.5
            : 9.5
          : isPro
            ? sheet.maxCols > 8
              ? 8
              : 9
            : sheet.maxCols > 8
              ? 7.5
              : 8.5;

      autoTable(doc, {
        startY: isEco ? 38 : 46,
        head: hasHeader ? [sheet.rows[0]] : undefined,
        body: hasHeader ? sheet.rows.slice(1) : sheet.rows,
        theme: isEco ? 'plain' : 'grid',
        styles: {
          font: 'helvetica',
          fontSize: baseFontSize,
          cellPadding: isEco ? 3 : isUltra ? 6 : isPro ? 5.5 : 4.5,
          overflow: 'linebreak',
          valign: 'middle',
          textColor: [15, 23, 42],
          lineColor: isUltra ? [148, 163, 184] : [203, 213, 225],
          lineWidth: isEco ? 0.25 : isUltra ? 0.85 : isPro ? 0.65 : 0.5,
        },
        headStyles: isEco
          ? {
              fillColor: [241, 245, 249],
              textColor: [15, 23, 42],
              fontStyle: 'bold',
            }
          : {
              fillColor: [30, 41, 59],
              textColor: [255, 255, 255],
              fontStyle: 'bold',
            },
        alternateRowStyles: isEco
          ? undefined
          : {
              fillColor: [248, 250, 252],
            },
        margin: {
          top: isEco ? 36 : 44,
          right: marginH,
          bottom: isEco ? 28 : 38,
          left: marginH,
        },
        rowPageBreak: 'avoid',
      });
      await yieldToMain();
    }

    if (isPro || isUltra) {
      const totalPages = doc.getNumberOfPages();
      for (let p = 1; p <= totalPages; p++) {
        doc.setPage(p);
        const pageWidth = doc.internal.pageSize.getWidth();
        const pageHeight = doc.internal.pageSize.getHeight();
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(8);
        doc.setTextColor(100, 116, 139);
        doc.text(`Page ${p} of ${totalPages}`, pageWidth / 2, pageHeight - 16, {
          align: 'center',
        });
      }
    }

    onProgress?.(95, 'Saving PDF...');
    const pdfArrayBuffer = doc.output('arraybuffer');
    const pageCount = doc.getNumberOfPages();
    const pdfBlob = new Blob([pdfArrayBuffer], { type: 'application/pdf' });
    onProgress?.(100, 'Done');
    return {
      blob: pdfBlob,
      fileName: `${baseName}.pdf`,
      mimeType: 'application/pdf',
      pageCount,
    };
  }

  // 7. PowerPoint (.pptx) -> PDF via JSZip + native DOMParser + pdf-lib
  if (sourceFormat === 'pptx' && targetFormat === 'pdf') {
    onProgress?.(12, 'Unzipping PowerPoint (.pptx)...');
    let rawBuf: ArrayBuffer | null = await primary.arrayBuffer();
    const zip = await JSZip.loadAsync(rawBuf);
    rawBuf = null;

    const parser = new DOMParser();

    const getDirectChildrenByLocal = (parent: Element, localName: string): Element[] => {
      const out: Element[] = [];
      for (let i = 0; i < parent.children.length; i++) {
        const child = parent.children[i];
        if (child.localName === localName) out.push(child);
      }
      return out;
    };

    const getDirectChildByLocal = (parent: Element, localName: string): Element | null => {
      for (let i = 0; i < parent.children.length; i++) {
        const child = parent.children[i];
        if (child.localName === localName) return child;
      }
      return null;
    };

    const getFirstDescendantByLocal = (parent: Element, localName: string): Element | null => {
      const list = parent.getElementsByTagNameNS('*', localName);
      if (list.length > 0) return list[0];
      const fallback = parent.getElementsByTagName(localName);
      return fallback.length > 0 ? fallback[0] : null;
    };

    const getDescendantsByLocal = (parent: Element, localName: string): Element[] => {
      const nsList = parent.getElementsByTagNameNS('*', localName);
      if (nsList.length > 0) return Array.from(nsList);
      return Array.from(parent.getElementsByTagName(localName));
    };

    const readZipXml = async (path: string): Promise<XMLDocument | null> => {
      const entry = zip.file(path);
      if (!entry) return null;
      const xmlText = await entry.async('string');
      return parser.parseFromString(xmlText, 'application/xml');
    };

    const readRelsMap = async (relsPath: string, baseDir: string): Promise<Map<string, string>> => {
      const map = new Map<string, string>();
      const relDoc = await readZipXml(relsPath);
      if (!relDoc) return map;
      const relEls = getDescendantsByLocal(relDoc.documentElement, 'Relationship');
      for (const rel of relEls) {
        const id = rel.getAttribute('Id');
        const target = rel.getAttribute('Target');
        if (id && target) {
          map.set(id, resolvePptxTargetPath(baseDir, target));
        }
      }
      return map;
    };

    // 1. Read slide dimensions and ordered slide paths from ppt/presentation.xml
    const presDoc = await readZipXml('ppt/presentation.xml');
    if (!presDoc) {
      throw new Error('Invalid .pptx archive: missing ppt/presentation.xml.');
    }

    let slideWidthPt = 960; // default 16:9 (12192000 EMU)
    let slideHeightPt = 540; // default 16:9 (6858000 EMU)
    const sldSzEl = getFirstDescendantByLocal(presDoc.documentElement, 'sldSz');
    if (sldSzEl) {
      const cx = Number(sldSzEl.getAttribute('cx'));
      const cy = Number(sldSzEl.getAttribute('cy'));
      if (Number.isFinite(cx) && cx > 0 && Number.isFinite(cy) && cy > 0) {
        slideWidthPt = Math.max(200, emuToPdfPoints(cx));
        slideHeightPt = Math.max(150, emuToPdfPoints(cy));
      }
    }

    const presRels = await readRelsMap('ppt/_rels/presentation.xml.rels', 'ppt');
    const orderedSlidePaths: string[] = [];
    const sldIdEls = getDescendantsByLocal(presDoc.documentElement, 'sldId');
    for (const sldId of sldIdEls) {
      const rId =
        sldId.getAttributeNS(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          'id'
        ) ||
        sldId.getAttribute('r:id') ||
        sldId.getAttribute('id');
      if (rId && presRels.has(rId)) {
        const slidePath = presRels.get(rId)!;
        if (zip.file(slidePath) && !orderedSlidePaths.includes(slidePath)) {
          orderedSlidePaths.push(slidePath);
        }
      }
    }

    if (orderedSlidePaths.length === 0) {
      const fallbackSlides = Object.keys(zip.files)
        .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
        .sort((a, b) => {
          const na = Number(a.match(/(\d+)\.xml$/i)?.[1] ?? 0);
          const nb = Number(b.match(/(\d+)\.xml$/i)?.[1] ?? 0);
          return na - nb;
        });
      orderedSlidePaths.push(...fallbackSlides);
    }

    if (orderedSlidePaths.length === 0) {
      throw new Error('No slides were found inside this PowerPoint (.pptx) file.');
    }

    const pdfDoc = await PDFDocument.create();
    pdfDoc.setTitle(sanitizeWinAnsiText(baseName));
    const regularFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
    const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

    const wrapBoxText = (
      text: string,
      font: typeof regularFont,
      size: number,
      availWidth: number
    ): string[] => {
      const clean = sanitizeWinAnsiText(text);
      const words = clean.split(/\s+/).filter(Boolean);
      if (words.length === 0) return [];
      const lines: string[] = [];
      let current = '';
      const safeWidth = Math.max(24, availWidth);

      for (const word of words) {
        const candidate = current ? `${current} ${word}` : word;
        if (font.widthOfTextAtSize(candidate, size) <= safeWidth) {
          current = candidate;
        } else {
          if (current) lines.push(current);
          if (font.widthOfTextAtSize(word, size) <= safeWidth) {
            current = word;
          } else {
            let slice = '';
            for (const ch of word) {
              if (font.widthOfTextAtSize(slice + ch, size) > safeWidth) {
                if (slice) lines.push(slice);
                slice = ch;
              } else {
                slice += ch;
              }
            }
            current = slice;
          }
        }
      }
      if (current) lines.push(current);
      return lines;
    };

    const embedSlideMedia = async (mediaPath: string) => {
      if (docProfile.skipGraphics) return null;
      const entry = zip.file(mediaPath);
      if (!entry) return null;
      let mediaBytes: Uint8Array | null = await entry.async('uint8array');
      const lower = mediaPath.toLowerCase();

      try {
        if (lower.endsWith('.png')) {
          return await pdfDoc.embedPng(mediaBytes);
        }
        if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) {
          return await pdfDoc.embedJpg(mediaBytes);
        }

        // Convert WebP / GIF / BMP / SVG via temporary Canvas + Object URL
        const mimeGuess = lower.endsWith('.svg')
          ? 'image/svg+xml'
          : lower.endsWith('.webp')
            ? 'image/webp'
            : lower.endsWith('.gif')
              ? 'image/gif'
              : 'image/png';
        const blob = new Blob([mediaBytes.buffer as ArrayBuffer], { type: mimeGuess });
        const url = URL.createObjectURL(blob);
        const canvas = document.createElement('canvas');
        try {
          const img = await new Promise<HTMLImageElement>((resolve, reject) => {
            const el = new Image();
            el.onload = () => resolve(el);
            el.onerror = () => reject(new Error(`Unsupported slide image: ${mediaPath}`));
            el.src = url;
          });
          const rasterScale = docProfile.highPrecisionAssets ? docProfile.scale : 1;
          canvas.width = Math.max(1, Math.round((img.naturalWidth || img.width) * rasterScale));
          canvas.height = Math.max(1, Math.round((img.naturalHeight || img.height) * rasterScale));
          const ctx = canvas.getContext('2d');
          if (!ctx) return null;
          if (docProfile.highPrecisionAssets) {
            ctx.imageSmoothingEnabled = true;
            ctx.imageSmoothingQuality = 'high';
          }
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          const pngBlob = await canvasToBlob(canvas, 'image/png');
          const pngBytes = await pngBlob.arrayBuffer();
          return await pdfDoc.embedPng(pngBytes);
        } finally {
          releaseCanvas(canvas);
          URL.revokeObjectURL(url);
        }
      } catch {
        return null;
      } finally {
        mediaBytes = null;
      }
    };

    interface SlideBox {
      x: number;
      y: number;
      w: number;
      h: number;
    }

    const parseXfrm = (
      spPr: Element | null,
      offsetX = 0,
      offsetY = 0,
      scaleX = 1,
      scaleY = 1
    ): SlideBox | null => {
      if (!spPr) return null;
      const xfrm = getDirectChildByLocal(spPr, 'xfrm') ?? getFirstDescendantByLocal(spPr, 'xfrm');
      if (!xfrm) return null;
      const off = getDirectChildByLocal(xfrm, 'off');
      const ext = getDirectChildByLocal(xfrm, 'ext');
      if (!off || !ext) return null;
      const x = emuToPdfPoints(Number(off.getAttribute('x') ?? 0)) * scaleX + offsetX;
      const y = emuToPdfPoints(Number(off.getAttribute('y') ?? 0)) * scaleY + offsetY;
      const w = emuToPdfPoints(Number(ext.getAttribute('cx') ?? 0)) * scaleX;
      const h = emuToPdfPoints(Number(ext.getAttribute('cy') ?? 0)) * scaleY;
      if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) return null;
      return { x, y, w, h };
    };

    const getPlaceholderFallbackBox = (phType: string | null): SlideBox => {
      if (phType === 'ctrTitle') {
        return {
          x: slideWidthPt * 0.08,
          y: slideHeightPt * 0.25,
          w: slideWidthPt * 0.84,
          h: slideHeightPt * 0.26,
        };
      }
      if (phType === 'title') {
        return {
          x: slideWidthPt * 0.06,
          y: slideHeightPt * 0.06,
          w: slideWidthPt * 0.88,
          h: slideHeightPt * 0.15,
        };
      }
      if (phType === 'subTitle') {
        return {
          x: slideWidthPt * 0.12,
          y: slideHeightPt * 0.54,
          w: slideWidthPt * 0.76,
          h: slideHeightPt * 0.2,
        };
      }
      if (phType === 'ftr' || phType === 'sldNum' || phType === 'dt') {
        return {
          x: slideWidthPt * 0.06,
          y: slideHeightPt * 0.9,
          w: slideWidthPt * 0.88,
          h: slideHeightPt * 0.07,
        };
      }
      return {
        x: slideWidthPt * 0.06,
        y: slideHeightPt * 0.24,
        w: slideWidthPt * 0.88,
        h: slideHeightPt * 0.66,
      };
    };

    interface ExtractedPara {
      text: string;
      fontSize: number;
      bold: boolean;
      align: 'l' | 'ctr' | 'r';
      level: number;
      bullet: boolean;
      color: { r: number; g: number; b: number } | null;
    }

    const extractParagraphs = (
      txBody: Element,
      phType: string | null,
      defaultDarkBg: boolean
    ): ExtractedPara[] => {
      const defaultSize =
        phType === 'ctrTitle'
          ? 32
          : phType === 'title'
            ? 24
            : phType === 'subTitle'
              ? 18
              : phType === 'ftr' || phType === 'sldNum' || phType === 'dt'
                ? 10
                : 14;
      const defaultBold = phType === 'ctrTitle' || phType === 'title';

      const pEls = getDirectChildrenByLocal(txBody, 'p');
      const paras: ExtractedPara[] = [];

      for (const pEl of pEls) {
        const pPr = getDirectChildByLocal(pEl, 'pPr');
        const lvl = Number(pPr?.getAttribute('lvl') ?? 0) || 0;
        const algnRaw = pPr?.getAttribute('algn') ?? (phType === 'ctrTitle' || phType === 'subTitle' ? 'ctr' : 'l');
        const align: 'l' | 'ctr' | 'r' =
          algnRaw === 'ctr' ? 'ctr' : algnRaw === 'r' ? 'r' : 'l';

        const hasBuNone = pPr ? Boolean(getDirectChildByLocal(pPr, 'buNone')) : false;
        const hasExplicitBullet = pPr
          ? Boolean(getDirectChildByLocal(pPr, 'buChar') || getDirectChildByLocal(pPr, 'buAutoNum'))
          : false;
        const bullet =
          !hasBuNone &&
          (hasExplicitBullet ||
            (lvl > 0 && phType !== 'title' && phType !== 'ctrTitle' && phType !== 'subTitle'));

        let textBuffer = '';
        let fontSize = defaultSize;
        let bold = defaultBold;
        let textColor: { r: number; g: number; b: number } | null = null;
        let hasRunProps = false;

        for (let i = 0; i < pEl.children.length; i++) {
          const child = pEl.children[i];
          if (child.localName === 'r' || child.localName === 'fld') {
            const rPr = getDirectChildByLocal(child, 'rPr');
            if (rPr && !hasRunProps) {
              const szAttr = Number(rPr.getAttribute('sz'));
              if (Number.isFinite(szAttr) && szAttr > 0) {
                fontSize = Math.max(7, Math.min(72, szAttr / 100));
              }
              if (rPr.getAttribute('b') === '1' || rPr.getAttribute('b') === 'true') {
                bold = true;
              } else if (rPr.getAttribute('b') === '0' && !defaultBold) {
                bold = false;
              }
              const solidFill = getDirectChildByLocal(rPr, 'solidFill');
              const srgb = solidFill ? getDirectChildByLocal(solidFill, 'srgbClr') : null;
              if (srgb) {
                textColor = parseHexRgbColor(srgb.getAttribute('val') ?? '');
              }
              hasRunProps = true;
            }
            const tEl = getDirectChildByLocal(child, 't');
            if (tEl?.textContent) {
              textBuffer += tEl.textContent;
            }
          } else if (child.localName === 'br') {
            textBuffer += '\n';
          }
        }

        const cleaned = textBuffer.replace(/\r/g, '').trim();
        if (!cleaned) continue;

        if (!textColor && defaultDarkBg) {
          textColor = { r: 0.96, g: 0.97, b: 0.99 };
        }

        paras.push({
          text: cleaned,
          fontSize,
          bold,
          align,
          level: lvl,
          bullet,
          color: textColor,
        });
      }

      return paras;
    };

    const previewSnippets: string[] = [];

    for (let sIdx = 0; sIdx < orderedSlidePaths.length; sIdx++) {
      const slidePath = orderedSlidePaths[sIdx];
      onProgress?.(
        Math.round(18 + (sIdx / orderedSlidePaths.length) * 72),
        `Rendering slide ${sIdx + 1} of ${orderedSlidePaths.length}...`
      );

      const slideDoc = await readZipXml(slidePath);
      const page = pdfDoc.addPage([slideWidthPt, slideHeightPt]);

      if (!slideDoc) continue;

      const slideFileName = slidePath.split('/').pop() ?? '';
      const slideRelsPath = `ppt/slides/_rels/${slideFileName}.rels`;
      const slideRels = await readRelsMap(slideRelsPath, 'ppt/slides');

      // Slide background fill (if solid hex color present, skipped in Eco tier)
      let darkBg = false;
      if (!docProfile.skipGraphics) {
        const cSld = getFirstDescendantByLocal(slideDoc.documentElement, 'cSld');
        const bgEl = cSld ? getDirectChildByLocal(cSld, 'bg') : null;
        const bgPr = bgEl ? getDirectChildByLocal(bgEl, 'bgPr') : null;
        const bgFill = bgPr ? getDirectChildByLocal(bgPr, 'solidFill') : null;
        const bgSrgb = bgFill ? getDirectChildByLocal(bgFill, 'srgbClr') : null;
        const bgRgb = bgSrgb ? parseHexRgbColor(bgSrgb.getAttribute('val') ?? '') : null;

        if (bgRgb) {
          page.drawRectangle({
            x: 0,
            y: 0,
            width: slideWidthPt,
            height: slideHeightPt,
            color: rgb(bgRgb.r, bgRgb.g, bgRgb.b),
          });
          const luminance = 0.299 * bgRgb.r + 0.587 * bgRgb.g + 0.114 * bgRgb.b;
          darkBg = luminance < 0.45;
        } else {
          page.drawRectangle({
            x: 0,
            y: 0,
            width: slideWidthPt,
            height: slideHeightPt,
            color: rgb(1, 1, 1),
          });
        }
      } else {
        page.drawRectangle({
          x: 0,
          y: 0,
          width: slideWidthPt,
          height: slideHeightPt,
          color: rgb(1, 1, 1),
        });
      }

      const spTree = getFirstDescendantByLocal(slideDoc.documentElement, 'spTree');
      if (!spTree) continue;

      const renderNode = async (
        node: Element,
        offsetX: number,
        offsetY: number,
        scaleX: number,
        scaleY: number
      ): Promise<void> => {
        if (node.localName === 'grpSp') {
          const grpPr = getDirectChildByLocal(node, 'grpSpPr');
          const grpXfrm = grpPr ? getDirectChildByLocal(grpPr, 'xfrm') : null;
          let nextOffX = offsetX;
          let nextOffY = offsetY;
          let nextScaleX = scaleX;
          let nextScaleY = scaleY;

          if (grpXfrm) {
            const off = getDirectChildByLocal(grpXfrm, 'off');
            const ext = getDirectChildByLocal(grpXfrm, 'ext');
            const chOff = getDirectChildByLocal(grpXfrm, 'chOff');
            const chExt = getDirectChildByLocal(grpXfrm, 'chExt');
            if (off && ext && chOff && chExt) {
              const gx = emuToPdfPoints(Number(off.getAttribute('x') ?? 0)) * scaleX + offsetX;
              const gy = emuToPdfPoints(Number(off.getAttribute('y') ?? 0)) * scaleY + offsetY;
              const gw = emuToPdfPoints(Number(ext.getAttribute('cx') ?? 0)) * scaleX;
              const gh = emuToPdfPoints(Number(ext.getAttribute('cy') ?? 0)) * scaleY;
              const cx = emuToPdfPoints(Number(chOff.getAttribute('x') ?? 0));
              const cy = emuToPdfPoints(Number(chOff.getAttribute('y') ?? 0));
              const cw = emuToPdfPoints(Number(chExt.getAttribute('cx') ?? 0));
              const ch = emuToPdfPoints(Number(chExt.getAttribute('cy') ?? 0));
              if (cw > 0 && ch > 0 && gw > 0 && gh > 0) {
                nextScaleX = gw / cw;
                nextScaleY = gh / ch;
                nextOffX = gx - cx * nextScaleX;
                nextOffY = gy - cy * nextScaleY;
              }
            }
          }

          for (let i = 0; i < node.children.length; i++) {
            await renderNode(node.children[i], nextOffX, nextOffY, nextScaleX, nextScaleY);
          }
          return;
        }

        if (node.localName === 'pic') {
          if (docProfile.skipGraphics) return;
          const spPr = getDirectChildByLocal(node, 'spPr');
          const box = parseXfrm(spPr, offsetX, offsetY, scaleX, scaleY);
          const blipFill = getDirectChildByLocal(node, 'blipFill');
          const blip = blipFill ? getDirectChildByLocal(blipFill, 'blip') : null;
          const rId =
            blip?.getAttributeNS(
              'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
              'embed'
            ) ||
            blip?.getAttribute('r:embed') ||
            blip?.getAttribute('embed');
          if (box && rId && slideRels.has(rId)) {
            const mediaPath = slideRels.get(rId)!;
            const embedded = await embedSlideMedia(mediaPath);
            if (embedded) {
              page.drawImage(embedded, {
                x: box.x,
                y: slideHeightPt - (box.y + box.h),
                width: box.w,
                height: box.h,
              });
            }
          }
          return;
        }

        if (node.localName === 'sp') {
          const spPr = getDirectChildByLocal(node, 'spPr');
          const nvSpPr = getDirectChildByLocal(node, 'nvSpPr');
          const nvPr = nvSpPr ? getDirectChildByLocal(nvSpPr, 'nvPr') : null;
          const phEl = nvPr ? getDirectChildByLocal(nvPr, 'ph') : null;
          const phType = phEl?.getAttribute('type') ?? null;

          const box =
            parseXfrm(spPr, offsetX, offsetY, scaleX, scaleY) ??
            (phType ? getPlaceholderFallbackBox(phType) : null);
          if (!box) return;

          // Optional shape background fill (skipped in Eco tier)
          if (spPr && !docProfile.skipGraphics) {
            const shapeFill = getDirectChildByLocal(spPr, 'solidFill');
            const shapeSrgb = shapeFill ? getDirectChildByLocal(shapeFill, 'srgbClr') : null;
            const shapeRgb = shapeSrgb ? parseHexRgbColor(shapeSrgb.getAttribute('val') ?? '') : null;
            if (shapeRgb) {
              page.drawRectangle({
                x: box.x,
                y: slideHeightPt - (box.y + box.h),
                width: box.w,
                height: box.h,
                color: rgb(shapeRgb.r, shapeRgb.g, shapeRgb.b),
              });
            }
          }

          const txBody = getDirectChildByLocal(node, 'txBody');
          if (!txBody) return;

          const paras = extractParagraphs(txBody, phType, darkBg);
          if (paras.length === 0) return;

          if (previewSnippets.length < 8) {
            previewSnippets.push(
              `[Slide ${sIdx + 1}] ${paras.map((p) => p.text).join(' / ').slice(0, 120)}`
            );
          }

          // Compute layout scale factor if text overflows box height
          const padX = 6;
          const padY = 6;
          const measureTotalHeight = (fontScale: number) => {
            let totalH = 0;
            for (const para of paras) {
              const size = Math.max(7, para.fontSize * fontScale);
              const lineH = size * 1.32;
              const indent = para.level * 14 + (para.bullet ? 12 : 0);
              const font = para.bold ? boldFont : regularFont;
              const availW = Math.max(24, box.w - padX * 2 - indent);
              const subLines = para.text.split('\n');
              for (const sub of subLines) {
                const wrapped = wrapBoxText(sub, font, size, availW);
                totalH += Math.max(1, wrapped.length) * lineH;
              }
              totalH += size * 0.25;
            }
            return totalH;
          };

          const availBoxH = Math.max(20, box.h - padY * 2);
          let fontScale = 1;
          const neededH = measureTotalHeight(1);
          if (neededH > availBoxH) {
            fontScale = Math.max(0.55, availBoxH / neededH);
          }

          let cursorY = slideHeightPt - box.y - padY;
          const minY = slideHeightPt - (box.y + box.h) + 2;

          for (const para of paras) {
            const size = Math.max(7, para.fontSize * fontScale);
            const lineH = size * 1.32;
            const indent = para.level * 14 + (para.bullet ? 12 : 0);
            const font = para.bold ? boldFont : regularFont;
            const availW = Math.max(24, box.w - padX * 2 - indent);
            const isLightParaColor =
              para.color !== null &&
              0.299 * para.color.r + 0.587 * para.color.g + 0.114 * para.color.b > 0.72;
            const drawColor =
              para.color && !(docProfile.skipGraphics && isLightParaColor)
                ? rgb(para.color.r, para.color.g, para.color.b)
                : rgb(0.08, 0.1, 0.14);

            const subLines = para.text.split('\n');
            let drawnBullet = false;

            for (const sub of subLines) {
              const wrapped = wrapBoxText(sub, font, size, availW);
              for (const line of wrapped) {
                if (cursorY - size < minY) break;
                const drawY = cursorY - size;
                let drawX = box.x + padX + indent;

                if (para.align === 'ctr') {
                  const textW = font.widthOfTextAtSize(line, size);
                  drawX = box.x + Math.max(padX, (box.w - textW) / 2);
                } else if (para.align === 'r') {
                  const textW = font.widthOfTextAtSize(line, size);
                  drawX = box.x + Math.max(padX, box.w - padX - textW);
                }

                if (para.bullet && !drawnBullet && para.align === 'l') {
                  page.drawCircle({
                    x: box.x + padX + para.level * 14 + 4,
                    y: drawY + size * 0.34,
                    size: Math.max(1.5, size * 0.14),
                    color: drawColor,
                  });
                  drawnBullet = true;
                }

                page.drawText(line, {
                  x: drawX,
                  y: drawY,
                  size,
                  font,
                  color: drawColor,
                });
                cursorY -= lineH;
              }
            }
            cursorY -= size * 0.25;
          }
          return;
        }

        if (node.localName === 'graphicFrame') {
          const xfrm = getFirstDescendantByLocal(node, 'xfrm');
          const off = xfrm ? getDirectChildByLocal(xfrm, 'off') : null;
          const ext = xfrm ? getDirectChildByLocal(xfrm, 'ext') : null;
          const tbl = getFirstDescendantByLocal(node, 'tbl');
          if (!tbl || !off || !ext) return;

          const box: SlideBox = {
            x: emuToPdfPoints(Number(off.getAttribute('x') ?? 0)) * scaleX + offsetX,
            y: emuToPdfPoints(Number(off.getAttribute('y') ?? 0)) * scaleY + offsetY,
            w: emuToPdfPoints(Number(ext.getAttribute('cx') ?? 0)) * scaleX,
            h: emuToPdfPoints(Number(ext.getAttribute('cy') ?? 0)) * scaleY,
          };
          if (box.w <= 0 || box.h <= 0) return;

          const trEls = getDirectChildrenByLocal(tbl, 'tr');
          if (trEls.length === 0) return;
          const numCols = Math.max(
            1,
            ...trEls.map((tr) => getDirectChildrenByLocal(tr, 'tc').length)
          );
          const colW = box.w / numCols;
          const rowH = Math.max(16, box.h / trEls.length);

          for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
            const tcEls = getDirectChildrenByLocal(trEls[rIdx], 'tc');
            const cellTopY = box.y + rIdx * rowH;
            const cellBottomPdfY = slideHeightPt - (cellTopY + rowH);
            for (let cIdx = 0; cIdx < tcEls.length; cIdx++) {
              const cellX = box.x + cIdx * colW;
              page.drawRectangle({
                x: cellX,
                y: cellBottomPdfY,
                width: colW,
                height: rowH,
                borderColor: docProfile.skipGraphics
                  ? rgb(0.84, 0.87, 0.91)
                  : rgb(0.75, 0.8, 0.86),
                borderWidth:
                  docProfile.tier === 'ultra'
                    ? 0.9
                    : docProfile.tier === 'pro'
                      ? 0.75
                      : docProfile.tier === 'eco'
                        ? 0.35
                        : 0.6,
                color: docProfile.skipGraphics
                  ? rgb(1, 1, 1)
                  : rIdx === 0
                    ? rgb(0.93, 0.95, 0.98)
                    : rgb(1, 1, 1),
              });
              const cellText = sanitizeWinAnsiText(
                getDescendantsByLocal(tcEls[cIdx], 't')
                  .map((t) => t.textContent ?? '')
                  .join(' ')
                  .replace(/\s+/g, ' ')
                  .trim()
              );
              if (cellText) {
                const font = rIdx === 0 ? boldFont : regularFont;
                const lines = wrapBoxText(cellText, font, 9.5, colW - 8);
                let ty = slideHeightPt - cellTopY - 12;
                for (const l of lines.slice(0, Math.max(1, Math.floor((rowH - 4) / 12)))) {
                  page.drawText(l, {
                    x: cellX + 4,
                    y: ty,
                    size: 9.5,
                    font,
                    color: rgb(0.08, 0.1, 0.14),
                  });
                  ty -= 12;
                }
              }
            }
          }
        }
      };

      for (let c = 0; c < spTree.children.length; c++) {
        await renderNode(spTree.children[c], 0, 0, 1, 1);
      }
      await yieldToMain();
    }

    onProgress?.(95, 'Saving PDF...');
    const pdfBytes = await pdfDoc.save({ useObjectStreams: docProfile.useObjectStreams });
    const pdfBlob = new Blob([pdfBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
    onProgress?.(100, 'Done');
    return {
      blob: pdfBlob,
      fileName: `${baseName}.pdf`,
      mimeType: 'application/pdf',
      pageCount: orderedSlidePaths.length,
      previewText: previewSnippets.join('\n').slice(0, 600) || undefined,
    };
  }

  throw new Error(`Conversion from ${sourceFormat.toUpperCase()} to ${targetFormat.toUpperCase()} is not supported.`);
}
