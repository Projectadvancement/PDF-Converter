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
  type DevicePerformance,
  type DocBlock,
  formatConvertedImageFileName,
  formatPageImageFileName,
  getPdfImageRenderScale,
  groupPdfTextItemsToLines,
  groupPdfTextItemsToTableRows,
  htmlToBlocks,
  type ImageOutputMode,
  linesToMarkdown,
  sanitizeWinAnsiText,
  type SourceFormat,
  stripExtension,
  type TargetFormat,
} from './formatters';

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

export type CompressionLevel = 'low' | 'medium' | 'high';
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

export async function compressPdfFile(
  file: File,
  level: CompressionLevel,
  onProgress?: (pct: number, msg: string) => void
): Promise<CompressionOutput> {
  const originalSize = file.size;
  const buf = await file.arrayBuffer();
  const baseName = stripExtension(file.name);

  if (level === 'low') {
    onProgress?.(35, 'Re-packing PDF streams...');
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
    onProgress?.(85, 'Compressing object streams...');
    const outBytes = await outDoc.save({ useObjectStreams: true, addDefaultPage: false });
    const blob = new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
    const compressedSize = blob.size;
    const savedBytes = originalSize - compressedSize;
    const savedPercent = originalSize > 0 ? Math.round((savedBytes / originalSize) * 100) : 0;
    onProgress?.(100, 'Done');
    return {
      blob,
      fileName: `${baseName}-compressed.pdf`,
      mimeType: 'application/pdf',
      pageCount: outDoc.getPageCount(),
      originalSize,
      compressedSize,
      savedBytes,
      savedPercent,
      note:
        savedBytes <= 0
          ? 'This PDF is already tightly packed losslessly. Try Medium or High compression for stronger size reduction.'
          : undefined,
    };
  }

  const scale = level === 'medium' ? 1.25 : 0.95;
  const quality = level === 'medium' ? 0.68 : 0.45;
  const pdfJsDoc = await loadPdfJsDocument(buf);
  const total = pdfJsDoc.numPages;
  const outDoc = await PDFDocument.create();

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(
        Math.round(10 + ((i - 1) / total) * 80),
        `Compressing page ${i} of ${total}...`
      );
      const page = await pdfJsDoc.getPage(i);
      const origViewport = page.getViewport({ scale: 1 });
      const renderViewport = page.getViewport({ scale });

      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round(renderViewport.width));
      canvas.height = Math.max(1, Math.round(renderViewport.height));
      const ctx = canvas.getContext('2d', { alpha: false });
      if (!ctx) throw new Error('Canvas 2D context unavailable.');

      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);

      await page.render({ canvas, canvasContext: ctx, viewport: renderViewport }).promise;
      const jpgBlob = await canvasToBlob(canvas, 'image/jpeg', quality);
      const jpgBytes = await jpgBlob.arrayBuffer();

      const embedded = await outDoc.embedJpg(jpgBytes);
      const outPage = outDoc.addPage([origViewport.width, origViewport.height]);
      outPage.drawImage(embedded, {
        x: 0,
        y: 0,
        width: origViewport.width,
        height: origViewport.height,
      });

      releaseCanvas(canvas);
      page.cleanup();
      await yieldToMain();
    }
  } finally {
    await closePdfJsDocument(pdfJsDoc);
  }

  onProgress?.(94, 'Writing compressed PDF...');
  const outBytes = await outDoc.save({ useObjectStreams: true });
  const blob = new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
  const compressedSize = blob.size;
  const savedBytes = originalSize - compressedSize;
  const savedPercent = originalSize > 0 ? Math.round((savedBytes / originalSize) * 100) : 0;
  onProgress?.(100, 'Done');

  return {
    blob,
    fileName: `${baseName}-compressed.pdf`,
    mimeType: 'application/pdf',
    pageCount: total,
    originalSize,
    compressedSize,
    savedBytes,
    savedPercent,
    note:
      savedBytes <= 0
        ? 'The source PDF already uses minimal raster size. Try High compression or keep the original.'
        : undefined,
  };
}

async function extractPdfStructuredPages(
  file: File,
  onProgress?: (pct: number, msg: string) => void
): Promise<string[][]> {
  const buf = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf);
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
  onProgress?: (pct: number, msg: string) => void
): Promise<{ rows: (string | number)[][]; pageCount: number }> {
  const buf = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf);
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
  onProgress?: (pct: number, msg: string) => void
): Promise<{ blob: Blob; pageCount: number }> {
  const pdfDoc = await PDFDocument.create();
  if (title) pdfDoc.setTitle(sanitizeWinAnsiText(title));
  const regularFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const monoFont = await pdfDoc.embedFont(StandardFonts.Courier);

  const [pageW, pageH] = PageSizes.A4;
  const marginX = 54;
  const marginTop = 58;
  const marginBottom = 56;
  const maxWidth = pageW - marginX * 2;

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
      const size = 20;
      const lineHeight = 27;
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
      const size = 15;
      const lineHeight = 21;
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
      const lineHeight = 18;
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
      const size = 11;
      const lineHeight = 16.5;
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
            color: rgb(0.88, 0.11, 0.28),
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
      const lineHeight = 14;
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
      const size = 11;
      const lineHeight = 16.5;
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

  onProgress?.(94, 'Finalizing PDF...');
  const bytes = await pdfDoc.save({ useObjectStreams: true });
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

async function blocksToDocxBlob(blocks: DocBlock[]): Promise<Blob> {
  const children = blocks.map((block) => {
    if (block.type === 'h1') {
      return new Paragraph({
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 240, after: 120 },
        children: [new TextRun({ text: block.text, bold: true, size: 32 })],
      });
    }
    if (block.type === 'h2') {
      return new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 200, after: 100 },
        children: [new TextRun({ text: block.text, bold: true, size: 26 })],
      });
    }
    if (block.type === 'h3') {
      return new Paragraph({
        heading: HeadingLevel.HEADING_3,
        spacing: { before: 160, after: 80 },
        children: [new TextRun({ text: block.text, bold: true, size: 22 })],
      });
    }
    if (block.type === 'li') {
      return new Paragraph({
        bullet: { level: 0 },
        spacing: { after: 80 },
        children: [new TextRun({ text: block.text, size: 22 })],
      });
    }
    if (block.type === 'code') {
      return new Paragraph({
        spacing: { before: 100, after: 120 },
        children: [new TextRun({ text: block.text, font: 'Courier New', size: 20 })],
      });
    }
    return new Paragraph({
      spacing: { after: 140 },
      children: [new TextRun({ text: block.text, size: 22 })],
    });
  });

  const doc = new Document({
    sections: [
      {
        children:
          children.length > 0
            ? children
            : [new Paragraph({ children: [new TextRun('')] })],
      },
    ],
  });
  return Packer.toBlob(doc);
}

async function imageFileToCompatibleBytes(
  file: File
): Promise<{ type: 'png' | 'jpg'; bytes: ArrayBuffer; width: number; height: number }> {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error(`Could not decode image: ${file.name}`));
      el.src = url;
    });

    const width = img.naturalWidth || img.width;
    const height = img.naturalHeight || img.height;
    const lower = file.name.toLowerCase();

    if (lower.endsWith('.jpg') || lower.endsWith('.jpeg') || file.type === 'image/jpeg') {
      return { type: 'jpg', bytes: await file.arrayBuffer(), width, height };
    }
    if (lower.endsWith('.png') || file.type === 'image/png') {
      return { type: 'png', bytes: await file.arrayBuffer(), width, height };
    }

    // Convert WebP or other raster formats via Canvas to PNG
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Canvas unavailable.');
    ctx.drawImage(img, 0, 0);
    const pngBlob = await canvasToBlob(canvas, 'image/png');
    releaseCanvas(canvas);
    return { type: 'png', bytes: await pngBlob.arrayBuffer(), width, height };
  } finally {
    URL.revokeObjectURL(url);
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
      const decoded = await imageFileToCompatibleBytes(imgFile);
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
        const margin = 36;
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
    const pdfBytes = await pdfDoc.save({ useObjectStreams: true });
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
    const quality = targetFormat === 'jpg' ? options.imageQuality ?? 0.92 : undefined;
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

        const width = Math.max(1, img.naturalWidth || img.width);
        const height = Math.max(1, img.naturalHeight || img.height);
        canvas.width = width;
        canvas.height = height;

        if (targetFormat === 'jpg') {
          const ctx = canvas.getContext('2d', { alpha: false });
          if (!ctx) throw new Error('Canvas unavailable.');
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
        } else {
          const ctx = canvas.getContext('2d');
          if (!ctx) throw new Error('Canvas unavailable.');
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
      const previewUrl = URL.createObjectURL(outBlob);
      onProgress?.(100, 'Done');
      return {
        blob: outBlob,
        fileName: outName,
        mimeType: mime,
        pageCount: 1,
        previewImageUrls: [previewUrl],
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
    const previewUrls: string[] = [];
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      onProgress?.(
        Math.round(10 + (i / files.length) * 80),
        `Converting image ${i + 1} of ${files.length}...`
      );
      const outBlob = await convertSingleImageViaCanvas(file);
      const outName = formatConvertedImageFileName(file.name, ext, usedNames);
      if (previewUrls.length < 4) {
        previewUrls.push(URL.createObjectURL(outBlob));
      }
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
      previewImageUrls: previewUrls,
    };
  }

  // 2. PDF -> PNG / JPG
  if (sourceFormat === 'pdf' && (targetFormat === 'png' || targetFormat === 'jpg')) {
    const buf = await primary.arrayBuffer();
    const pdfDoc = await loadPdfJsDocument(buf);
    const total = pdfDoc.numPages;
    const mime = targetFormat === 'png' ? 'image/png' : 'image/jpeg';
    const ext = targetFormat;
    const quality = targetFormat === 'jpg' ? options.imageQuality ?? 0.9 : undefined;
    const renderScale = getPdfImageRenderScale(options.performanceMode ?? 'standard');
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
        const previewUrl = URL.createObjectURL(blob);
        releaseCanvas(canvas);
        page.cleanup();
        onProgress?.(100, 'Done');
        return {
          blob,
          fileName: formatPageImageFileName(baseName, 1, 1, ext),
          mimeType: mime,
          pageCount: 1,
          previewImageUrls: [previewUrl],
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
      const previewUrls: string[] = [];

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
        if (previewUrls.length < 4) {
          previewUrls.push(URL.createObjectURL(blob));
        }
        zip.file(formatPageImageFileName(baseName, i, total, ext), blob);
        releaseCanvas(canvas);
        page.cleanup();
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
        previewImageUrls: previewUrls,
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
      const { rows, pageCount } = await extractPdfTableRows(primary, onProgress);
      if (rows.length === 0) {
        throw new Error('No tabular or text data could be extracted from this PDF.');
      }

      onProgress?.(88, 'Building Excel (.xlsx) workbook...');
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.aoa_to_sheet(rows);
      const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
      ws['!cols'] = Array.from({ length: maxCols }, (_, colIdx) => {
        let maxLen = 10;
        for (const row of rows) {
          const val = row[colIdx];
          if (val !== undefined && val !== null) {
            maxLen = Math.max(maxLen, String(val).length + 2);
          }
        }
        return { wch: Math.min(48, maxLen) };
      });

      XLSX.utils.book_append_sheet(wb, ws, 'Extracted Data');
      const outBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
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

    const pagesLines = await extractPdfStructuredPages(primary, onProgress);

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
      const md = pagesLines.map((lines) => linesToMarkdown(lines)).join('\n\n---\n\n').trim();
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
    for (const lines of pagesLines) {
      const md = linesToMarkdown(lines);
      blocks.push(...markdownToBlocks(md));
    }
    const docxBlob = await blocksToDocxBlob(blocks);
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
    const arrayBuffer = await primary.arrayBuffer();

    if (targetFormat === 'txt') {
      const result = await mammoth.extractRawText({ arrayBuffer });
      const txt = result.value.trim();
      if (!txt) {
        throw new Error('This Word document contains no readable text.');
      }
      onProgress?.(100, 'Done');
      return {
        blob: new Blob([txt], { type: 'text/plain;charset=utf-8' }),
        fileName: `${baseName}.txt`,
        mimeType: 'text/plain',
        previewText: txt.slice(0, 600),
      };
    }

    const htmlResult = await mammoth.convertToHtml({ arrayBuffer });
    const bodyHtml = htmlResult.value;

    if (targetFormat === 'html') {
      const standaloneHtml = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>${baseName}</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; line-height: 1.65; color: #0f172a; max-width: 760px; margin: 3rem auto; padding: 0 1.5rem; }
  h1, h2, h3 { line-height: 1.25; margin-top: 1.75rem; }
  table { border-collapse: collapse; width: 100%; margin: 1.5rem 0; }
  th, td { border: 1px solid #cbd5e1; padding: 0.5rem 0.75rem; text-align: left; }
  img { max-width: 100%; height: auto; }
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
      const { blob, pageCount } = await renderBlocksToPdfBlob(blocks, baseName, onProgress);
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
      const standaloneHtml = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>${baseName}</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; line-height: 1.65; color: #0f172a; max-width: 760px; margin: 3rem auto; padding: 0 1.5rem; }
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
      sourceFormat === 'md' ? markdownToBlocks(rawText) : plainTextToBlocks(rawText);

    if (targetFormat === 'pdf') {
      const { blob, pageCount } = await renderBlocksToPdfBlob(blocks, baseName, onProgress);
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
      const docxBlob = await blocksToDocxBlob(blocks);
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
    }

    if (parsedSheets.length === 0) {
      throw new Error('This spreadsheet contains no readable rows or cells.');
    }

    onProgress?.(55, 'Rendering wrapped PDF tables...');
    const firstOrientation = parsedSheets[0].maxCols > 6 ? 'landscape' : 'portrait';
    const doc = new jsPDF({
      orientation: firstOrientation,
      unit: 'pt',
      format: 'a4',
    });

    for (let s = 0; s < parsedSheets.length; s++) {
      const sheet = parsedSheets[s];
      const orientation = sheet.maxCols > 6 ? 'landscape' : 'portrait';
      if (s > 0) {
        doc.addPage('a4', orientation);
      }

      onProgress?.(
        Math.round(55 + (s / parsedSheets.length) * 35),
        `Formatting sheet "${sheet.name}"...`
      );

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(12);
      doc.setTextColor(15, 23, 42);
      const sheetLabel =
        parsedSheets.length > 1
          ? `${sanitizeWinAnsiText(baseName)} -- ${sanitizeWinAnsiText(sheet.name)}`
          : sanitizeWinAnsiText(baseName);
      doc.text(sheetLabel, 32, 34);

      const hasHeader = sheet.rows.length > 1;
      autoTable(doc, {
        startY: 46,
        head: hasHeader ? [sheet.rows[0]] : undefined,
        body: hasHeader ? sheet.rows.slice(1) : sheet.rows,
        theme: 'grid',
        styles: {
          font: 'helvetica',
          fontSize: sheet.maxCols > 8 ? 7.5 : 8.5,
          cellPadding: 4.5,
          overflow: 'linebreak',
          valign: 'middle',
          textColor: [15, 23, 42],
          lineColor: [203, 213, 225],
          lineWidth: 0.5,
        },
        headStyles: {
          fillColor: [30, 41, 59],
          textColor: [255, 255, 255],
          fontStyle: 'bold',
        },
        alternateRowStyles: {
          fillColor: [248, 250, 252],
        },
        margin: { top: 44, right: 32, bottom: 38, left: 32 },
        rowPageBreak: 'avoid',
      });
      await yieldToMain();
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

  throw new Error(`Conversion from ${sourceFormat.toUpperCase()} to ${targetFormat.toUpperCase()} is not supported.`);
}
