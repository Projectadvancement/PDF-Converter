import {
  PDFDocument,
  type PDFImage,
  PDFString,
  PageSizes,
  clip,
  concatTransformationMatrix,
  degrees,
  endPath,
  popGraphicsState,
  pushGraphicsState,
  rectangle,
  rgb,
} from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import JSZip from 'jszip';
import {
  Document,
  ExternalHyperlink,
  HeadingLevel,
  Packer,
  Paragraph,
  Table,
  TableCell as DocxTableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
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
  extractPdfTextLines,
  groupPdfTextItemsToTableRows,
  htmlToBlocks,
  imagePlaceholder,
  isCellOrigin,
  type ImageOutputMode,
  limitRenderScale,
  linesToMarkdown,
  createPdfTextCleaner,
  needsUnicodePdfFont,
  parseHexRgbColor,
  pdfLinesToBlocks,
  pdfLinesToStrings,
  type PdfTextLine,
  readTextFile,
  resolvePptxTargetPath,
  type SourceFormat,
  stripExtension,
  type TableCell,
  tableToGrid,
  turnTextUpright,
  type TargetFormat,
  type TextSpan,
} from './formatters';
import {
  type CompressionLevel,
  chooseBestCompressedCandidate,
  getCompressionPreset,
} from './compressionPresets';
import { copyPagesInto } from './copyPages';
import { renderWordToPdf } from './docxToPdf';
import { describePdfError, loadPdfForEditing } from './loadPdf';
import { openPdf } from './openPdf';
import { getPageText } from './pageText';
import { readPageRules } from './pdfTables';
import { addUnicodeFontToJsPdf, embedPdfFont } from './pdfFonts';
import {
  type DisplayWorkbook,
  readCsvForDisplay,
  readWorkbookForDisplay,
  removeHiddenRowsAndColumns,
  sheetToDisplayedRows,
  splitColumns,
} from './spreadsheetCells';
import { t } from './i18n';

export class ScannedPdfError extends Error {
  constructor(
    message = t('This PDF appears to be a scanned image with no selectable text. Text extraction requires selectable text rather than embedded page images.')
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
        else reject(new Error(t('Failed to encode canvas output.')));
      },
      mime,
      quality
    );
  });
}

async function loadPdfJsDocument(data: ArrayBuffer, fileName: string) {
  try {
    return await openPdf(new Uint8Array(data).slice()).promise;
  } catch (err) {
    throw new Error(describePdfError(err, fileName));
  }
}

function fitRenderScale(page: pdfjsLib.PDFPageProxy, scale: number): number {
  const { width, height } = page.getViewport({ scale: 1 });
  return limitRenderScale(width, height, scale);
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
  const doc = await loadPdfJsDocument(buf, file.name);
  const count = doc.numPages;
  await closePdfJsDocument(doc);
  return count;
}

export async function renderPdfThumbnails(
  file: File,
  onProgress?: (pct: number, thumb: PageThumbnail, total: number) => void
): Promise<PageThumbnail[]> {
  const buf = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf, file.name);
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
      if (!ctx) throw new Error(t('Could not initialize 2D canvas context.'));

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
    throw new Error(t('Select at least 2 PDF files to merge.'));
  }
  const merged = await PDFDocument.create();
  let totalPages = 0;

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    onProgress?.(Math.round((i / files.length) * 85), t('Reading {name}...', { name: file.name }));
    const bytes = await file.arrayBuffer();
    const src = await loadPdfForEditing(bytes, file.name);
    const copied = await copyPagesInto(merged, src);
    for (const page of copied) {
      merged.addPage(page);
      totalPages++;
    }
    await yieldToMain();
  }

  onProgress?.(94, t('Building merged PDF...'));
  const outBytes = await merged.save({ useObjectStreams: true });
  const blob = new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
  onProgress?.(100, t('Done'));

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
    throw new Error(t('Select at least one page to keep or extract.'));
  }

  onProgress?.(15, t('Loading PDF pages...'));
  const bytes = await file.arrayBuffer();
  const srcDoc = await loadPdfForEditing(bytes, file.name);
  const totalPages = srcDoc.getPageCount();
  const validPages = options.selectedPages.filter((p) => p >= 1 && p <= totalPages);

  if (validPages.length === 0) {
    throw new Error(t('No valid pages selected.'));
  }

  const baseName = stripExtension(file.name);

  if (options.mode === 'split-zip' && validPages.length > 1) {
    const zip = new JSZip();
    for (let i = 0; i < validPages.length; i++) {
      const pageNum = validPages[i];
      onProgress?.(
        Math.round(20 + (i / validPages.length) * 70),
        t('Extracting page {page}...', { page: pageNum })
      );
      const singleDoc = await PDFDocument.create();
      const [copied] = await copyPagesInto(singleDoc, srcDoc, [pageNum - 1]);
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

    onProgress?.(95, t('Packaging ZIP archive...'));
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    onProgress?.(100, t('Done'));
    return {
      blob: zipBlob,
      fileName: `${baseName}-split-pages.zip`,
      mimeType: 'application/zip',
      isZip: true,
      pageCount: validPages.length,
    };
  }

  const outDoc = await PDFDocument.create();
  const copiedPages = await copyPagesInto(
    outDoc,
    srcDoc,
    validPages.map((p) => p - 1)
  );
  for (let i = 0; i < validPages.length; i++) {
    const pageNum = validPages[i];
    onProgress?.(
      Math.round(20 + (i / validPages.length) * 70),
      t('Adding page {page}...', { page: pageNum })
    );
    const copied = copiedPages[i];
    const extraRot = options.rotations[pageNum] ?? 0;
    if (extraRot !== 0) {
      const current = copied.getRotation().angle;
      copied.setRotation(degrees((current + extraRot) % 360));
    }
    outDoc.addPage(copied);
    await yieldToMain();
  }

  onProgress?.(94, t('Saving PDF...'));
  const outBytes = await outDoc.save({ useObjectStreams: true });
  const blob = new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
  onProgress?.(100, t('Done'));

  return {
    blob,
    fileName: `${baseName}-extracted.pdf`,
    mimeType: 'application/pdf',
    pageCount: validPages.length,
  };
}

async function buildLosslessRepackedPdfBlob(buf: ArrayBuffer, fileName: string): Promise<Blob> {
  const src = await loadPdfForEditing(buf, fileName);
  src.setTitle('');
  src.setAuthor('');
  src.setSubject('');
  src.setKeywords([]);
  src.setProducer('PDF Converter');
  src.setCreator('PDF Converter');
  const outDoc = await PDFDocument.create();
  const copied = await copyPagesInto(outDoc, src);
  for (const p of copied) outDoc.addPage(p);
  const outBytes = await outDoc.save({
    useObjectStreams: true,
    addDefaultPage: false,
  });
  return new Blob([outBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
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

  const pdfJsDoc = await loadPdfJsDocument(buf, file.name);
  const total = pdfJsDoc.numPages;
  const outDoc = await PDFDocument.create();
  let hasText = false;

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(
        Math.round(10 + ((i - 1) / total) * 78),
        t('Compressing page {page} of {total} (~{dpi} DPI)...', { page: i, total, dpi: preset.dpi })
      );
      const page = await pdfJsDoc.getPage(i);
      const canvas = document.createElement('canvas');
      try {
        const origViewport = page.getViewport({ scale: 1 });
        const renderViewport = page.getViewport({ scale: fitRenderScale(page, preset.scale) });

        canvas.width = Math.max(1, Math.round(renderViewport.width));
        canvas.height = Math.max(1, Math.round(renderViewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error(t('Canvas 2D context unavailable.'));

        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        await page.render({ canvas, canvasContext: ctx, viewport: renderViewport }).promise;
        const jpgBlob = await canvasToBlob(canvas, 'image/jpeg', preset.jpegQuality);
        const jpgBytes = await jpgBlob.arrayBuffer();

        hasText ||= (await page.getTextContent()).items.some(
          (item) => 'str' in item && item.str.trim() !== ''
        );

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

  onProgress?.(91, t('Writing compressed PDF...'));
  const outBytes = await outDoc.save({ useObjectStreams: true });
  const rasterBlob = new Blob([outBytes.buffer as ArrayBuffer], {
    type: 'application/pdf',
  });

  onProgress?.(96, t('Applying lossless size safeguard...'));
  // A locked file cannot be re-packed; the picture version or the original is used instead.
  const repacked = await buildLosslessRepackedPdfBlob(buf, file.name).catch(() => null);
  buf = null;

  const decision = chooseBestCompressedCandidate({
    originalSize,
    rasterSize: rasterBlob.size,
    repackedSize: repacked?.size ?? Infinity,
  });
  const finalBlob =
    decision.kind === 'raster'
      ? rasterBlob
      : decision.kind === 'repacked' && repacked
        ? repacked
        : file.slice(0, originalSize, 'application/pdf');

  onProgress?.(100, t('Done'));

  return {
    blob: finalBlob,
    fileName: `${baseName}-compressed.pdf`,
    mimeType: 'application/pdf',
    pageCount: total,
    originalSize,
    compressedSize: finalBlob.size,
    savedBytes: decision.savedBytes,
    savedPercent: decision.savedPercent,
    note:
      decision.kind === 'raster'
        ? hasText
          ? t('Pages were saved as pictures to make the file smaller, so text can no longer be selected or searched. Keep your original if you need that.')
          : undefined
        : decision.savedBytes > 0
          ? t('Preserved original crisp text and vector graphics with lossless re-packing (saving pages as pictures would have made a larger file).')
          : t('Preserved your original PDF size — this file is already tightly packed and cannot be made smaller without inflating size.'),
  };
}

async function extractPdfStructuredPages(
  file: File,
  onProgress?: (pct: number, msg: string) => void,
  profile: DocumentTierProfile = getDocumentTierProfile('standard'),
  withTables = false
): Promise<PdfTextLine[][]> {
  let buf: ArrayBuffer | null = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf, file.name);
  buf = null;
  const total = pdfDoc.numPages;
  const pagesLines: PdfTextLine[][] = [];
  let totalCharCount = 0;

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(
        Math.round(10 + (i / total) * 75),
        t('Extracting text from page {page} of {total}...', { page: i, total })
      );
      const page = await pdfDoc.getPage(i);
      const texts = await getPageText(page);
      const coords = texts.map((item) => ({
        str: item.str,
        x: item.transform?.[4] ?? 0,
        y: item.transform?.[5] ?? 0,
        height: Math.abs(item.height || item.transform?.[0] || 11),
        width: item.width ?? 0,
      }));

      const directions = texts.map((item) => item.transform);
      const upright = turnTextUpright(coords, directions, page.view);
      const rules = withTables
        ? readPageRules(
            await page.getOperatorList(),
            pdfjsLib.OPS as Record<string, number>,
            upright.matrix
          )
        : undefined;
      const lines = extractPdfTextLines(upright.items, upright.pageBox, rules);
      for (const l of lines) {
        totalCharCount += l.text.replace(/\s+/g, '').length;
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
      t('This PDF appears to be a scanned image with no selectable text. Try converting it to PNG/JPG images instead, or run OCR first.')
    );
  }

  return pagesLines;
}

/** Says when part of a PDF had nothing to convert, so that a missing page is not a surprise. */
function describeEmptyPages(empty: number, total: number): string | undefined {
  if (empty === 0) return undefined;
  return t(
    empty === 1
      ? '{n} of {total} pages has no selectable text (scanned or blank), so nothing from it is in this file.'
      : '{n} of {total} pages have no selectable text (scanned or blank), so nothing from them is in this file.',
    { n: empty, total }
  );
}

async function extractPdfTableRows(
  file: File,
  onProgress?: (pct: number, msg: string) => void,
  profile: DocumentTierProfile = getDocumentTierProfile('standard')
): Promise<{ rows: (string | number)[][]; pageCount: number; note?: string }> {
  let buf: ArrayBuffer | null = await file.arrayBuffer();
  const pdfDoc = await loadPdfJsDocument(buf, file.name);
  buf = null;
  const total = pdfDoc.numPages;
  const allRows: (string | number)[][] = [];
  let emptyPages = 0;
  let totalCharCount = 0;

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(
        Math.round(10 + ((i - 1) / Math.max(1, total)) * 70),
        t('Extracting table data from page {page} of {total}...', { page: i, total })
      );
      const page = await pdfDoc.getPage(i);
      const texts = await getPageText(page);
      const coords = texts.map((item) => ({
        str: item.str,
        x: item.transform?.[4] ?? 0,
        y: item.transform?.[5] ?? 0,
        height: Math.abs(item.height || item.transform?.[0] || 11),
        width: item.width ?? 0,
      }));

      const directions = texts.map((item) => item.transform);
      const pageRows = groupPdfTextItemsToTableRows(
        turnTextUpright(coords, directions, page.view).items
      );
      if (pageRows.length === 0) emptyPages++;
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
      t('This PDF appears to be a scanned image with no selectable text. Table extraction to Excel requires selectable text rather than embedded page images.')
    );
  }

  return { rows: allRows, pageCount: total, note: describeEmptyPages(emptyPages, total) };
}

async function renderBlocksToPdfBlob(
  blocks: DocBlock[],
  title: string,
  onProgress?: (pct: number, msg: string) => void,
  profile: DocumentTierProfile = getDocumentTierProfile('standard')
): Promise<{ blob: Blob; pageCount: number; note?: string }> {
  const pdfDoc = await PDFDocument.create();
  if (title) pdfDoc.setTitle(title);
  const unicode = blocks.some((block) => needsUnicodePdfFont(block.text));
  const { cleanText, lostLettersNote } = createPdfTextCleaner(unicode);
  const regularFont = await embedPdfFont(pdfDoc, 'regular', unicode);
  const boldFont = await embedPdfFont(pdfDoc, 'bold', unicode);
  const monoFont = await embedPdfFont(pdfDoc, 'mono', unicode);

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

  const inkColor = rgb(0.16, 0.2, 0.25);
  const linkColor = rgb(0.11, 0.31, 0.72);

  interface TextRunLayout {
    text: string;
    width: number;
    font: typeof regularFont;
    italic: boolean;
    link?: string;
  }

  /** Breaks styled text into lines that fit `availWidth`. */
  const layoutText = (
    spans: TextSpan[],
    size: number,
    availWidth: number,
    allBold = false
  ): TextRunLayout[][] => {
    const lines: TextRunLayout[][] = [[]];
    let lineWidth = 0;
    let word: TextRunLayout[] = [];
    let space: TextRunLayout | null = null;

    const makeRun = (text: string, span: TextSpan): TextRunLayout => {
      const font = span.code ? monoFont : allBold || span.bold ? boldFont : regularFont;
      const clean = cleanText(text);
      return {
        text: clean,
        width: font.widthOfTextAtSize(clean, size),
        font,
        italic: !!span.italic,
        link: span.link,
      };
    };
    const append = (run: TextRunLayout) => {
      const line = lines[lines.length - 1];
      const last = line[line.length - 1];
      lineWidth += run.width;
      if (last && last.font === run.font && last.italic === run.italic && last.link === run.link) {
        last.text += run.text;
        last.width += run.width;
      } else {
        line.push({ ...run });
      }
    };
    const newLine = () => {
      lines.push([]);
      lineWidth = 0;
      space = null;
    };
    const endWord = () => {
      if (word.length === 0) return;
      const wordWidth = word.reduce((sum, run) => sum + run.width, 0);
      if (lineWidth > 0 && lineWidth + (space?.width ?? 0) + wordWidth > availWidth) newLine();
      if (space && lineWidth > 0) append(space);
      space = null;
      for (const run of word) {
        if (wordWidth <= availWidth) {
          append(run);
          continue;
        }
        // Break a very long unspaced token
        for (const ch of run.text) {
          const width = run.font.widthOfTextAtSize(ch, size);
          if (lineWidth > 0 && lineWidth + width > availWidth) newLine();
          append({ ...run, text: ch, width });
        }
      }
      word = [];
    };

    for (const span of spans) {
      for (const part of span.text.split(/(\s+)/)) {
        if (!part) continue;
        if (part.trim()) {
          word.push(makeRun(part, span));
          continue;
        }
        endWord();
        const breaks = part.split('\n').length - 1;
        if (breaks === 0) space = makeRun(' ', span);
        for (let i = 0; i < breaks; i++) newLine();
      }
    }
    endWord();
    return lines;
  };

  const drawTextLine = (
    line: TextRunLayout[],
    x: number,
    baseline: number,
    size: number,
    color: ReturnType<typeof rgb>
  ) => {
    for (const run of line) {
      page.drawText(run.text, {
        x,
        y: baseline,
        size,
        font: run.font,
        color: run.link ? linkColor : color,
        // Slants the upright font, which avoids embedding separate italic fonts.
        ...(run.italic ? { ySkew: degrees(12) } : {}),
      });
      if (run.link) {
        const annotation = pdfDoc.context.register(
          pdfDoc.context.obj({
            Type: 'Annot',
            Subtype: 'Link',
            Rect: [x, baseline - size * 0.25, x + run.width, baseline + size * 0.85],
            Border: [0, 0, 0],
            A: { Type: 'Action', S: 'URI', URI: PDFString.of(new URL(run.link).href.replace(/[()\\]/g, '\\$&')) },
          })
        );
        page.node.addAnnot(annotation);
      }
      x += run.width;
    }
  };

  const drawTable = (rows: TableCell[][]) => {
    const grid = tableToGrid(rows);
    const columns = grid[0]?.length ?? 0;
    if (columns === 0) return;
    const pad = 5;
    const borderColor = rgb(0.75, 0.79, 0.84);
    let size = profile.tier === 'eco' ? 9.5 : 10;

    // Column widths: natural width when it fits, otherwise shared out above each longest word.
    const longestWord = new Array<number>(columns).fill(0);
    const natural = new Array<number>(columns).fill(0);
    const widest = (lines: TextRunLayout[][]) =>
      Math.max(0, ...lines.map((line) => line.reduce((sum, run) => sum + run.width, 0)));
    const measure = (cell: TableCell, width: number) =>
      widest(layoutText(cell.spans, size, width, cell.header));
    grid.forEach((row, r) =>
      row.forEach((cell, c) => {
        if (!cell || !isCellOrigin(grid, r, c)) return;
        const wordWidth = Math.max(
          0,
          ...cell.spans.flatMap((span) =>
            span.text.split(/\s+/).map((text) => measure({ ...cell, spans: [{ ...span, text }] }, Infinity))
          )
        );
        const fullWidth = measure(cell, Infinity);
        for (let i = c; i < c + cell.colSpan; i++) {
          longestWord[i] = Math.max(longestWord[i], wordWidth / cell.colSpan);
          natural[i] = Math.max(natural[i], fullWidth / cell.colSpan);
        }
      })
    );
    const sum = (values: number[]) => values.reduce((a, b) => a + b, 0);
    const room = maxWidth - columns * pad * 2;
    if (sum(longestWord) > room) {
      const shrink = Math.max(0.6, room / sum(longestWord));
      size *= shrink;
      for (let c = 0; c < columns; c++) {
        longestWord[c] *= shrink;
        natural[c] *= shrink;
      }
    }
    let widths = natural;
    if (sum(natural) > room) {
      const spare = room - sum(longestWord);
      const wanted = sum(natural) - sum(longestWord);
      widths =
        spare >= 0
          ? longestWord.map((w, c) => w + (wanted > 0 ? (spare * (natural[c] - w)) / wanted : 0))
          : longestWord.map((w) => (w * room) / sum(longestWord));
    }
    const columnX = [marginX];
    // The hair of slack stops rounding from wrapping text that fits exactly.
    for (const width of widths) columnX.push(columnX[columnX.length - 1] + Math.max(4, width) + pad * 2 + 0.1);

    const lineHeight = size * 1.35 * lhScale;
    const pageTop = pageH - marginTop + 8;
    let top = y + 8;
    const nextPage = () => {
      page = pdfDoc.addPage(PageSizes.A4);
      top = pageTop;
    };

    grid.forEach((row, r) => {
      const cells = row.flatMap((cell, c) => {
        if (!cell || !isCellOrigin(grid, r, c)) return [];
        const x = columnX[c];
        const width = columnX[c + cell.colSpan] - x;
        return [
          { cell, x, width, lines: layoutText(cell.spans, size, width - pad * 2, cell.header) },
        ];
      });
      const totalLines = Math.max(1, ...cells.map((cell) => cell.lines.length));
      const fitsOnePage = totalLines * lineHeight + pad * 2 <= pageTop - marginBottom;

      for (let done = 0; done < totalLines; ) {
        const roomForLines = Math.floor((top - marginBottom - pad * 2) / lineHeight);
        if (roomForLines < 1 || (fitsOnePage && roomForLines < totalLines)) {
          nextPage();
          continue;
        }
        const count = Math.min(roomForLines, totalLines - done);
        const bottom = top - count * lineHeight - pad * 2;
        const isPageTop = top === pageTop;

        for (const { cell, x, width, lines } of cells) {
          if (cell.header && !profile.skipGraphics) {
            page.drawRectangle({
              x,
              y: bottom,
              width,
              height: top - bottom,
              color: rgb(0.945, 0.961, 0.976),
            });
          }
          lines.slice(done, done + count).forEach((line, i) => {
            drawTextLine(line, x + pad, top - pad - size - i * lineHeight, size, inkColor);
          });
        }
        const drawRule = (x1: number, y1: number, x2: number, y2: number) =>
          page.drawLine({
            start: { x: x1, y: y1 },
            end: { x: x2, y: y2 },
            thickness: 0.6,
            color: borderColor,
          });
        row.forEach((cell, c) => {
          const [x1, x2] = [columnX[c], columnX[c + 1]];
          if (c === 0 || row[c - 1] !== cell) drawRule(x1, top, x1, bottom);
          if (c === columns - 1) drawRule(x2, top, x2, bottom);
          if (r === 0 || isPageTop) drawRule(x1, top, x2, top);
          const continues = done + count < totalLines;
          if (continues || !cell || grid[r + 1]?.[c] !== cell) drawRule(x1, bottom, x2, bottom);
        });
        top = bottom;
        done += count;
      }
    });
    y = top - 20;
  };

  const embeddedImages = new Map<string, PDFImage | null>();
  let missingImages = 0;

  const embedImage = async (src: string): Promise<PDFImage | null> => {
    // Only pictures stored in the document itself: conversion never goes online.
    if (!/^data:image\//i.test(src)) return null;
    try {
      const blob = await (await fetch(src)).blob();
      try {
        if (blob.type === 'image/png') return await pdfDoc.embedPng(await blob.arrayBuffer());
        if (blob.type === 'image/jpeg') return await pdfDoc.embedJpg(await blob.arrayBuffer());
      } catch {
        // Fall through and let the browser decode it instead
      }
      const file = new File([blob], 'image', { type: blob.type });
      const decoded = await imageFileToCompatibleBytes(file, profile);
      return decoded.type === 'jpg'
        ? await pdfDoc.embedJpg(decoded.bytes)
        : await pdfDoc.embedPng(decoded.bytes);
    } catch {
      return null;
    }
  };

  const drawImageBlock = async (block: DocBlock) => {
    const src = block.src ?? '';
    if (!embeddedImages.has(src)) {
      embeddedImages.set(src, profile.skipGraphics ? null : await embedImage(src));
    }
    const image = embeddedImages.get(src);
    if (!image) {
      missingImages += 1;
      drawParagraph([{ text: imagePlaceholder(block), italic: true }], bodyStyle);
      return;
    }
    const pageTop = pageH - marginTop + 8;
    // Pictures without a stated size are shown at 96 pixels per inch.
    const wantedWidth = block.width || image.width * 0.75;
    const width = Math.min(
      wantedWidth,
      maxWidth,
      ((pageTop - marginBottom) * image.width) / image.height
    );
    const height = (width * image.height) / image.width;
    if (y + 8 - height < marginBottom) {
      page = pdfDoc.addPage(PageSizes.A4);
      y = pageH - marginTop;
    }
    page.drawImage(image, { x: marginX, y: y + 8 - height, width, height });
    y -= height + 12;
  };

  interface ParagraphStyle {
    size: number;
    lineHeight: number;
    before: number;
    after: number;
    bold?: boolean;
    color: ReturnType<typeof rgb>;
  }

  const isUltra = profile.tier === 'ultra';
  const bodyStyle: ParagraphStyle = {
    size: profile.tier === 'eco' ? 10.5 : 11,
    lineHeight: 16.5 * lhScale,
    before: 0,
    after: 6,
    color: inkColor,
  };
  const headingStyles: Partial<Record<DocBlock['type'], ParagraphStyle>> = {
    h1: {
      size: isUltra ? 21 : 20,
      lineHeight: 27 * lhScale,
      before: 6,
      after: 6,
      bold: true,
      color: rgb(0.08, 0.1, 0.14),
    },
    h2: {
      size: isUltra ? 15.5 : 15,
      lineHeight: 21 * lhScale,
      before: 5,
      after: 4,
      bold: true,
      color: rgb(0.12, 0.15, 0.2),
    },
    h3: {
      size: 12.5,
      lineHeight: 18 * lhScale,
      before: 3,
      after: 3,
      bold: true,
      color: rgb(0.18, 0.22, 0.28),
    },
  };

  const drawParagraph = (
    spans: TextSpan[],
    style: ParagraphStyle,
    indent = 0,
    drawMarker?: () => void
  ) => {
    y -= style.before;
    layoutText(spans, style.size, maxWidth - indent, style.bold).forEach((line, i) => {
      ensureSpace(style.lineHeight);
      if (i === 0) drawMarker?.();
      drawTextLine(line, marginX + indent, y, style.size, style.color);
      y -= style.lineHeight;
    });
    y -= style.after;
  };

  const drawListItem = (block: DocBlock, spans: TextSpan[]) => {
    const { size } = bodyStyle;
    const marker = block.marker ?? '*';
    const markerX = marginX + 2 + 16 * Math.min(block.level ?? 0, 8);
    const markerWidth = boldFont.widthOfTextAtSize(cleanText(marker), size);
    const indent = markerX - marginX + Math.max(12, markerWidth + 5);
    drawParagraph(spans, { ...bodyStyle, after: 3 }, indent, () =>
      page.drawText(cleanText(marker), {
        x: markerX,
        y,
        size,
        font: boldFont,
        color: profile.skipGraphics ? inkColor : rgb(0.88, 0.11, 0.28),
      })
    );
  };

  const drawCode = (text: string) => {
    const size = 9.5;
    const lineHeight = 14 * lhScale;
    const charsPerLine = Math.floor((maxWidth - 16) / monoFont.widthOfTextAtSize('M', size));
    for (const rawLine of text.split('\n')) {
      const chars = [...cleanText(rawLine.replace(/\t/g, '    '))];
      for (let i = 0; i === 0 || i < chars.length; i += charsPerLine) {
        ensureSpace(lineHeight);
        page.drawText(chars.slice(i, i + charsPerLine).join(''), {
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
  };

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    if (i % 10 === 0) {
      onProgress?.(Math.round(35 + (i / Math.max(1, blocks.length)) * 55), t('Paginating PDF...'));
    }
    const spans = block.spans ?? [{ text: block.text }];

    if (block.type === 'table') drawTable(block.rows ?? []);
    else if (block.type === 'image') await drawImageBlock(block);
    else if (block.type === 'li') drawListItem(block, spans);
    else if (block.type === 'code') drawCode(block.text);
    else drawParagraph(spans, headingStyles[block.type] ?? bodyStyle);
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

  onProgress?.(94, t('Finalizing PDF...'));
  const bytes = await pdfDoc.save({ useObjectStreams: profile.useObjectStreams });
  return {
    blob: new Blob([bytes.buffer as ArrayBuffer], { type: 'application/pdf' }),
    pageCount: pdfDoc.getPageCount(),
    note:
      [
        missingImages > 0 &&
          t(
            profile.skipGraphics
              ? missingImages === 1
                ? '{n} image left out (Eco quality skips images).'
                : '{n} images left out (Eco quality skips images).'
              : missingImages === 1
                ? '{n} image left out: linked from elsewhere or in a format the browser cannot read.'
                : '{n} images left out: linked from elsewhere or in a format the browser cannot read.',
            { n: missingImages }
          ),
        lostLettersNote(),
      ]
        .filter(Boolean)
        .join(' ') || undefined,
  };
}

function markdownToBlocks(mdText: string): DocBlock[] {
  return htmlToBlocks(marked.parse(mdText, { async: false }));
}

function unreadableOfficeFile(fileName: string): Error {
  return new Error(
    t(
      '"{name}" could not be opened. It may be password-protected, damaged, or a different file type that was renamed.',
      { name: fileName }
    )
  );
}

/** Word and PowerPoint files are ZIP archives inside; locked, damaged and older files are not. */
async function openOfficeFile(data: ArrayBuffer, fileName: string): Promise<JSZip> {
  try {
    return await JSZip.loadAsync(data);
  } catch {
    throw unreadableOfficeFile(fileName);
  }
}

/** Adds a picture stored in an Office file to the PDF, or gives null when the browser cannot read it. */
async function embedOfficePicture(
  pdfDoc: PDFDocument,
  bytes: Uint8Array,
  path: string,
  profile: DocumentTierProfile
): Promise<PDFImage | null> {
  try {
    if (bytes[0] === 0x89 && bytes[1] === 0x50) return await pdfDoc.embedPng(bytes);
    if (bytes[0] === 0xff && bytes[1] === 0xd8) return await pdfDoc.embedJpg(bytes);
  } catch {
    // Fall through and let the browser decode it instead
  }
  try {
    const type = /\.svg$/i.test(path) ? 'image/svg+xml' : '';
    const file = new File([bytes as BlobPart], path.slice(path.lastIndexOf('/') + 1), { type });
    const decoded = await imageFileToCompatibleBytes(file, profile);
    return decoded.type === 'jpg'
      ? await pdfDoc.embedJpg(decoded.bytes)
      : await pdfDoc.embedPng(decoded.bytes);
  } catch {
    return null;
  }
}

/** Display widths (in points) of a Word document's pictures, in document order. */
async function readDocxImageWidths(docx: ArrayBuffer): Promise<number[]> {
  const zip = await JSZip.loadAsync(docx);
  const xml = (await zip.file('word/document.xml')?.async('string')) ?? '';
  return [...xml.matchAll(/<wp:(inline|anchor)\b[\s\S]*?<\/wp:\1>/g)]
    .filter(([drawing]) => drawing.includes('<a:blip'))
    .map(([drawing]) => emuToPdfPoints(Number(/<wp:extent[^>]*\bcx="(\d+)"/.exec(drawing)?.[1] ?? 0)));
}

/** Names the parts of a Word file that cannot be converted, so that they do not go missing unnoticed. */
async function describeSkippedWordParts(zip: JSZip): Promise<string | undefined> {
  const readXml = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
  const skipped: string[] = [];
  const equations = (await readXml('word/document.xml')).match(/<m:oMath[ >]/g)?.length ?? 0;
  if (equations > 0) skipped.push(t(equations === 1 ? '{n} equation' : '{n} equations', { n: equations }));
  const edges = Object.keys(zip.files).filter((path) => /^word\/(header|footer)\d*\.xml$/.test(path));
  const edgeTexts = await Promise.all(edges.map(readXml));
  if (edgeTexts.some((xml) => /<w:t[ >][^<]*[^<\s]/.test(xml.replace(/<w:t [^>]*>/g, '<w:t>')))) {
    skipped.push(t('the text in page headers and footers'));
  }
  return skipped.length > 0 ? t('Left out: {parts}.', { parts: skipped.join(t(' and ')) }) : undefined;
}

function plainTextToBlocks(txt: string): DocBlock[] {
  const blocks: DocBlock[] = [];
  for (const para of txt.split(/\r?\n\r?\n/)) {
    const cleaned = para.replace(/\r\n/g, '\n').trim();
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

  const toRuns = (spans: TextSpan[], base: { size: number; bold?: boolean; font?: string }) =>
    spans.flatMap((span) =>
      span.text.split('\n').map((text, i) => {
        const run = new TextRun({
          text,
          size: base.size,
          bold: base.bold || span.bold,
          italics: span.italic,
          font: span.code ? 'Courier New' : base.font,
          break: i > 0 ? 1 : undefined,
          style: span.link ? 'Hyperlink' : undefined,
        });
        return span.link ? new ExternalHyperlink({ link: span.link, children: [run] }) : run;
      })
    );

  const children = blocks.flatMap((block): (Paragraph | Table)[] => {
    const spans = block.spans ?? [{ text: block.text }];
    if (block.type === 'h1') {
      return [
        new Paragraph({
          heading: isEco ? undefined : HeadingLevel.HEADING_1,
          spacing: { before: isEco ? 120 : 240, after: isEco ? 60 : 120 },
          children: toRuns(spans, { bold: true, size: isUltra ? 34 : 32 }),
        }),
      ];
    }
    if (block.type === 'h2') {
      return [
        new Paragraph({
          heading: isEco ? undefined : HeadingLevel.HEADING_2,
          spacing: { before: isEco ? 100 : 200, after: isEco ? 50 : 100 },
          children: toRuns(spans, { bold: true, size: isUltra ? 28 : 26 }),
        }),
      ];
    }
    if (block.type === 'h3') {
      return [
        new Paragraph({
          heading: isEco ? undefined : HeadingLevel.HEADING_3,
          spacing: { before: isEco ? 80 : 160, after: isEco ? 40 : 80 },
          children: toRuns(spans, { bold: true, size: 22 }),
        }),
      ];
    }
    if (block.type === 'li') {
      const level = Math.min(block.level ?? 0, 8);
      // Numbers are written as text so that they always match the source.
      const label = block.marker ? `${block.marker}\t` : isEco ? '-\t' : '';
      return [
        new Paragraph({
          bullet: label ? undefined : { level },
          indent: label ? { left: 720 * (level + 1), hanging: 360 } : undefined,
          spacing: { after: isEco ? 40 : 80, ...(lineSpacing ? { line: lineSpacing } : {}) },
          children: toRuns(label ? [{ text: label }, ...spans] : spans, { size: 22 }),
        }),
      ];
    }
    if (block.type === 'code') {
      return [
        new Paragraph({
          spacing: { before: isEco ? 60 : 100, after: isEco ? 60 : 120 },
          children: toRuns(spans, { font: 'Courier New', size: 20 }),
        }),
      ];
    }
    if (block.type === 'table') {
      const rows = block.rows ?? [];
      const columns = tableToGrid(rows)[0]?.length ?? 1;
      // A4 width less the margins, in twentieths of a point.
      const tableWidth = 11906 - pageMargin * 2;
      const shares = block.columnWidths ?? new Array<number>(columns).fill(1);
      const totalShare = shares.reduce((sum, share) => sum + share, 0);
      const widths = shares.map((share) => Math.floor((share / totalShare) * tableWidth));
      return [
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          columnWidths: widths,
          rows: rows.map(
            (row) =>
              new TableRow({
                tableHeader: row.every((cell) => cell.header),
                children: row.map(
                  (cell) =>
                    new DocxTableCell({
                      columnSpan: cell.colSpan,
                      rowSpan: cell.rowSpan,
                      margins: { top: 60, bottom: 60, left: 100, right: 100 },
                      shading: cell.header && !isEco ? { fill: 'F1F5F9' } : undefined,
                      children: [
                        new Paragraph({
                          // Smaller text in wide tables, so that narrow columns do not split words.
                          children: toRuns(cell.spans, { size: columns > 6 ? 16 : 22, bold: cell.header }),
                        }),
                      ],
                    })
                ),
              })
          ),
        }),
        // Word joins two tables that have no paragraph between them.
        new Paragraph({}),
      ];
    }
    return [
      new Paragraph({
        spacing: { after: isEco ? 80 : 140, ...(lineSpacing ? { line: lineSpacing } : {}) },
        children: toRuns(
          block.type === 'image' ? [{ text: imagePlaceholder(block), italic: true }] : spans,
          { size: 22 }
        ),
      }),
    ];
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
      el.onerror = () => reject(new Error(t('Could not decode image: {name}', { name: file.name })));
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
    if (!uprightCtx) throw new Error(t('Canvas unavailable.'));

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
      if (!outCtx) throw new Error(t('Canvas unavailable.'));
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
    throw new Error(t('Choose at least one file to convert.'));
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
        t('Embedding image {n} of {total}...', { n: i + 1, total: files.length })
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

    onProgress?.(95, t('Saving PDF...'));
    const pdfBytes = await pdfDoc.save({ useObjectStreams: docProfile.useObjectStreams });
    onProgress?.(100, t('Done'));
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
          el.onerror = () => reject(new Error(t('Could not decode image: {name}', { name: file.name })));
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
          if (!ctx) throw new Error(t('Canvas unavailable.'));
          if (docProfile.highPrecisionAssets) {
            ctx.imageSmoothingEnabled = true;
            ctx.imageSmoothingQuality = 'high';
          }
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
        } else {
          const ctx = canvas.getContext('2d');
          if (!ctx) throw new Error(t('Canvas unavailable.'));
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
      onProgress?.(40, t('Converting {name} to {type}...', { name: primary.name, type: ext.toUpperCase() }));
      const outBlob = await convertSingleImageViaCanvas(primary);
      const outName = formatConvertedImageFileName(primary.name, ext, usedNames);
      onProgress?.(100, t('Done'));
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
          t('Converting image {n} of {total}...', { n: i + 1, total: files.length })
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

      onProgress?.(100, t('Done'));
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
        t('Converting image {n} of {total}...', { n: i + 1, total: files.length })
      );
      const outBlob = await convertSingleImageViaCanvas(file);
      const outName = formatConvertedImageFileName(file.name, ext, usedNames);
      zip.file(outName, outBlob);
      await yieldToMain();
    }

    onProgress?.(94, t('Packaging ZIP archive...'));
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    onProgress?.(100, t('Done'));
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
    const pdfDoc = await loadPdfJsDocument(buf, primary.name);
    buf = null;
    const total = pdfDoc.numPages;
    const mime = targetFormat === 'png' ? 'image/png' : 'image/jpeg';
    const ext = targetFormat;
    const quality = targetFormat === 'jpg' ? options.imageQuality ?? docProfile.canvasQuality : undefined;
    const renderScale = getPdfImageRenderScale(resolvedTier);
    const outputMode: ImageOutputMode = options.imageOutputMode ?? 'individual';

    try {
      if (total === 1) {
        onProgress?.(40, t('Rendering page 1...'));
        const page = await pdfDoc.getPage(1);
        const viewport = page.getViewport({ scale: fitRenderScale(page, renderScale) });
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error(t('Canvas unavailable.'));
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvas, canvasContext: ctx, viewport }).promise;
        const blob = await canvasToBlob(canvas, mime, quality);
        releaseCanvas(canvas);
        page.cleanup();
        if (docProfile.aggressiveCleanup) {
          await pdfDoc.cleanup();
        }
        onProgress?.(100, t('Done'));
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
            t('Rendering page {page} of {total}...', { page: i, total })
          );
          const page = await pdfDoc.getPage(i);
          const viewport = page.getViewport({ scale: fitRenderScale(page, renderScale) });
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.round(viewport.width));
          canvas.height = Math.max(1, Math.round(viewport.height));
          const ctx = canvas.getContext('2d', { alpha: false });
          if (!ctx) throw new Error(t('Canvas unavailable.'));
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

        onProgress?.(100, t('Done'));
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
          t('Rendering page {page} of {total}...', { page: i, total })
        );
        const page = await pdfDoc.getPage(i);
        const viewport = page.getViewport({ scale: fitRenderScale(page, renderScale) });
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const ctx = canvas.getContext('2d', { alpha: false });
        if (!ctx) throw new Error(t('Canvas unavailable.'));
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

      onProgress?.(94, t('Packaging ZIP archive...'));
      const zipBlob = await zip.generateAsync({ type: 'blob' });
      onProgress?.(100, t('Done'));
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
      const { rows, pageCount, note } = await extractPdfTableRows(primary, onProgress, docProfile);
      if (rows.length === 0) {
        throw new Error(t('No tabular or text data could be extracted from this PDF.'));
      }

      onProgress?.(88, t('Building Excel (.xlsx) workbook...'));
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

      onProgress?.(100, t('Done'));
      return {
        blob: xlsxBlob,
        fileName: `${baseName}.xlsx`,
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        pageCount,
        previewText,
        note,
      };
    }

    const pagesLines = await extractPdfStructuredPages(
      primary,
      onProgress,
      docProfile,
      targetFormat === 'docx'
    );
    const note = describeEmptyPages(
      pagesLines.filter((lines) => lines.length === 0).length,
      pagesLines.length
    );

    if (targetFormat === 'txt') {
      const txt = pagesLines.map((lines) => pdfLinesToStrings(lines).join('\n')).join('\n\n---\n\n').trim();
      onProgress?.(100, t('Done'));
      return {
        blob: new Blob([txt], { type: 'text/plain;charset=utf-8' }),
        fileName: `${baseName}.txt`,
        mimeType: 'text/plain',
        pageCount: pagesLines.length,
        note,
        previewText: txt.slice(0, 600),
      };
    }

    if (targetFormat === 'md') {
      const md = docProfile.textFirst
        ? pagesLines.map((lines) => pdfLinesToStrings(lines).join('\n')).join('\n\n---\n\n').trim()
        : pagesLines.map((lines) => linesToMarkdown(pdfLinesToStrings(lines))).join('\n\n---\n\n').trim();
      onProgress?.(100, t('Done'));
      return {
        blob: new Blob([md], { type: 'text/markdown;charset=utf-8' }),
        fileName: `${baseName}.md`,
        mimeType: 'text/markdown',
        pageCount: pagesLines.length,
        note,
        previewText: md.slice(0, 600),
      };
    }

    // PDF -> DOCX
    onProgress?.(90, t('Building Word (.docx) document...'));
    const blocks = pdfLinesToBlocks(pagesLines);
    const docxBlob = await blocksToDocxBlob(blocks, docProfile);
    onProgress?.(100, t('Done'));
    return {
      blob: docxBlob,
      fileName: `${baseName}.docx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      pageCount: pagesLines.length,
      note,
    };
  }

  // 4. DOCX -> HTML / TXT / Markdown / PDF
  if (sourceFormat === 'docx') {
    onProgress?.(25, t('Reading Word (.docx) document...'));
    let arrayBuffer: ArrayBuffer | null = await primary.arrayBuffer();
    const zip = await openOfficeFile(arrayBuffer, primary.name);

    let layoutNote: string | undefined;
    if (targetFormat === 'pdf') {
      try {
        const { blob, pageCount, note } = await renderWordToPdf(
          zip,
          baseName,
          (pdfDoc, bytes, path) => embedOfficePicture(pdfDoc, bytes, path, docProfile),
          onProgress
        );
        onProgress?.(100, t('Done'));
        return { blob, fileName: `${baseName}.pdf`, mimeType: 'application/pdf', pageCount, note };
      } catch (error) {
        // Better a plain PDF with all the text than none.
        console.error('Could not keep the layout of this Word file:', error);
        layoutNote = t('The layout of this Word file could not be kept, so the PDF has a simple layout.');
      }
    }
    const skippedNote = await describeSkippedWordParts(zip);

    if (targetFormat === 'txt' || (docProfile.textFirst && targetFormat === 'html')) {
      const result = await mammoth.extractRawText({ arrayBuffer });
      arrayBuffer = null;
      const txt = result.value.trim();
      if (!txt) {
        throw new Error(t('This Word document contains no readable text.'));
      }

      if (targetFormat === 'txt') {
        onProgress?.(100, t('Done'));
        return {
          blob: new Blob([txt], { type: 'text/plain;charset=utf-8' }),
          fileName: `${baseName}.txt`,
          mimeType: 'text/plain',
          previewText: txt.slice(0, 600),
          note: skippedNote,
        };
      }

      const bodyHtml = plainTextToBlocks(txt)
        .map((b) => `<p>${escapeHtmlText(b.text).replace(/\n/g, '<br />')}</p>`)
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
      onProgress?.(100, t('Done'));
      return {
        blob: new Blob([ecoHtml], { type: 'text/html;charset=utf-8' }),
        fileName: `${baseName}.html`,
        mimeType: 'text/html',
        previewText: txt.slice(0, 600),
        note: skippedNote,
      };
    }

    const imageWidths = targetFormat === 'pdf' ? await readDocxImageWidths(arrayBuffer) : [];
    const htmlResult = await mammoth.convertToHtml({ arrayBuffer });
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
      onProgress?.(100, t('Done'));
      return {
        blob: new Blob([standaloneHtml], { type: 'text/html;charset=utf-8' }),
        fileName: `${baseName}.html`,
        mimeType: 'text/html',
        previewText: bodyHtml.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 600),
        note: skippedNote,
      };
    }

    const blocks = htmlToBlocks(bodyHtml);
    if (blocks.length === 0) {
      throw new Error(t('This Word document contains no extractable text.'));
    }
    const images = blocks.filter((block) => block.type === 'image');
    if (images.length === imageWidths.length) {
      images.forEach((image, i) => (image.width = imageWidths[i]));
    }

    if (targetFormat === 'md') {
      const md = blocksToMarkdown(blocks);
      onProgress?.(100, t('Done'));
      return {
        blob: new Blob([md], { type: 'text/markdown;charset=utf-8' }),
        fileName: `${baseName}.md`,
        mimeType: 'text/markdown',
        previewText: md.slice(0, 600),
        note: skippedNote,
      };
    }

    if (targetFormat === 'pdf') {
      const { blob, pageCount, note } = await renderBlocksToPdfBlob(
        blocks,
        baseName,
        onProgress,
        docProfile
      );
      onProgress?.(100, t('Done'));
      return {
        blob,
        fileName: `${baseName}.pdf`,
        mimeType: 'application/pdf',
        pageCount,
        note: [layoutNote, note, skippedNote].filter(Boolean).join(' ') || undefined,
      };
    }
  }

  // 5. TXT / Markdown -> PDF / DOCX / HTML
  if (sourceFormat === 'txt' || sourceFormat === 'md') {
    onProgress?.(20, t('Reading text content...'));
    const rawText = await readTextFile(primary);
    if (!rawText.trim()) {
      throw new Error(t('The uploaded text file is empty.'));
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
      onProgress?.(100, t('Done'));
      return {
        blob: new Blob([standaloneHtml], { type: 'text/html;charset=utf-8' }),
        fileName: `${baseName}.html`,
        mimeType: 'text/html',
      };
    }

    const blocks =
      sourceFormat === 'md' ? markdownToBlocks(rawText) : plainTextToBlocks(rawText);

    if (targetFormat === 'pdf') {
      const { blob, pageCount, note } = await renderBlocksToPdfBlob(
        blocks,
        baseName,
        onProgress,
        docProfile
      );
      onProgress?.(100, t('Done'));
      return {
        blob,
        fileName: `${baseName}.pdf`,
        mimeType: 'application/pdf',
        pageCount,
        note,
      };
    }

    if (targetFormat === 'docx') {
      onProgress?.(70, t('Building Word (.docx) document...'));
      const docxBlob = await blocksToDocxBlob(blocks, docProfile);
      onProgress?.(100, t('Done'));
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
    onProgress?.(20, t('Reading spreadsheet locally...'));
    let workbook: DisplayWorkbook;
    if (sourceFormat === 'csv') {
      workbook = readCsvForDisplay(await readTextFile(primary));
    } else {
      let rawBuf: ArrayBuffer | null = await primary.arrayBuffer();
      try {
        workbook = readWorkbookForDisplay(rawBuf);
      } catch {
        throw unreadableOfficeFile(primary.name);
      }
      rawBuf = null;
    }

    interface ParsedSheet {
      name: string;
      rows: string[][];
      maxCols: number;
    }

    const parsedSheets: ParsedSheet[] = [];
    let hiddenParts = removeHiddenRowsAndColumns(workbook);
    for (const [index, sheetName] of workbook.SheetNames.entries()) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;
      if (workbook.Workbook?.Sheets?.[index]?.Hidden) {
        hiddenParts = true;
        continue;
      }
      const rawRows = sheetToDisplayedRows(sheet);

      const cleanedRows: string[][] = [];
      let maxCols = 0;

      for (const rawRow of rawRows) {
        if (!Array.isArray(rawRow)) continue;
        let lastNonEmpty = -1;
        const strRow = rawRow.map((cell, idx) => {
          const val = String(cell ?? '').trim();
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
      throw new Error(
        hiddenParts
          ? t('Everything in this spreadsheet is hidden. Unhide what you need in Excel, then try again.')
          : t('This spreadsheet contains no readable rows or cells.')
      );
    }

    onProgress?.(55, t('Rendering wrapped PDF tables...'));
    const landscapeThreshold = docProfile.tier === 'ultra' ? 5 : 6;
    const firstOrientation =
      parsedSheets[0].maxCols > landscapeThreshold ? 'landscape' : 'portrait';
    const doc = new jsPDF({
      orientation: firstOrientation,
      unit: 'pt',
      format: 'a4',
      compress: docProfile.tier !== 'ultra',
    });

    const unicode = [baseName, ...parsedSheets.flatMap((sheet) => [sheet.name, ...sheet.rows.flat()])].some(
      needsUnicodePdfFont
    );
    const { cleanText, lostLettersNote } = createPdfTextCleaner(unicode);
    const fontFamily = unicode ? await addUnicodeFontToJsPdf(doc) : 'helvetica';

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
        t('Formatting sheet "{name}"...', { name: sheet.name })
      );

      const sheetLabel =
        parsedSheets.length > 1
          ? `${cleanText(baseName)} -- ${cleanText(sheet.name)}`
          : cleanText(baseName);

      const rows = sheet.rows.map((row) => row.map(cleanText));
      const hasHeader = rows.length > 1;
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

      // Room each column needs so that no word is cut, except very long ones such as web addresses.
      const cellPadding = isEco ? 3 : isUltra ? 6 : isPro ? 5.5 : 4.5;
      doc.setFont(fontFamily, 'bold');
      doc.setFontSize(baseFontSize);
      const longest = new Array<number>(sheet.maxCols).fill(0);
      const columnWidths = new Array<number>(sheet.maxCols).fill(0);
      for (const row of rows) {
        row.forEach((cell, c) => {
          for (const word of cell.split(/\s+/)) {
            // Measuring is slow, and a much shorter word is never the widest.
            if (columnWidths[c] >= 150 || word.length < longest[c] * 0.6) continue;
            longest[c] = Math.max(longest[c], word.length);
            columnWidths[c] = Math.max(columnWidths[c], Math.min(150, doc.getTextWidth(word) + 1));
          }
        });
      }
      columnWidths.forEach((width, c) => (columnWidths[c] = width + cellPadding * 2));
      const available = doc.internal.pageSize.getWidth() - marginH * 2;
      const needed = columnWidths.reduce((sum, width) => sum + width, 0);
      // Slightly smaller letters if that is enough; otherwise the columns continue on further pages.
      const shrink = needed > available && needed * 0.75 <= available ? available / needed : 1;
      const parts =
        needed * shrink > available + 0.01
          ? splitColumns(columnWidths, available).filter(
              (columns, i) => i === 0 || columns.some((c) => c > 0 && longest[c] > 0)
            )
          : [columnWidths.map((_, c) => c)];

      for (const [partIndex, columns] of parts.entries()) {
        if (partIndex > 0) doc.addPage('a4', orientation);
        doc.setFont(fontFamily, 'bold');
        doc.setFontSize(isEco ? 10.5 : isUltra ? 13 : 12);
        doc.setTextColor(15, 23, 42);
        const partLabel = parts.length > 1 ? ` (columns, part ${partIndex + 1} of ${parts.length})` : '';
        doc.text(sheetLabel + partLabel, marginH, isEco ? 28 : 34);
        const partRows = parts.length > 1 ? rows.map((row) => columns.map((c) => row[c])) : rows;
        autoTable(doc, {
          startY: isEco ? 38 : 46,
          head: hasHeader ? [partRows[0]] : undefined,
          body: hasHeader ? partRows.slice(1) : partRows,
          theme: isEco ? 'plain' : 'grid',
          styles: {
            font: fontFamily,
            fontSize: baseFontSize * shrink,
            cellPadding: cellPadding * shrink,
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
    }

    if (isPro || isUltra) {
      const totalPages = doc.getNumberOfPages();
      for (let p = 1; p <= totalPages; p++) {
        doc.setPage(p);
        const pageWidth = doc.internal.pageSize.getWidth();
        const pageHeight = doc.internal.pageSize.getHeight();
        doc.setFont(fontFamily, 'normal');
        doc.setFontSize(8);
        doc.setTextColor(100, 116, 139);
        doc.text(`Page ${p} of ${totalPages}`, pageWidth / 2, pageHeight - 16, {
          align: 'center',
        });
      }
    }

    onProgress?.(95, t('Saving PDF...'));
    const pdfArrayBuffer = doc.output('arraybuffer');
    const pageCount = doc.getNumberOfPages();
    const pdfBlob = new Blob([pdfArrayBuffer], { type: 'application/pdf' });
    onProgress?.(100, t('Done'));
    return {
      blob: pdfBlob,
      fileName: `${baseName}.pdf`,
      mimeType: 'application/pdf',
      pageCount,
      note:
        [
          workbook.emptyFormulas &&
            t(
              workbook.emptyFormulas === 1
                ? '{n} formula cell is empty in the PDF, because this file was saved without the results. Open it in Excel, save it, then convert it again.'
                : '{n} formula cells are empty in the PDF, because this file was saved without the results. Open it in Excel, save it, then convert it again.',
              { n: workbook.emptyFormulas }
            ),
          lostLettersNote(),
          workbook.hasPictures && t('Charts, pictures and text boxes in the spreadsheet were left out.'),
          hiddenParts &&
            t('Hidden sheets, rows or columns were left out, as when printing from Excel. Unhide them first if you want them in the PDF.'),
        ]
          .filter(Boolean)
          .join(' ') || undefined,
    };
  }

  // 7. PowerPoint (.pptx) -> PDF via JSZip + native DOMParser + pdf-lib
  if (sourceFormat === 'pptx' && targetFormat === 'pdf') {
    onProgress?.(12, t('Unzipping PowerPoint (.pptx)...'));
    let rawBuf: ArrayBuffer | null = await primary.arrayBuffer();
    const zip = await openOfficeFile(rawBuf, primary.name);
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

    interface PptxPart {
      root: Element | null;
      rels: Map<string, string>;
    }
    const readPart = async (path: string | undefined): Promise<PptxPart> => {
      if (!path) return { root: null, rels: new Map() };
      const dir = path.slice(0, path.lastIndexOf('/'));
      const doc = await readZipXml(path);
      return {
        root: doc?.documentElement ?? null,
        rels: await readRelsMap(`${dir}/_rels/${path.slice(dir.length + 1)}.rels`, dir),
      };
    };

    const getRelTarget = (
      el: Element | null,
      attr: string,
      rels: Map<string, string>
    ): string | undefined => {
      const id =
        el?.getAttributeNS(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          attr
        ) ||
        el?.getAttribute(`r:${attr}`) ||
        el?.getAttribute(attr);
      return id ? rels.get(id) : undefined;
    };

    const luminanceOf = (c: { r: number; g: number; b: number }) =>
      0.299 * c.r + 0.587 * c.g + 0.114 * c.b;

    // 1. Read slide dimensions and ordered slide paths from ppt/presentation.xml
    const presDoc = await readZipXml('ppt/presentation.xml');
    if (!presDoc) {
      throw new Error(t('Invalid .pptx archive: missing ppt/presentation.xml.'));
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
      throw new Error(t('No slides were found inside this PowerPoint (.pptx) file.'));
    }

    const pdfDoc = await PDFDocument.create();
    pdfDoc.setTitle(baseName);
    const slideXml = await Promise.all(
      zip
        .file(/^ppt\/(slides|slideLayouts|slideMasters|charts|diagrams)\/[^/]+\.xml$/)
        .map((entry) => entry.async('string'))
    );
    const unicode = slideXml.some(needsUnicodePdfFont);
    const { cleanText, lostLettersNote } = createPdfTextCleaner(unicode);
    const regularFont = await embedPdfFont(pdfDoc, 'regular', unicode);
    const boldFont = await embedPdfFont(pdfDoc, 'bold', unicode);

    const wrapBoxText = (
      text: string,
      font: typeof regularFont,
      size: number,
      availWidth: number
    ): string[] => {
      const clean = cleanText(text);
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
      return embedOfficePicture(pdfDoc, await entry.async('uint8array'), mediaPath, docProfile);
    };

    type SlideMedia = Awaited<ReturnType<typeof embedSlideMedia>>;
    // A logo on the slide master is embedded once, not once per slide.
    const mediaCache = new Map<string, Promise<SlideMedia>>();
    const missingPictures = new Set<string>();
    // shortcut: shapes in theme colours and lines are only counted, draw them with shapePoints from docxRead.ts
    let skippedShapes = 0;
    let hiddenSlides = 0;
    const getSlideMedia = (mediaPath: string): Promise<SlideMedia> => {
      let media = mediaCache.get(mediaPath);
      if (!media) {
        media = embedSlideMedia(mediaPath);
        mediaCache.set(mediaPath, media);
      }
      return media;
    };

    interface SlideBox {
      x: number;
      y: number;
      w: number;
      h: number;
    }

    const readBox = (
      xfrm: Element | null,
      offsetX = 0,
      offsetY = 0,
      scaleX = 1,
      scaleY = 1
    ): SlideBox | null => {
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

    const parseXfrm = (
      spPr: Element | null,
      offsetX = 0,
      offsetY = 0,
      scaleX = 1,
      scaleY = 1
    ): SlideBox | null =>
      spPr
        ? readBox(getFirstDescendantByLocal(spPr, 'xfrm'), offsetX, offsetY, scaleX, scaleY)
        : null;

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

    const getPlaceholder = (node: Element): Element | null => {
      const nv = getDirectChildByLocal(node, 'nvSpPr') ?? getDirectChildByLocal(node, 'nvPicPr');
      const nvPr = nv ? getDirectChildByLocal(nv, 'nvPr') : null;
      return nvPr ? getDirectChildByLocal(nvPr, 'ph') : null;
    };

    const partCache = new Map<string, Promise<PptxPart>>();
    const readSharedPart = (path: string | undefined): Promise<PptxPart> => {
      const key = path ?? '';
      let part = partCache.get(key);
      if (!part) {
        part = readPart(path);
        partCache.set(key, part);
      }
      return part;
    };

    const getPlaceholderShapes = (part: PptxPart): Element[] =>
      part.root ? getDescendantsByLocal(part.root, 'sp').filter(getPlaceholder) : [];

    const isTitleType = (type: string | null) => type === 'title' || type === 'ctrTitle';

    // Placeholders usually carry no position of their own: it comes from the layout, then the master.
    const getInheritedBox = (
      ph: Element,
      layoutShapes: Element[],
      masterShapes: Element[]
    ): SlideBox => {
      const type = ph.getAttribute('type');
      const idx = ph.getAttribute('idx') ?? '0';
      const typeOf = (sp: Element) => getPlaceholder(sp)!.getAttribute('type');
      const layoutShape =
        layoutShapes.find(
          (sp) =>
            (getPlaceholder(sp)!.getAttribute('idx') ?? '0') === idx &&
            isTitleType(typeOf(sp)) === isTitleType(type)
        ) ??
        layoutShapes.find(
          (sp) => typeOf(sp) === type || (isTitleType(type) && isTitleType(typeOf(sp)))
        );

      const masterType = isTitleType(type)
        ? 'title'
        : type === 'ftr' || type === 'sldNum' || type === 'dt'
          ? type
          : 'body';
      const masterShape = masterShapes.find((sp) => typeOf(sp) === masterType);

      return (
        parseXfrm(layoutShape ? getDirectChildByLocal(layoutShape, 'spPr') : null) ??
        parseXfrm(masterShape ? getDirectChildByLocal(masterShape, 'spPr') : null) ??
        getPlaceholderFallbackBox(type)
      );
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
      slideNumber: number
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
            if (child.getAttribute('type') === 'slidenum') {
              textBuffer += slideNumber;
            } else if (tEl?.textContent) {
              textBuffer += tEl.textContent;
            }
          } else if (child.localName === 'br') {
            textBuffer += '\n';
          }
        }

        const cleaned = textBuffer.replace(/\r/g, '').trim();
        if (!cleaned) continue;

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

    const joinTexts = (el: Element | null, localName: string) =>
      el
        ? getDescendantsByLocal(el, localName)
            .map((t) => t.textContent ?? '')
            .join('')
            .trim()
        : '';

    /** Reads the values a chart stores for one series or its categories, as the chart displays them. */
    const readChartPoints = (el: Element | null): Map<number, string> => {
      const points = new Map<number, string>();
      if (!el) return points;
      const format = getFirstDescendantByLocal(el, 'formatCode')?.textContent;
      const levels = getDescendantsByLocal(el, 'lvl').reverse(); // outermost category first
      for (const level of levels.length > 0 ? levels : [el]) {
        for (const pt of getDescendantsByLocal(level, 'pt')) {
          const idx = Number(pt.getAttribute('idx'));
          let text = getFirstDescendantByLocal(pt, 'v')?.textContent ?? '';
          if (format && text.trim() && Number.isFinite(Number(text))) {
            text = XLSX.utils.format_cell({ t: 'n', v: Number(text), z: format });
          }
          const outer = points.get(idx);
          points.set(idx, outer ? `${outer} / ${text}` : text);
        }
      }
      return points;
    };

    /** Turns a chart into table rows: an optional title row, a header row, then one row per point. */
    const chartToRows = (root: Element): { rows: string[][]; headerRows: number } => {
      const chart = getDirectChildByLocal(root, 'chart');
      const titleOf = (el: Element | null) => {
        const title = el ? getDirectChildByLocal(el, 'title') : null;
        return joinTexts(title, 't') || joinTexts(title, 'v');
      };
      const plotArea = chart ? getDirectChildByLocal(chart, 'plotArea') : null;
      const axisTitles = Array.from(plotArea?.children ?? [])
        .filter((el) => el.localName.endsWith('Ax'))
        .map(titleOf)
        .filter(Boolean)
        .join(' / ');

      // Only series on the chart itself: the file also lists ones the author filtered out.
      const serEls = Array.from(plotArea?.children ?? []).flatMap((el) =>
        getDirectChildrenByLocal(el, 'ser')
      );
      const series = serEls.map((ser) => {
        const tx = getDirectChildByLocal(ser, 'tx');
        return {
          name: (tx && getFirstDescendantByLocal(tx, 'v')?.textContent) || '',
          labels: readChartPoints(
            getDirectChildByLocal(ser, 'cat') ?? getDirectChildByLocal(ser, 'xVal')
          ),
          values: readChartPoints(
            getDirectChildByLocal(ser, 'val') ?? getDirectChildByLocal(ser, 'yVal')
          ),
        };
      });

      const isScatter = serEls.some((ser) => getDirectChildByLocal(ser, 'xVal'));
      let points: string[][];
      if (isScatter) {
        points = series.flatMap(({ name, labels, values }) =>
          [...values].map(([idx, y]) => [name, labels.get(idx) ?? '', y])
        );
      } else {
        const labels = series.find((ser) => ser.labels.size > 0)?.labels;
        const indexes = new Set(series.flatMap((ser) => [...(labels ?? []), ...ser.values].map(([i]) => i)));
        points = [...indexes]
          .sort((a, b) => a - b)
          .map((idx) => [labels?.get(idx) ?? '', ...series.map((ser) => ser.values.get(idx) ?? '')]);
      }

      const rows: string[][] = [];
      const title = titleOf(chart);
      if (title) rows.push([title]);
      if (points.length > 0) {
        rows.push([axisTitles, ...(isScatter ? ['X', 'Y'] : series.map((ser) => ser.name))]);
      }
      const headerRows = rows.length;
      // shortcut: at most 40 points stay legible on one slide, draw a real chart if people need them all
      const step = Math.ceil(points.length / 40);
      rows.push(...points.filter((_, i) => i % step === 0));
      if (step > 1) rows.push([`Showing 1 in every ${step} of ${points.length} points`]);
      return { rows, headerRows };
    };

    const firstSlideNumber = Number(presDoc.documentElement.getAttribute('firstSlideNum') || 1);
    const previewSnippets: string[] = [];

    for (let sIdx = 0; sIdx < orderedSlidePaths.length; sIdx++) {
      const slidePath = orderedSlidePaths[sIdx];
      onProgress?.(
        Math.round(18 + (sIdx / orderedSlidePaths.length) * 72),
        t('Rendering slide {n} of {total}...', { n: sIdx + 1, total: orderedSlidePaths.length })
      );

      const { root: slideRoot, rels: slideRels } = await readPart(slidePath);
      const page = pdfDoc.addPage([slideWidthPt, slideHeightPt]);

      if (!slideRoot) continue;
      if (/^(0|false)$/.test(slideRoot.getAttribute('show') ?? '')) hiddenSlides += 1;

      const layout = await readSharedPart(
        [...slideRels.values()].find((p) => p.includes('/slideLayouts/'))
      );
      const master = await readSharedPart(
        [...layout.rels.values()].find((p) => p.includes('/slideMasters/'))
      );
      const layoutShapes = getPlaceholderShapes(layout);
      const masterShapes = getPlaceholderShapes(master);

      // Slide background fill (if solid hex color present, skipped in Eco tier)
      let bgLuminance = 1;
      if (!docProfile.skipGraphics) {
        const cSld = getFirstDescendantByLocal(slideRoot, 'cSld');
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
          bgLuminance = luminanceOf(bgRgb);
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

      const spTree = getFirstDescendantByLocal(slideRoot, 'spTree');
      if (!spTree) continue;

      let onTemplate = true;
      // What lies under the text: fills with their brightness, pictures with null.
      const painted: { box: SlideBox; luminance: number | null }[] = [];

      const pickTextColor = (color: ExtractedPara['color'], box: SlideBox) => {
        const x = box.x + box.w / 2;
        const y = box.y + Math.min(box.h / 2, 14);
        const under = painted.findLast(
          ({ box: b }) => x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h
        );
        const luminance = under ? under.luminance : bgLuminance;
        const dark = rgb(0.08, 0.1, 0.14);
        // Theme fills are not drawn, so text made for them could be invisible on what is there instead.
        const minContrast = docProfile.skipGraphics ? 0.28 : 0.15;
        if (color && (luminance === null || Math.abs(luminanceOf(color) - luminance) >= minContrast)) {
          return rgb(color.r, color.g, color.b);
        }
        return luminance !== null && luminance < 0.45 ? rgb(0.96, 0.97, 0.99) : dark;
      };

      const drawPicture = async (
        blipFill: Element | null,
        box: SlideBox | null,
        rels: Map<string, string>
      ): Promise<void> => {
        if (docProfile.skipGraphics || !blipFill || !box) return;
        // shortcut: full-slide theme artwork is skipped, draw it once theme text colours are supported
        if (onTemplate && box.w * box.h > (slideWidthPt * slideHeightPt) / 2) return;
        const mediaPath = getRelTarget(getDirectChildByLocal(blipFill, 'blip'), 'embed', rels);
        const embedded = mediaPath ? await getSlideMedia(mediaPath) : null;
        if (!embedded) {
          if (mediaPath) missingPictures.add(mediaPath);
          return;
        }
        // Only the part that was not cropped away; the frame cuts off the rest.
        const srcRect = getDirectChildByLocal(blipFill, 'srcRect');
        const [left, top, right, bottom] = ['l', 't', 'r', 'b'].map((side) => Number(srcRect?.getAttribute(side) ?? 0) / 100000);
        const width = box.w / Math.max(0.01, 1 - left - right);
        const height = box.h / Math.max(0.01, 1 - top - bottom);
        const y = slideHeightPt - (box.y + box.h);
        page.pushOperators(pushGraphicsState(), rectangle(box.x, y, box.w, box.h), clip(), endPath());
        page.drawImage(embedded, { x: box.x - left * width, y: y - bottom * height, width, height });
        page.pushOperators(popGraphicsState());
        painted.push({ box, luminance: null });
      };

      /** Draws a shape turned or mirrored around its middle, as its settings say. */
      const drawTurned = async (spPr: Element | null, box: SlideBox | null, draw: () => Promise<void> | void) => {
        const xfrm = spPr && getDirectChildByLocal(spPr, 'xfrm');
        const angle = (-Number(xfrm?.getAttribute('rot') ?? 0) / 60000) * (Math.PI / 180);
        // Mirroring is for pictures: PowerPoint keeps text readable.
        const flips = ['flipH', 'flipV'].map((name) => blipOnly(spPr) && /^(1|true)$/.test(xfrm?.getAttribute(name) ?? ''));
        if (!box || (angle === 0 && !flips.includes(true))) return draw();
        const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
        const [sx, sy] = flips.map((flip) => (flip ? -1 : 1));
        const [x, y] = [box.x + box.w / 2, slideHeightPt - (box.y + box.h / 2)];
        page.pushOperators(
          pushGraphicsState(),
          concatTransformationMatrix(cos * sx, sin * sx, -sin * sy, cos * sy, x, y),
          concatTransformationMatrix(1, 0, 0, 1, -x, -y)
        );
        await draw();
        page.pushOperators(popGraphicsState());
      };
      const blipOnly = (spPr: Element | null) => spPr?.parentElement?.localName === 'pic';

      const drawParagraphs = (paras: ExtractedPara[], box: SlideBox) => {
        if (paras.length === 0) return;

        if (!onTemplate && previewSnippets.length < 8) {
          previewSnippets.push(
            `[Slide ${sIdx + 1}] ${paras.map((p) => p.text).join(' / ').slice(0, 120)}`
          );
        }

        // Compute layout scale factor if text overflows box height
        const padX = 6;
        const padY = 6;
        let minFontSize = 7;
        const measureTotalHeight = (fontScale: number) => {
          let totalH = 0;
          for (const para of paras) {
            const size = Math.max(minFontSize, para.fontSize * fontScale);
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
        // Text may spill out of its box, as in PowerPoint, but must never run off the slide.
        const roomToSlideEdge = Math.max(availBoxH, slideHeightPt - box.y - padY * 2);
        while (minFontSize > 1 && measureTotalHeight(fontScale) > roomToSlideEdge) {
          fontScale *= 0.9;
          minFontSize *= 0.9;
        }

        let cursorY = slideHeightPt - box.y - padY;

        for (const para of paras) {
          const size = Math.max(minFontSize, para.fontSize * fontScale);
          const lineH = size * 1.32;
          const indent = para.level * 14 + (para.bullet ? 12 : 0);
          const font = para.bold ? boldFont : regularFont;
          const availW = Math.max(24, box.w - padX * 2 - indent);
          const drawColor = pickTextColor(para.color, box);

          const subLines = para.text.split('\n');
          let drawnBullet = false;

          for (const sub of subLines) {
            const wrapped = wrapBoxText(sub, font, size, availW);
            for (const line of wrapped) {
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
      };

      const drawTable = (rows: string[][], box: SlideBox, headerRows = 1) => {
        if (rows.length === 0) return;
        const cellTexts = rows.map((row) => row.map(cleanText));
        const colW = box.w / Math.max(1, ...rows.map((row) => row.length));
        // A row with a single cell, such as a chart title, spans the table.
        const cellW = (row: string[]) => (row.length === 1 ? box.w : colW);
        const minRowH = box.h / rows.length;

        // Rows grow to hold their text; the font shrinks only if the table would leave the slide.
        let cellFontSize = 9.5;
        const measureRowHeights = () =>
          cellTexts.map((row, r) =>
            row.reduce((height, text) => {
              const font = r < headerRows ? boldFont : regularFont;
              const lineCount = wrapBoxText(text, font, cellFontSize, cellW(row) - 8).length;
              return Math.max(height, (lineCount * 1.26 + 0.63) * cellFontSize);
            }, minRowH)
          );
        const roomForTable = Math.max(box.h, slideHeightPt - box.y);
        let rowHeights = measureRowHeights();
        while (cellFontSize > 1 && rowHeights.reduce((a, b) => a + b, 0) > roomForTable) {
          cellFontSize *= 0.9;
          rowHeights = measureRowHeights();
        }

        let cellTopY = box.y;
        for (let rIdx = 0; rIdx < rows.length; rIdx++) {
          const cellBottomPdfY = slideHeightPt - (cellTopY + rowHeights[rIdx]);
          const width = cellW(cellTexts[rIdx]);
          for (let cIdx = 0; cIdx < cellTexts[rIdx].length; cIdx++) {
            const cellX = box.x + cIdx * width;
            page.drawRectangle({
              x: cellX,
              y: cellBottomPdfY,
              width,
              height: rowHeights[rIdx],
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
                : rIdx < headerRows
                  ? rgb(0.93, 0.95, 0.98)
                  : rgb(1, 1, 1),
            });
            const cellText = cellTexts[rIdx][cIdx];
            if (cellText) {
              const font = rIdx < headerRows ? boldFont : regularFont;
              const lines = wrapBoxText(cellText, font, cellFontSize, width - 8);
              let ty = slideHeightPt - cellTopY - cellFontSize * 1.26;
              for (const l of lines) {
                page.drawText(l, {
                  x: cellX + 4,
                  y: ty,
                  size: cellFontSize,
                  font,
                  color: rgb(0.08, 0.1, 0.14),
                });
                ty -= cellFontSize * 1.26;
              }
            }
          }
          cellTopY += rowHeights[rIdx];
        }
      };

      const renderNode = async (
        node: Element,
        offsetX: number,
        offsetY: number,
        scaleX: number,
        scaleY: number,
        rels: Map<string, string>
      ): Promise<void> => {
        const nvProps = node.children[0] ? getDirectChildByLocal(node.children[0], 'cNvPr') : null;
        if (nvProps?.getAttribute('hidden') === '1') return;

        if (node.localName === 'AlternateContent') {
          // The fallback of newer objects is a picture of them, which the text-only tier leaves out.
          const branches = ['Fallback', 'Choice'].map((name) => getDirectChildByLocal(node, name));
          if (docProfile.skipGraphics) branches.reverse();
          const branch = branches.find((el) => el && el.children.length > 0);
          for (const child of Array.from(branch?.children ?? [])) {
            await renderNode(child, offsetX, offsetY, scaleX, scaleY, rels);
          }
          return;
        }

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
            await renderNode(node.children[i], nextOffX, nextOffY, nextScaleX, nextScaleY, rels);
          }
          return;
        }

        if (node.localName === 'pic') {
          const spPr = getDirectChildByLocal(node, 'spPr');
          const phEl = getPlaceholder(node);
          const box =
            parseXfrm(spPr, offsetX, offsetY, scaleX, scaleY) ??
            (phEl ? getInheritedBox(phEl, layoutShapes, masterShapes) : null);
          await drawTurned(spPr, box, () => drawPicture(getDirectChildByLocal(node, 'blipFill'), box, rels));
          return;
        }

        if (node.localName === 'sp') {
          const spPr = getDirectChildByLocal(node, 'spPr');
          const phEl = getPlaceholder(node);
          const phType = phEl?.getAttribute('type') ?? null;

          const box =
            parseXfrm(spPr, offsetX, offsetY, scaleX, scaleY) ??
            (phEl ? getInheritedBox(phEl, layoutShapes, masterShapes) : null);
          if (!box) return;

          await drawTurned(spPr, box, async () => {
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
                painted.push({ box, luminance: luminanceOf(shapeRgb) });
              } else if (!onTemplate && !phEl && !getDirectChildByLocal(spPr, 'noFill') && !getDirectChildByLocal(spPr, 'blipFill')) {
                const look = getFirstDescendantByLocal(node, 'fillRef')?.getAttribute('idx') ?? '0';
                if (look !== '0' || shapeFill || getDirectChildByLocal(spPr, 'gradFill')) skippedShapes += 1;
              }
              // shortcut: the picture fills the shape's frame, clip it if cropped shapes look wrong
              await drawPicture(getDirectChildByLocal(spPr, 'blipFill'), box, rels);
            }

            const txBody = getDirectChildByLocal(node, 'txBody');
            if (!txBody) return;

            drawParagraphs(
              extractParagraphs(txBody, phType, firstSlideNumber + sIdx),
              // SmartArt shapes keep a separate frame for their text
              readBox(getDirectChildByLocal(node, 'txXfrm'), offsetX, offsetY, scaleX, scaleY) ?? box
            );
          });
          return;
        }

        if (node.localName === 'cxnSp') {
          if (!onTemplate) skippedShapes += 1;
          return;
        }

        if (node.localName === 'graphicFrame') {
          const box = readBox(
            getFirstDescendantByLocal(node, 'xfrm'),
            offsetX,
            offsetY,
            scaleX,
            scaleY
          );
          if (!box) return;

          const tbl = getFirstDescendantByLocal(node, 'tbl');
          if (tbl) {
            drawTable(
              getDirectChildrenByLocal(tbl, 'tr').map((tr) =>
                getDirectChildrenByLocal(tr, 'tc').map((tc) =>
                  getDescendantsByLocal(tc, 't')
                    .map((t) => t.textContent ?? '')
                    .join(' ')
                    .replace(/\s+/g, ' ')
                    .trim()
                )
              ),
              box
            );
            return;
          }

          const chartEl = getFirstDescendantByLocal(node, 'chart');
          if (chartEl) {
            const { root } = await readPart(getRelTarget(chartEl, 'id', rels));
            if (!root) return;
            const { rows, headerRows } = chartToRows(root);
            drawTable(rows, box, headerRows);
            return;
          }

          const smartArt = getFirstDescendantByLocal(node, 'relIds');
          if (smartArt) {
            const { root: data } = await readPart(getRelTarget(smartArt, 'dm', rels));
            if (!data) return;
            const drawingId = getFirstDescendantByLocal(data, 'dataModelExt')?.getAttribute('relId');
            const drawing = await readPart(drawingId ? rels.get(drawingId) : undefined);
            const shapes = drawing.root ? getFirstDescendantByLocal(drawing.root, 'spTree') : null;
            if (shapes && getFirstDescendantByLocal(shapes, 'sp')) {
              for (const shape of Array.from(shapes.children)) {
                await renderNode(shape, box.x, box.y, scaleX, scaleY, drawing.rels);
              }
              return;
            }
            // Files not saved by PowerPoint can lack the drawing: list the text instead.
            drawParagraphs(
              getDescendantsByLocal(data, 'pt').flatMap((pt) => {
                const t = getDirectChildByLocal(pt, 't');
                return t && ['node', 'asst'].includes(pt.getAttribute('type') || 'node')
                  ? extractParagraphs(t, null, firstSlideNumber + sIdx)
                  : [];
              }),
              box
            );
            return;
          }

          // Embedded objects, such as an Excel sheet, carry a preview picture.
          const preview = getFirstDescendantByLocal(node, 'pic');
          if (preview) await renderNode(preview, offsetX, offsetY, scaleX, scaleY, rels);
        }
      };

      // Shapes that belong to the slide master and layout sit behind the slide's own.
      const showsMaster = (root: Element | null) => root?.getAttribute('showMasterSp') !== '0';
      const templates = [showsMaster(layout.root) ? master : null, layout];
      for (const part of showsMaster(slideRoot) ? templates : []) {
        const tree = part?.root ? getFirstDescendantByLocal(part.root, 'spTree') : null;
        for (const shape of Array.from(tree?.children ?? [])) {
          // Their placeholders only hold prompts such as "Click to add title".
          if (!getPlaceholder(shape)) await renderNode(shape, 0, 0, 1, 1, part!.rels);
        }
      }
      onTemplate = false;

      for (let c = 0; c < spTree.children.length; c++) {
        await renderNode(spTree.children[c], 0, 0, 1, 1, slideRels);
      }
      await yieldToMain();
    }

    onProgress?.(95, t('Saving PDF...'));
    const pdfBytes = await pdfDoc.save({ useObjectStreams: docProfile.useObjectStreams });
    const pdfBlob = new Blob([pdfBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
    onProgress?.(100, t('Done'));
    return {
      blob: pdfBlob,
      fileName: `${baseName}.pdf`,
      mimeType: 'application/pdf',
      pageCount: orderedSlidePaths.length,
      previewText: previewSnippets.join('\n').slice(0, 600) || undefined,
      note:
        [
          missingPictures.size > 0 &&
            t(
              missingPictures.size === 1
                ? '{n} picture left out: in a format the browser cannot read.'
                : '{n} pictures left out: in a format the browser cannot read.',
              { n: missingPictures.size }
            ),
          skippedShapes > 0 &&
            t(
              skippedShapes === 1
                ? '{n} drawn shape was left out; any text inside is kept.'
                : '{n} drawn shapes were left out; any text inside is kept.',
              { n: skippedShapes }
            ),
          hiddenSlides > 0 &&
            t(
              hiddenSlides === 1
                ? 'The PDF includes {n} hidden slide. Delete them first if others should not see them.'
                : 'The PDF includes {n} hidden slides. Delete them first if others should not see them.',
              { n: hiddenSlides }
            ),
          lostLettersNote(),
        ]
          .filter(Boolean)
          .join(' ') || undefined,
    };
  }

  throw new Error(t('Conversion from {from} to {to} is not supported.', {
      from: sourceFormat.toUpperCase(),
      to: targetFormat.toUpperCase(),
    }));
}
