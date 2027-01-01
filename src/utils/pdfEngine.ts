import {
  PDFDocument,
  type PDFImage,
  PDFString,
  PageSizes,
  degrees,
  rgb,
} from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  HeadingLevel,
  ImageRun,
  LineRuleType,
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
  formatFileSize,
  formatPageImageFileName,
  getDocumentTierProfile,
  getImageToPdfPlan,
  getPdfImageRenderScale,
  extractPdfTextLines,
  groupPdfTextItemsToTableRows,
  htmlToBlocks,
  median,
  imagePlaceholder,
  isCellOrigin,
  type ImageOutputMode,
  limitRenderScale,
  createPdfTextCleaner,
  needsUnicodePdfFont,
  pdfLinesToBlocks,
  pdfLinesToStrings,
  type PdfTextLine,
  type TextItemCoord,
  readTextFile,
  type SourceFormat,
  stripExtension,
  type TableCell,
  tableToGrid,
  turnTextUpright,
  type TargetFormat,
  type TextSpan,
} from './formatters';
import {
  ALL_STEPS,
  COMPRESSION_PRESETS,
  type CompressionLevel,
  type CompressionPreset,
  LIMIT_STEPS,
  StepRace,
  chooseBestCompressedCandidate,
  getCompressionPreset,
  isExtreme,
  roundUpMb,
  safeLimitBytes,
} from './compressionPresets';
import { type ShownSizes, PdfShrinker, measurePictures, shrinkCanvas } from './pdfShrink';
import { toJpeg } from './jpeg';
import { copyAttachments, copyBookmarks, copyPagesInto, hasAttachments } from './copyPages';
import { readWordDocument } from './docxRead';
import { renderWordToPdf } from './docxToPdf';
import { readSlides } from './pptxRead';
import { readSheetsForPdf } from './xlsxRead';
import { isRenamed } from './renameFile';
import { brokenSignatureNote, isLockedError, isSigned, loadPdfForEditing, pdfError, savePdf } from './loadPdf';
import { openPdf } from './openPdf';
import { getPageText } from './pageText';
import { readPagePictures, readTextLooks } from './pdfLooks';
import { readPageRules } from './pdfTables';
import { addUnicodeFontToJsPdf, embedPdfFont } from './pdfFonts';
import {
  type DisplayWorkbook,
  readCsvForDisplay,
  isDamagedZip,
  readWorkbookForDisplay,
  removeHiddenRowsAndColumns,
  sheetToDisplayedRows,
  splitColumns,
} from './spreadsheetCells';
import type { BatchEntry } from './batch';
import { AppError, FileError, JobStopped, outOfMemoryText } from './errorText';
import { isVietnamese, t } from './i18n';
import { zipFiles } from './zipFiles';

export class ScannedPdfError extends FileError {
  constructor(
    message = t('This PDF appears to be a scanned image with no selectable text. Text extraction requires selectable text rather than embedded page images.')
  ) {
    super(message, 'scan');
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
  /** When several files went in: which of them this picture came from. */
  fileIndex?: number;
}

export interface ConversionOutput {
  blob: Blob;
  fileName: string;
  mimeType: string;
  isZip?: boolean;
  /** The pictures or PDFs inside the ZIP, so that a preview does not have to unpack them again. */
  zippedFiles?: { fileName: string; blob: Blob; fileIndex?: number }[];
  pageCount?: number;
  note?: string;
  previewText?: string;
  previewImageUrls?: string[];
  individualFiles?: IndividualFileOutput[];
  /** When several files went in: each of them with its result, or with the reason why there is none. */
  batch?: BatchEntry[];
}

export interface CompressionOutput extends ConversionOutput {
  originalSize: number;
  compressedSize: number;
  savedBytes: number;
  savedPercent: number;
  /** The size limit that was asked for. */
  limitMb?: number;
}

export type { CompressionLevel };
export type ImagePageSize = 'fit' | 'a4';

export interface SplitOptions {
  selectedPages: number[];
  rotations: Record<number, number>;
  mode: 'extract-single' | 'split-zip';
  /** For split-zip: how many pages go into each PDF. */
  pagesPerFile?: number;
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
        else reject(new AppError(t('Failed to encode canvas output.')));
      },
      mime,
      quality
    );
  });
}

async function loadPdfJsDocument(file: File, withFontNames = false) {
  try {
    return await openPdf(new Uint8Array(await file.arrayBuffer()), withFontNames).promise;
  } catch (err) {
    throw pdfError(err, file.name);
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
  const doc = await loadPdfJsDocument(file);
  const count = doc.numPages;
  await closePdfJsDocument(doc);
  return count;
}

async function drawThumbnail(pdfDoc: pdfjsLib.PDFDocumentProxy, pageNumber: number): Promise<PageThumbnail> {
  const page = await pdfDoc.getPage(pageNumber);
  const baseViewport = page.getViewport({ scale: 1 });
  const targetWidth = 220;
  const scale = Math.min(0.65, targetWidth / Math.max(1, baseViewport.width));
  const viewport = page.getViewport({ scale });

  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(viewport.width));
  canvas.height = Math.max(1, Math.round(viewport.height));
  const ctx = canvas.getContext('2d', { alpha: false });
  if (!ctx) throw new AppError(t('Could not initialize 2D canvas context.'));

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  await page.render({ canvas, canvasContext: ctx, viewport }).promise;
  const dataUrl = canvas.toDataURL('image/jpeg', 0.72);

  releaseCanvas(canvas);
  page.cleanup();
  return {
    pageNumber,
    dataUrl,
    width: Math.round(baseViewport.width),
    height: Math.round(baseViewport.height),
  };
}

/** The page count and a small picture of the first page. */
export async function readPdfCover(file: File): Promise<{ pageCount: number; picture: string }> {
  const pdfDoc = await loadPdfJsDocument(file);
  try {
    return { pageCount: pdfDoc.numPages, picture: (await drawThumbnail(pdfDoc, 1)).dataUrl };
  } finally {
    await closePdfJsDocument(pdfDoc);
  }
}

export async function renderPdfThumbnails(
  file: File,
  onProgress?: (pct: number, thumb: PageThumbnail, total: number) => void
): Promise<PageThumbnail[]> {
  const pdfDoc = await loadPdfJsDocument(file);
  const total = pdfDoc.numPages;
  const thumbs: PageThumbnail[] = [];

  try {
    for (let i = 1; i <= total; i++) {
      const thumb = await drawThumbnail(pdfDoc, i);
      thumbs.push(thumb);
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
    throw new AppError(t('Add at least 2 files to merge them together.'));
  }
  const merged = await PDFDocument.create();
  let totalPages = 0;
  const signed: string[] = [];

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    onProgress?.(Math.round((i / files.length) * 85), t('Reading {name}...', { name: file.name }));
    const src = await loadPdfForEditing(file);
    const copied = await copyPagesInto(merged, src);
    for (const page of copied) {
      merged.addPage(page);
      totalPages++;
    }
    copyBookmarks(merged, src, copied);
    copyAttachments(merged, src);
    if (isSigned(src)) signed.push(file.name);
    await yieldToMain();
  }

  onProgress?.(94, t('Building merged PDF...'));
  const blob = await savePdf(merged);
  onProgress?.(100, t('Done'));

  return {
    blob,
    fileName: `${stripExtension(files[0].name)}-merged.pdf`,
    mimeType: 'application/pdf',
    pageCount: totalPages,
    note: brokenSignatureNote(signed),
  };
}

export async function splitOrModifyPdf(
  file: File,
  options: SplitOptions,
  onProgress?: (pct: number, msg: string) => void
): Promise<ConversionOutput> {
  if (options.selectedPages.length === 0) {
    throw new AppError(t('Select at least one page to keep or extract.'));
  }

  onProgress?.(15, t('Loading PDF pages...'));
  const srcDoc = await loadPdfForEditing(file);
  const totalPages = srcDoc.getPageCount();
  const validPages = options.selectedPages.filter((p) => p >= 1 && p <= totalPages);

  if (validPages.length === 0) {
    throw new AppError(t('No valid pages selected.'));
  }

  const baseName = stripExtension(file.name);
  const note =
    [
      hasAttachments(srcDoc)
        ? t('Files attached to this PDF are not in the new file, so keep the original too.')
        : undefined,
      brokenSignatureNote(isSigned(srcDoc) ? [file.name] : []),
    ]
      .filter(Boolean)
      .join(' ') || undefined;

  const pagesPerFile = options.pagesPerFile ?? 1;
  if (options.mode === 'split-zip' && validPages.length > pagesPerFile) {
    const zipped: ConversionOutput[] = [];
    for (let i = 0; i < validPages.length; i += pagesPerFile) {
      const part = validPages.slice(i, i + pagesPerFile);
      onProgress?.(
        Math.round(20 + (i / validPages.length) * 70),
        t('Extracting page {page}...', { page: part[0] })
      );
      const partDoc = await PDFDocument.create();
      const indices = part.map((page) => page - 1);
      const copiedPages = await copyPagesInto(partDoc, srcDoc, indices);
      if (pagesPerFile > 1) copyBookmarks(partDoc, srcDoc, copiedPages, indices);
      copiedPages.forEach((copied, at) => {
        const extraRot = options.rotations[part[at]] ?? 0;
        if (extraRot !== 0) {
          const current = copied.getRotation().angle;
          copied.setRotation(degrees((current + extraRot) % 360));
        }
        partDoc.addPage(copied);
      });
      zipped.push({
        fileName:
          pagesPerFile > 1
            ? `${baseName}-part-${String(zipped.length + 1).padStart(3, '0')}.pdf`
            : `${baseName}-page-${String(part[0]).padStart(3, '0')}.pdf`,
        blob: await savePdf(partDoc),
        mimeType: 'application/pdf',
        pageCount: part.length,
      });
      await yieldToMain();
    }

    onProgress?.(95, t('Packaging ZIP archive...'));
    const zipBlob = await zipFiles(zipped);
    onProgress?.(100, t('Done'));
    return {
      blob: zipBlob,
      fileName: `${baseName}${isRenamed(file) ? '' : '-split-pages'}.zip`,
      mimeType: 'application/zip',
      isZip: true,
      zippedFiles: zipped,
      batch: pagesPerFile > 1 ? zipped.map((output) => ({ sourceName: file.name, output })) : undefined,
      pageCount: validPages.length,
      note,
    };
  }

  const outDoc = await PDFDocument.create();
  const indices = validPages.map((p) => p - 1);
  const copiedPages = await copyPagesInto(outDoc, srcDoc, indices);
  copyBookmarks(outDoc, srcDoc, copiedPages, indices);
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
  const blob = await savePdf(outDoc);
  onProgress?.(100, t('Done'));

  return {
    blob,
    fileName: `${baseName}${isRenamed(file) ? '' : '-extracted'}.pdf`,
    mimeType: 'application/pdf',
    pageCount: validPages.length,
    note,
  };
}

interface PdfContents {
  total: number;
  hasText: boolean;
  hasDrawing: boolean;
  sizes: ShownSizes;
}

/** What the person is asked before a size limit makes pages hard to read. */
export interface ExtremeQuestion {
  fileName: string;
  fileSize: number;
  pageCount: number;
  limit: string;
  /** A page as it is now, and how it may look afterwards. */
  before: Blob;
  after: Blob;
  /** How wide that page is at its real size, in screen pixels. */
  pageWidth: number;
  /** From this limit on, in MB, all pages stay readable. */
  readableMb?: number;
  /** The text may be able to stay text, and then only the pictures get blurry. */
  mayKeepText: boolean;
}

export type AskExtreme = (question: ExtremeQuestion) => Promise<boolean>;

const showMb = (mb: number) => t('{n} MB', { n: String(mb).replace('.', isVietnamese ? ',' : '.') });

/** Compresses at one level, or with a `limitMb` at the best quality that gets the file under it. */
export async function compressPdfFile(
  file: File,
  level: CompressionLevel,
  onProgress?: (pct: number, msg: string) => void,
  limitMb?: number,
  /** Says no to extreme changes if nobody can be asked. */
  ask: AskExtreme = async () => false
): Promise<CompressionOutput> {
  if (limitMb === undefined) {
    // A locked file cannot be changed; the picture version or the original is used instead.
    const shrinker = await PdfShrinker.open(file).catch(() => null);
    const contents = await inspectPdf(file, shrinker, onProgress);
    return compressAtLevel(file, contents, shrinker, getCompressionPreset(level), onProgress);
  }
  if (file.size > safeLimitBytes(limitMb)) return compressUnderLimit(file, limitMb, onProgress, ask);
  return {
    blob: file.slice(0, file.size, 'application/pdf'),
    fileName: `${stripExtension(file.name)}${isRenamed(file) ? '' : '-compressed'}.pdf`,
    mimeType: 'application/pdf',
    pageCount: await getPdfPageCount(file),
    originalSize: file.size,
    compressedSize: file.size,
    savedBytes: 0,
    savedPercent: 0,
    limitMb,
    note: t('This PDF was already under {limit}, so nothing was changed.', { limit: showMb(limitMb) }),
  };
}

/** What a page that is one picture needs in the file besides that picture. */
const PICTURE_PAGE_OVERHEAD = 350;
const COMPACT = COMPRESSION_PRESETS.length - 1;
const stepsFrom = (first: number) => ALL_STEPS.map((_, step) => step).filter((step) => step >= first);

/**
 * Gets a PDF under a size limit, whatever it takes. Text stays text as long as that is possible. When only
 * hardly readable pages are small enough, the person decides first, before the long part of the work.
 */
async function compressUnderLimit(
  file: File,
  limitMb: number,
  onProgress: ((pct: number, msg: string) => void) | undefined,
  ask: AskExtreme
): Promise<CompressionOutput> {
  const limit = showMb(limitMb);
  const limitBytes = safeLimitBytes(limitMb);
  let shownPct = 0;
  const report = (pct: number, msg: string) => onProgress?.((shownPct = Math.max(shownPct, Math.round(pct))), msg);
  const finish = (blob: Blob, pageCount: number, notes: (string | undefined)[]): CompressionOutput => {
    report(100, t('Done'));
    return {
      blob,
      fileName: `${stripExtension(file.name)}${isRenamed(file) ? '' : '-compressed'}.pdf`,
      mimeType: 'application/pdf',
      pageCount,
      originalSize: file.size,
      compressedSize: blob.size,
      savedBytes: file.size - blob.size,
      savedPercent: Math.round(((file.size - blob.size) / file.size) * 100),
      limitMb,
      note: notes.filter(Boolean).join(' '),
    };
  };
  const levelNote = (step: number) => t('Got under {limit} with this level: {level}.', { limit, level: ALL_STEPS[step].title.replace(/ \(.*/, '') });
  const extremePagesNote = t('To get under {limit}, every page became a small, blurry picture, as you agreed. Words may be impossible to read. Keep your original file.', { limit });
  const belowCompactNote = t('To get under {limit}, pictures are less sharp than with Compact. Check below that you can still read everything.', { limit });

  report(6, t('Checking how far this PDF has to shrink...'));
  await yieldToMain();
  // A locked file cannot be changed, but its pages can still be saved as pictures.
  let shrinker = await PdfShrinker.open(file).catch(() => null);
  const signatureNote = shrinker?.isSigned
    ? t('The digital signature in this PDF is no longer valid in the smaller file, so keep the original too.')
    : undefined;

  let samples: PageSamples | undefined;
  let agreed = false;
  const decide = async (gentleSize = Infinity, mayKeepText = false): Promise<void> => {
    if (agreed) return;
    samples ??= await samplePages(file, report);
    const step = stepsFrom(LIMIT_STEPS.length).find((at) => samples!.sizes[at] <= limitBytes) ?? ALL_STEPS.length - 1;
    const readableSize = Math.min(samples.sizes[LIMIT_STEPS.length - 1], gentleSize) * 1.1;
    const question = {
      fileName: file.name,
      fileSize: file.size,
      pageCount: samples.total,
      limit,
      before: samples.before,
      after: samples.after[step],
      pageWidth: samples.pageWidth,
      readableMb: readableSize < file.size * 0.9 ? roundUpMb(readableSize) : undefined,
      mayKeepText: mayKeepText && samples.hasText,
    };
    if (!(await ask(question))) throw new JobStopped();
    agreed = true;
  };
  /** The app never starts on a limit that even pages of a thousand bytes cannot reach. */
  const tooSmall = (smallest: number) =>
    new AppError(
      t('{limit} is impossible for "{name}": even as tiny, blurry pictures its pages need more. The smallest limit that works is about {size}.', {
        limit,
        name: file.name,
        size: showMb(roundUpMb(smallest * 1.15)),
      })
    );
  const looksPossibleAsPictures = (steps: number[], margin: number) => steps.some((step) => samples!.sizes[step] * margin <= limitBytes);

  /** Called when only extreme steps are left. Tells whether the text can stay text. */
  const mayGoOn = async (gentleSize?: number) => {
    samples ??= await samplePages(file, report);
    // Readable pages without text beat sharp text next to pictures that nobody can recognise.
    if (looksPossibleAsPictures([COMPACT, COMPACT + 1], 1.15)) return false;
    // Then it is not sure yet that there is any way, so the question waits until there is.
    if (looksPossibleAsPictures([ALL_STEPS.length - 1], 0.9)) await decide(gentleSize, true);
    return true;
  };

  let keepsText = true;
  // Often this alone shows that nothing gentle will do, and then the question comes within seconds.
  if (shrinker && shrinker.fixedSize < limitBytes && (shrinker.gentleSize < limitBytes || (await mayGoOn()))) {
    const contents = await inspectPdf(file, shrinker, (pct, msg) => report(6 + pct * 0.5, msg));
    keepsText = contents.hasText || contents.hasDrawing;
    const race = await shrinker.shrinkPictures(
      contents.sizes,
      ALL_STEPS,
      limitBytes,
      (done, total) => report(26 + (done / total) * 30, t('Compressing picture {n} of {total}...', { n: done, total })),
      mayGoOn
    );
    while (race.alive.length > 0) {
      const [step] = race.alive;
      if (isExtreme(step)) await decide();
      const { blob, changedPictures } = await shrinker.save(step, (done, count) => report(56 + (done / count) * 8, t('Packing the rest of the file tighter...')));
      if (blob.size > limitBytes) {
        race.addToAll(Math.max(blob.size - race.totals[step], 1));
        continue;
      }
      const textNote = changedPictures
        ? contents.hasText
          ? t('Only the pictures were compressed. The text stays sharp, and you can still select and search it.')
          : undefined
        : t('Nothing was lost in quality. No picture in this PDF could be made smaller, so its data was only packed tighter.');
      return finish(blob, contents.total, [
        !changedPictures
          ? undefined
          : isExtreme(step)
            ? !contents.hasText
              ? extremePagesNote
              : t('To get under {limit}, the pictures were squeezed extremely hard, so they are blurry. Keep your original file.', { limit })
            : step === LIMIT_STEPS.length - 1
              ? belowCompactNote
              : levelNote(step),
        textNote,
        signatureNote,
      ]);
    }
  }
  const canCopyExtras = shrinker !== null;
  shrinker = null; // Frees its memory before the pages are drawn.

  samples ??= await samplePages(file, report);
  if (!looksPossibleAsPictures([ALL_STEPS.length - 1], 0.9)) throw tooSmall(samples.sizes[ALL_STEPS.length - 1]);
  // Text is given up at Compact and below only. Steps that are far too large are not even started.
  const gentle = stepsFrom(samples.hasText || keepsText ? COMPACT : 0).filter((step) => !isExtreme(step));
  const first = gentle.find((step) => samples!.sizes[step] <= limitBytes * 1.5) ?? LIMIT_STEPS.length;
  if (!looksPossibleAsPictures(gentle, 1)) await decide();

  const from = Math.max(shownPct, 30);
  const pages = await drawPagesForSteps(file, stepsFrom(first), limitBytes, (page, total) =>
    report(from + (page / total) * (95 - from), t('Turning page {page} of {total} into a small picture...', { page, total }))
  );
  for (const { race } = pages; race.alive.length > 0; ) {
    const [step] = race.alive;
    if (isExtreme(step)) await decide();
    const doc = await PDFDocument.create();
    for (const { width, height, pictures } of pages.list) {
      const embedded = await doc.embedJpg(await pictures[step].arrayBuffer());
      doc.addPage([width, height]).drawImage(embedded, { x: 0, y: 0, width, height });
    }
    if (canCopyExtras) await copyExtras(doc, file);
    const blob = await savePdf(doc);
    if (blob.size > limitBytes) {
      race.addToAll(Math.max(blob.size - race.totals[step], 1));
      if (race.alive.length === 0) throw tooSmall(blob.size);
      continue;
    }
    return finish(blob, pages.list.length, [
      isExtreme(step)
        ? extremePagesNote
        : step === LIMIT_STEPS.length - 1
          ? belowCompactNote
          : levelNote(step),
      isExtreme(step) ? undefined : pagesAsPicturesNote(pages.hasText, samples.hasDrawing),
      signatureNote,
    ]);
  }
  throw tooSmall(Math.max(pages.race.totals[ALL_STEPS.length - 1], limitBytes));
}

const pagesAsPicturesNote = (hasText: boolean, hasDrawing: boolean) =>
  hasText
    ? t('Pages were saved as pictures to make the file smaller, so text can no longer be selected or searched. Keep your original if you need that.')
    : hasDrawing
      ? t('Pages were saved as pictures to make the file smaller, so drawings get blurry when you zoom in. Keep your original if you need them sharp.')
      : undefined;

interface PageSamples {
  total: number;
  hasText: boolean;
  hasDrawing: boolean;
  /** How large the file would be at each step with its pages as pictures. */
  sizes: number[];
  before: Blob;
  after: Blob[];
  pageWidth: number;
}

const hasWords = async (page: pdfjsLib.PDFPageProxy) =>
  (await page.getTextContent()).items.some((item) => 'str' in item && item.str.trim() !== '');

/** A few pages, spread over the file, tell in seconds what the whole file would become. */
async function samplePages(file: File, report: (pct: number, msg: string) => void): Promise<PageSamples> {
  report(0, t('Checking how far this PDF has to shrink...'));
  const pdfJsDoc = await loadPdfJsDocument(file);
  try {
    const total = pdfJsDoc.numPages;
    const count = Math.min(total, 8);
    const sums = ALL_STEPS.map(() => 0);
    let hasText = false;
    let hasDrawing = false;
    let fullest: Pick<PageSamples, 'before' | 'after' | 'pageWidth'> | undefined;
    let most = 0;
    for (let i = 0; i < count; i++) {
      report(0, t('Checking how far this PDF has to shrink...'));
      const page = await pdfJsDoc.getPage(1 + Math.floor(((i + 0.5) * total) / count));
      hasText ||= await hasWords(page);
      hasDrawing ||= await measurePictures(page, pdfjsLib.OPS as Record<string, number>, new Map());
      const pageWidth = (page.getViewport({ scale: 1 }).width * 96) / 72;
      const { pictures, before } = await drawPageForSteps(page, stepsFrom(COMPACT), true);
      pictures.forEach((picture, step) => (sums[step] += picture.size + PICTURE_PAGE_OVERHEAD));
      if (pictures[COMPACT].size > most) {
        most = pictures[COMPACT].size;
        fullest = { before: before!, after: pictures, pageWidth };
      }
      page.cleanup();
      await yieldToMain();
    }
    // The gentler levels are not drawn. Twice the detail never takes less room, so Compact is their lower end.
    const sizes = sums.map((sum, step) => ((step < COMPACT ? sums[COMPACT] : sum) * total) / count);
    return { total, hasText, hasDrawing, sizes, ...fullest! };
  } finally {
    await closePdfJsDocument(pdfJsDoc);
  }
}

async function savePage(canvas: HTMLCanvasElement, quality: number): Promise<Blob> {
  const picture = await toJpeg(canvas, quality);
  if (!picture) throw new AppError(t('Failed to encode canvas output.'));
  return picture;
}

/** One page as a picture for each of these steps, from a single drawing at the largest of them. */
async function drawPageForSteps(page: pdfjsLib.PDFPageProxy, steps: number[], withBefore = false) {
  const canvas = document.createElement('canvas');
  try {
    const viewport = page.getViewport({ scale: fitRenderScale(page, ALL_STEPS[steps[0]].scale) });
    canvas.width = Math.max(1, Math.round(viewport.width));
    canvas.height = Math.max(1, Math.round(viewport.height));
    const ctx = canvas.getContext('2d', { alpha: false, willReadFrequently: true });
    if (!ctx) throw new AppError(t('Canvas 2D context unavailable.'));
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvas, canvasContext: ctx, viewport }).promise;
    const pictures: Blob[] = [];
    for (const step of steps) {
      const share = ALL_STEPS[step].scale / ALL_STEPS[steps[0]].scale;
      const small = shrinkCanvas(canvas, canvas.width * share, canvas.height * share);
      pictures[step] = await savePage(small, ALL_STEPS[step].jpegQuality);
      if (small !== canvas) releaseCanvas(small);
    }
    return { pictures, before: withBefore ? await savePage(canvas, 0.9) : undefined };
  } finally {
    releaseCanvas(canvas);
  }
}

/** Every page as a picture, for all steps that can still get under the limit. */
async function drawPagesForSteps(file: File, steps: number[], limit: number, onPage: (page: number, total: number) => void) {
  const pdfJsDoc = await loadPdfJsDocument(file);
  const race = new StepRace(steps, limit);
  const list: { width: number; height: number; pictures: Blob[] }[] = [];
  let hasText = false;
  try {
    for (let i = 1; i <= pdfJsDoc.numPages && race.alive.length > 0; i++) {
      onPage(i, pdfJsDoc.numPages);
      const page = await pdfJsDoc.getPage(i);
      hasText ||= await hasWords(page);
      const { width, height } = page.getViewport({ scale: 1 });
      const { pictures } = await drawPageForSteps(page, race.alive);
      for (const step of race.alive) race.add(step, pictures[step].size + PICTURE_PAGE_OVERHEAD);
      list.push({ width, height, pictures });
      page.cleanup();
      const before = race.alive;
      race.giveUp();
      // What no step needs any more goes out of the memory.
      for (const step of before) if (!race.alive.includes(step)) for (const done of list) delete done.pictures[step];
      await yieldToMain();
    }
  } finally {
    await closePdfJsDocument(pdfJsDoc);
  }
  return { race, list, hasText };
}

/** Takes over what a PDF has besides its pages: bookmarks, attachments and the title. */
async function copyExtras(to: PDFDocument, file: File) {
  const src = await loadPdfForEditing(file, { updateMetadata: false });
  copyBookmarks(to, src, to.getPages());
  copyAttachments(to, src);
  const title = src.getTitle();
  if (title) to.setTitle(title);
}

async function inspectPdf(file: File, shrinker: PdfShrinker | null, onProgress?: (pct: number, msg: string) => void): Promise<PdfContents> {
  const pdfJsDoc = shrinker ? await openPdf(await shrinker.withoutPictures()).promise : await loadPdfJsDocument(file);
  const total = pdfJsDoc.numPages;
  let hasText = false;
  let hasDrawing = false;
  const sizes: ShownSizes = new Map();

  try {
    for (let i = 1; i <= total; i++) {
      onProgress?.(Math.round(5 + ((i - 1) / total) * 35), t('Reading page {page} of {total}...', { page: i, total }));
      const page = await pdfJsDoc.getPage(i);
      hasText ||= (await page.getAnnotations()).length > 0 || (await page.getTextContent()).items.some(
        (item) => 'str' in item && item.str.trim() !== ''
      );
      if (await measurePictures(page, pdfjsLib.OPS as Record<string, number>, sizes)) hasDrawing = true;
      page.cleanup();
      await yieldToMain();
    }
  } finally {
    // Closed before the compressing, so that a big file is not in memory twice.
    await closePdfJsDocument(pdfJsDoc);
  }
  return { total, hasText, hasDrawing, sizes };
}

async function compressAtLevel(
  file: File,
  { total, hasText, hasDrawing, sizes }: PdfContents,
  shrinker: PdfShrinker | null,
  preset: CompressionPreset,
  onProgress?: (pct: number, msg: string) => void,
): Promise<CompressionOutput> {
  const originalSize = file.size;
  const baseName = stripExtension(file.name);
  const pageMessage = (i: number) =>
    t('Compressing page {page} of {total} (~{dpi} DPI)...', { page: i, total, dpi: preset.dpi });
  let rasterBlob: Blob | null = null;

  const shrink = async () => {
    if (!shrinker) return null;
    await shrinker.shrinkPictures(sizes, { 0: preset }, Infinity, (done, count) =>
      onProgress?.(Math.round(40 + (done / count) * 25), t('Compressing picture {n} of {total}...', { n: done, total: count }))
    );
    const saved = await shrinker.save(0, (done, count) => onProgress?.(Math.round(65 + (done / count) * 5), t('Packing the rest of the file tighter...')));
    return { ...saved, isSigned: shrinker.isSigned };
  };
  const shrunk = await shrink().catch((error) => {
    if (error instanceof JobStopped) throw error;
    return null;
  });

  // Turning pages into pictures loses the text, links and forms, and drawings get blurry, so only the strongest
  // level tries that with them.
  const losesDetail = hasText || hasDrawing;
  const allowsPictures = !losesDetail || preset.id === 'compact';
  if (allowsPictures || !shrunk) {
    const sizeToBeat = Math.min(originalSize, shrunk?.blob.size ?? Infinity);
    let pictures: PDFDocument | null;
    const pdfJsDoc = await loadPdfJsDocument(file);
    try {
      pictures = await buildPicturePdf(pdfJsDoc, preset, sizeToBeat, (i) => onProgress?.(Math.round(70 + ((i - 1) / total) * 25), pageMessage(i)));
    } finally {
      await closePdfJsDocument(pdfJsDoc);
    }
    if (pictures && shrunk) await copyExtras(pictures, file);
    rasterBlob = pictures && (await savePdf(pictures));
  }

  const decision = chooseBestCompressedCandidate({
    originalSize,
    rasterSize: rasterBlob?.size ?? Infinity,
    repackedSize: shrunk?.blob.size ?? Infinity,
    losesDetail,
  });
  const note =
    decision.kind === 'raster'
      ? pagesAsPicturesNote(hasText, hasDrawing)
      : decision.savedBytes > 0
        ? shrunk?.changedPictures
          ? hasText
            ? t('Only the pictures were compressed. The text stays sharp, and you can still select and search it.')
            : undefined
          : t('Nothing was lost in quality. No picture in this PDF could be made smaller, so its data was only packed tighter.')
        : t('Preserved your original PDF size — this file is already tightly packed and cannot be made smaller without inflating size.');
  // Many full fonts or detailed drawings: only pages as pictures can be much smaller.
  const hint =
    losesDetail && !allowsPictures && shrunk && decision.savedPercent < 10
      ? t('If you need a smaller file, try Compact.')
      : undefined;
  const signatureNote =
    decision.kind !== 'original' && shrunk?.isSigned
      ? t('The digital signature in this PDF is no longer valid in the smaller file, so keep the original too.')
      : undefined;
  const finalBlob =
    decision.kind === 'raster' && rasterBlob
      ? rasterBlob
      : decision.kind === 'repacked' && shrunk
        ? shrunk.blob
        : file.slice(0, originalSize, 'application/pdf');

  onProgress?.(100, t('Done'));

  return {
    blob: finalBlob,
    fileName: `${baseName}${isRenamed(file) ? '' : '-compressed'}.pdf`,
    mimeType: 'application/pdf',
    pageCount: total,
    originalSize,
    compressedSize: finalBlob.size,
    savedBytes: decision.savedBytes,
    savedPercent: decision.savedPercent,
    note: [note, hint, signatureNote].filter(Boolean).join(' ') || undefined,
  };
}

/** The same pages as one picture each, or nothing as soon as that turns out no smaller than `sizeToBeat`. */
async function buildPicturePdf(
  pdfJsDoc: pdfjsLib.PDFDocumentProxy,
  preset: CompressionPreset,
  sizeToBeat: number,
  onPage: (page: number) => void
): Promise<PDFDocument | null> {
  const outDoc = await PDFDocument.create();
  let size = 0;
  for (let i = 1; i <= pdfJsDoc.numPages; i++) {
    onPage(i);
    const page = await pdfJsDoc.getPage(i);
    const canvas = document.createElement('canvas');
    try {
      const { width, height } = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale: fitRenderScale(page, preset.scale) });
      canvas.width = Math.max(1, Math.round(viewport.width));
      canvas.height = Math.max(1, Math.round(viewport.height));
      const ctx = canvas.getContext('2d', { alpha: false });
      if (!ctx) throw new AppError(t('Canvas 2D context unavailable.'));
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvas, canvasContext: ctx, viewport }).promise;
      const picture = await savePage(canvas, preset.jpegQuality);
      size += picture.size;
      if (size >= sizeToBeat) return null;
      const embedded = await outDoc.embedJpg(await picture.arrayBuffer());
      outDoc.addPage([width, height]).drawImage(embedded, { x: 0, y: 0, width, height });
    } finally {
      releaseCanvas(canvas);
      page.cleanup();
    }
    await yieldToMain();
  }
  return outDoc;
}

interface PageMargins {
  left: number;
  right: number;
  top: number;
}

async function extractPdfStructuredPages(
  file: File,
  onProgress?: (pct: number, msg: string) => void,
  profile: DocumentTierProfile = getDocumentTierProfile('standard'),
  /** Word files also get the fonts, colours and pictures; Markdown only what it can say. */
  target: 'docx' | 'md' | 'txt' = 'txt'
): Promise<{ pages: PdfTextLine[][]; missingPictures: number; pageSize?: [number, number]; margins?: PageMargins }> {
  const pdfDoc = await loadPdfJsDocument(file, target !== 'txt');
  const total = pdfDoc.numPages;
  const pagesLines: PdfTextLine[][] = [];
  let totalCharCount = 0;
  let missingPictures = 0;
  let pageSize: [number, number] | undefined;
  let margins: PageMargins | undefined;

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
      const ops = pdfjsLib.OPS as Record<string, number>;
      const list = target === 'txt' ? undefined : await page.getOperatorList();
      const rules = list && readPageRules(list, ops, upright.matrix);
      const items: TextItemCoord[] = upright.items;
      if (target === 'docx' && list && !profile.skipGraphics) {
        const { pictures, missing } = await readPagePictures(page, list, ops, upright.matrix, texts.length > 0);
        missingPictures += missing;
        for (const { x, y, width, height, bytes, type } of pictures) {
          items.push({
            str: '\uFFFC', x, y: y + height - 10, width, height: 10,
            picture: { type: 'image', text: '', bytes, format: type, width, height },
          });
        }
      }
      if (rules) {
        const looks = await readTextLooks(page, texts, rules, upright.matrix, ops);
        looks.forEach((look, at) => (items[at].look = target === 'docx' ? look : { bold: look.bold, italic: look.italic }));
      }
      const lines = extractPdfTextLines(items, upright.pageBox, rules);
      const [left, bottom, right, top] = upright.pageBox;
      pageSize ??= [right - left, top - bottom];
      if (lines.length > 0) {
        // The text starts where the margins of the page end.
        const from = Math.min(...lines.map((line) => line.x)) - left;
        const to = right - Math.max(...lines.map((line) => line.endX));
        const above = top - Math.max(...items.map((item) => item.y + (item.height || 10)));
        margins = { left: Math.min(margins?.left ?? Infinity, from), right: Math.min(margins?.right ?? Infinity, from, to), top: Math.min(margins?.top ?? Infinity, above) };
      }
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

  return { pages: pagesLines, missingPictures, pageSize, margins };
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
  const pdfDoc = await loadPdfJsDocument(file);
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
      const upright = turnTextUpright(coords, directions, page.view);
      const rules = readPageRules(await page.getOperatorList(), pdfjsLib.OPS as Record<string, number>, upright.matrix);
      const pageRows = groupPdfTextItemsToTableRows(upright.items, rules);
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
): Promise<{ blob: Blob; pageCount: number; note?: string; lostLetters: boolean }> {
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
  const quoteColor = rgb(0.75, 0.79, 0.84);

  interface TextRunLayout {
    text: string;
    width: number;
    font: typeof regularFont;
    italic: boolean;
    strike: boolean;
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
        strike: !!span.strike,
        link: span.link,
      };
    };
    const append = (run: TextRunLayout) => {
      const line = lines[lines.length - 1];
      const last = line[line.length - 1];
      lineWidth += run.width;
      if (last && last.font === run.font && last.italic === run.italic && last.strike === run.strike && last.link === run.link) {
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
      if (run.strike) {
        const middle = baseline + size * 0.28;
        page.drawLine({ start: { x, y: middle }, end: { x: x + run.width, y: middle }, thickness: size * 0.06, color });
      }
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
            const spare = width - pad * 2 - line.reduce((total, run) => total + run.width, 0);
            const shift = cell.align === 'right' ? spare : cell.align === 'center' ? spare / 2 : 0;
            drawTextLine(line, x + pad + Math.max(0, shift), top - pad - size - i * lineHeight, size, inkColor);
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
      if (indent > 0 && !drawMarker) page.drawRectangle({ x: marginX + indent - 11, y: y - style.lineHeight * 0.3, width: 2.5, height: style.lineHeight, color: quoteColor });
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
    else if (block.type === 'hr') {
      ensureSpace(12);
      page.drawLine({ start: { x: marginX, y: y + 4 }, end: { x: pageW - marginX, y: y + 4 }, thickness: 0.75, color: quoteColor });
      y -= 14;
    } else drawParagraph(spans, headingStyles[block.type] ?? bodyStyle, 14 * (block.quote ?? 0));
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
    lostLetters: !!lostLettersNote(),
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

function unreadableOfficeFile(fileName: string, err?: unknown): Error {
  return new FileError(
    t(
      '"{name}" could not be opened. It may be password-protected, damaged, or a different file type that was renamed.',
      { name: fileName }
    ),
    isLockedError(err) ? 'locked' : undefined
  );
}

/** Word and PowerPoint files are ZIP archives inside; locked, damaged and older files are not. */
/** A small Office file can be made to unpack to gigabytes, which freezes or crashes the page. */
function refuseIfHuge(zip: JSZip): void {
  const parts = Object.values(zip.files) as unknown as { _data?: { uncompressedSize?: number } }[];
  const unpacked = parts.reduce((sum, { _data }) => sum + (_data?.uncompressedSize ?? 0), 0);
  if (unpacked > 1_000_000_000) throw new FileError(outOfMemoryText());
}

async function openOfficeFile(data: ArrayBuffer, fileName: string): Promise<JSZip> {
  const zip = await JSZip.loadAsync(data).catch(() => {
    throw unreadableOfficeFile(fileName);
  });
  refuseIfHuge(zip);
  return zip;
}

/** Finishes a picture right away. pdf-lib otherwise keeps every PNG unpacked in memory until the PDF is saved. */
async function embedNow(picture: Promise<PDFImage>): Promise<PDFImage> {
  const image = await picture;
  await image.embed();
  return image;
}

/** Adds a picture stored in an Office file to the PDF, or gives null when the browser cannot read it. */
async function embedOfficePicture(
  pdfDoc: PDFDocument,
  bytes: Uint8Array,
  path: string,
  profile: DocumentTierProfile
): Promise<PDFImage | null> {
  try {
    if (bytes[0] === 0x89 && bytes[1] === 0x50) return await embedNow(pdfDoc.embedPng(bytes));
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
      : await embedNow(pdfDoc.embedPng(decoded.bytes));
  } catch {
    return null;
  }
}

const ALIGNMENTS: Record<string, string> = { center: 'center', right: 'right', end: 'right', both: 'justify' };
/** Keeps underlined and centred text, which mammoth leaves out unless it is asked for. */
const WORD_TO_HTML = {
  styleMap: [
    'u => u',
    ...['center', 'right', 'justify'].flatMap((side) => [
      `p[style-name='align ${side}'] => p.${side}:fresh`,
      ...[1, 2, 3, 4, 5, 6].map((n) => `p[style-name='align ${side} heading ${n}'] => h${n}.${side}:fresh`),
    ]),
  ],
  transformDocument: (mammoth as unknown as MammothTransforms).transforms.paragraph((paragraph) => {
    const side = ALIGNMENTS[paragraph.alignment ?? ''];
    const heading = /^heading [1-6]$/i.exec(paragraph.styleName ?? '')?.[0].toLowerCase();
    if (!side || paragraph.numbering || (paragraph.styleName && !heading && !/^(normal|body text)/i.test(paragraph.styleName))) return paragraph;
    return { ...paragraph, styleId: null, styleName: `align ${side}${heading ? ` ${heading}` : ''}` };
  }),
};
interface MammothTransforms {
  transforms: { paragraph: (change: (p: WordParagraph) => WordParagraph) => (document: unknown) => unknown };
}
interface WordParagraph {
  alignment?: string | null;
  styleId?: string | null;
  styleName?: string | null;
  numbering?: unknown;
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

/** Tabs reach to the next multiple of 8 letters, as in Notepad. */
function expandTabs(line: string): string {
  let out = '';
  for (const char of line) out += char === '\t' ? ' '.repeat(8 - ([...out].length % 8)) : char;
  return out;
}

function plainTextToBlocks(txt: string): DocBlock[] {
  const blocks: DocBlock[] = [];
  for (const para of txt.replace(/\r\n?/g, '\n').split(/\n[ \t]*\n/)) {
    const cleaned = para.trim();
    if (!cleaned) continue;
    // Columns that were lined up with spaces or tabs only stay lined up in letters of equal width.
    const lines = para.replace(/^\n+|\s+$/g, '').split('\n').map(expandTabs);
    const isLinedUp = /\S(?: {3,}|\t+ *)\S/.test(cleaned) || lines.filter((line) => /^ {2,}/.test(line)).length > 1;
    if (isLinedUp && lines.every((line) => line.length <= 80)) blocks.push({ type: 'code', text: lines.join('\n') });
    else blocks.push({ type: 'p', text: cleaned });
  }
  return blocks;
}

/** The blocks of each page on its own; what counts as large letters is measured over all pages. */
function splitBlocksByPage(pages: PdfTextLine[][]): DocBlock[][] {
  const bodyHeight = median(pages.flat().flatMap((line) => (line.table ? [] : [line.height])));
  return pages.map((lines) => pdfLinesToBlocks([lines], false, bodyHeight));
}

async function blocksToDocxBlob(
  blocks: DocBlock[],
  profile: DocumentTierProfile = getDocumentTierProfile('standard'),
  /** The page of a PDF, so that lines break in the same places. */
  paper?: { size: [number, number]; margins: PageMargins }
): Promise<Blob> {
  const isEco = profile.tier === 'eco';
  const isUltra = profile.tier === 'ultra';
  const isProOrUltra = profile.tier === 'pro' || isUltra;
  // LibreOffice takes a line height without a rule for points.
  const lineSpacing = isEco || isProOrUltra ? { line: isEco ? 240 : isUltra ? 300 : 276, lineRule: LineRuleType.AUTO } : {};
  const pageMargin = isEco ? 1080 : isUltra ? 1620 : 1440;
  const twips = (points: number) => Math.round(points * 20);
  const marginOf = (side: keyof PageMargins) => (paper ? twips(Math.min(90, Math.max(18, paper.margins[side]))) : pageMargin);
  const [leftMargin, rightMargin, topMargin] = [marginOf('left'), marginOf('right'), marginOf('top')];
  const paperSize = paper && { width: twips(paper.size[0]), height: twips(paper.size[1]) };
  const alignmentOf = ({ place }: DocBlock) => place?.align ?? (place?.justified ? AlignmentType.JUSTIFIED : undefined);
  const indentOf = ({ left, first = 0 }: NonNullable<DocBlock['place']>) => ({
    left: twips(left),
    ...(first < 0 ? { hanging: twips(-first) } : { firstLine: twips(first) }),
  });
  /** Distances around a paragraph that came from a PDF, as they were there. */
  const spacingOf = ({ place, spans }: DocBlock) => {
    if (!place) return undefined;
    const size = Math.max(...(spans ?? []).map((span) => span.size ?? 11), 1);
    // A line of most fonts is 1.15 times as high as its letters.
    const line = place.pitch ? Math.min(2, Math.max(0.9, place.pitch / size / 1.15)) : 1;
    return { before: twips(Math.min(72, place.before)), after: 0, line: Math.round(line * 240), lineRule: LineRuleType.AUTO };
  };

  const toRuns = (spans: TextSpan[], base: { size: number; bold?: boolean; font?: string }) =>
    spans.flatMap((span) =>
      span.text.split('\n').map((text, i) => {
        const run = new TextRun({
          text,
          size: span.size ? Math.round(span.size * 2) : base.size,
          // Text with a known look is bold only where it was.
          bold: span.size ? !!span.bold : base.bold || span.bold,
          underline: span.underline ? {} : undefined,
          color: span.size ? (span.color ?? '000000') : undefined,
          italics: span.italic,
          strike: span.strike,
          font: span.code ? 'Courier New' : (span.font ?? base.font),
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
          alignment: alignmentOf(block),
          spacing: spacingOf(block) ?? { before: isEco ? 120 : 240, after: isEco ? 60 : 120 },
          children: toRuns(spans, { bold: true, size: isUltra ? 34 : 32 }),
        }),
      ];
    }
    if (block.type === 'h2') {
      return [
        new Paragraph({
          heading: isEco ? undefined : HeadingLevel.HEADING_2,
          alignment: alignmentOf(block),
          spacing: spacingOf(block) ?? { before: isEco ? 100 : 200, after: isEco ? 50 : 100 },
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
          spacing: spacingOf(block) ?? { after: isEco ? 40 : 80, ...lineSpacing },
          children: toRuns(label ? [{ ...spans[0], underline: undefined, text: label }, ...spans] : spans, { size: 22 }),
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
      const tableWidth = (paperSize?.width ?? 11906) - leftMargin - rightMargin;
      const shares = block.columnWidths ?? new Array<number>(columns).fill(1);
      const totalShare = shares.reduce((sum, share) => sum + share, 0);
      const widths = shares.map((share) => Math.floor(paper ? Math.min(twips(share), (share / totalShare) * tableWidth) : (share / totalShare) * tableWidth));
      return [
        new Table({
          width: paper && block.columnWidths
            ? { size: Math.min(tableWidth, twips(totalShare)), type: WidthType.DXA }
            : { size: 100, type: WidthType.PERCENTAGE },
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
                      margins: paper ? { top: 20, bottom: 20, left: 50, right: 50 } : { top: 60, bottom: 60, left: 100, right: 100 },
                      shading: cell.header && !isEco ? { fill: 'F1F5F9' } : undefined,
                      children: [
                        new Paragraph({
                          alignment: cell.align,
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
    if (block.type === 'image' && block.bytes) {
      const room = paper ? paper.size[0] - (leftMargin + rightMargin) / 20 : 451;
      const scale = Math.min(1, room / (block.width || 1), 600 / (block.height || 1)) * (96 / 72);
      return [
        new Paragraph({
          alignment: alignmentOf(block),
          indent: block.place?.left ? { left: twips(block.place.left) } : undefined,
          children: [
            new ImageRun({
              type: block.format ?? 'png',
              data: block.bytes,
              transformation: { width: (block.width ?? 1) * scale, height: (block.height ?? 1) * scale },
            }),
          ],
        }),
      ];
    }
    const line = { style: BorderStyle.SINGLE, color: 'BFC9D6' };
    if (block.type === 'hr') return [new Paragraph({ border: { bottom: { ...line, size: 6, space: 1 } }, spacing: { after: 140 } })];
    return [
      new Paragraph({
        ...(block.quote && { indent: { left: 360 * block.quote }, border: { left: { ...line, size: 18, space: 10 } } }),
        alignment: alignmentOf(block),
        ...(block.place && { indent: indentOf(block.place) }),
        spacing: spacingOf(block) ?? { after: isEco ? 80 : 140, ...lineSpacing },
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
            ...(paperSize && { size: paperSize }),
            margin: {
              top: topMargin,
              right: rightMargin,
              bottom: topMargin,
              left: leftMargin,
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
      el.onerror = () => reject(new FileError(t('Could not decode image: {name}', { name: file.name })));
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
    if (!uprightCtx) throw new AppError(t('Canvas unavailable.'));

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
      if (!outCtx) throw new AppError(t('Canvas unavailable.'));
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
    throw new AppError(t('Choose at least one file to convert.'));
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
          : await embedNow(pdfDoc.embedPng(decoded.bytes));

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
    const blob = await savePdf(pdfDoc);
    onProgress?.(100, t('Done'));
    return {
      blob,
      fileName: files.length > 1 && !isRenamed(primary) ? `${baseName}-images.pdf` : `${baseName}.pdf`,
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
          el.onerror = () => reject(new FileError(t('Could not decode image: {name}', { name: file.name })));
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
          if (!ctx) throw new AppError(t('Canvas unavailable.'));
          if (docProfile.highPrecisionAssets) {
            ctx.imageSmoothingEnabled = true;
            ctx.imageSmoothingQuality = 'high';
          }
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
        } else {
          const ctx = canvas.getContext('2d');
          if (!ctx) throw new AppError(t('Canvas unavailable.'));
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
          fileIndex: i,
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

    const zippedFiles: ConversionOutput['zippedFiles'] = [];
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      onProgress?.(
        Math.round(10 + (i / files.length) * 80),
        t('Converting image {n} of {total}...', { n: i + 1, total: files.length })
      );
      const outBlob = await convertSingleImageViaCanvas(file);
      zippedFiles.push({ fileName: formatConvertedImageFileName(file.name, ext, usedNames), blob: outBlob, fileIndex: i });
      await yieldToMain();
    }

    onProgress?.(94, t('Packaging ZIP archive...'));
    const zipBlob = await zipFiles(zippedFiles);
    onProgress?.(100, t('Done'));
    return {
      blob: zipBlob,
      fileName: `${baseName}-${ext}-images.zip`,
      mimeType: 'application/zip',
      isZip: true,
      zippedFiles,
      pageCount: files.length,
    };
  }

  // 2. PDF -> PNG / JPG
  if (sourceFormat === 'pdf' && (targetFormat === 'png' || targetFormat === 'jpg')) {
    const pdfDoc = await loadPdfJsDocument(primary);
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
        if (!ctx) throw new AppError(t('Canvas unavailable.'));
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
          if (!ctx) throw new AppError(t('Canvas unavailable.'));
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

      const zippedFiles: { fileName: string; blob: Blob }[] = [];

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
        if (!ctx) throw new AppError(t('Canvas unavailable.'));
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvas, canvasContext: ctx, viewport }).promise;
        const blob = await canvasToBlob(canvas, mime, quality);
        zippedFiles.push({ fileName: formatPageImageFileName(baseName, i, total, ext), blob });
        releaseCanvas(canvas);
        page.cleanup();
        if (docProfile.aggressiveCleanup) {
          await pdfDoc.cleanup();
        }
        await yieldToMain();
      }

      onProgress?.(94, t('Packaging ZIP archive...'));
      const zipBlob = await zipFiles(zippedFiles);
      onProgress?.(100, t('Done'));
      return {
        blob: zipBlob,
        fileName: `${baseName}-${ext}-pages.zip`,
        mimeType: 'application/zip',
        isZip: true,
        zippedFiles,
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
        throw new AppError(t('No tabular or text data could be extracted from this PDF.'));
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

    const { pages: pagesLines, missingPictures, pageSize, margins } = await extractPdfStructuredPages(
      primary,
      onProgress,
      docProfile,
      targetFormat === 'md' && docProfile.textFirst ? 'txt' : targetFormat
    );
    const note =
      [
        describeEmptyPages(pagesLines.filter((lines) => lines.every((line) => line.table?.type === 'image')).length, pagesLines.length),
        missingPictures > 0 &&
          t('Left out: {parts}.', { parts: t(missingPictures === 1 ? '{n} picture' : '{n} pictures', { n: missingPictures }) }),
      ]
        .filter(Boolean)
        .join(' ') || undefined;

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
        : splitBlocksByPage(pagesLines).map(blocksToMarkdown).join('\n\n---\n\n').trim();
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
    const docxBlob = await blocksToDocxBlob(blocks, docProfile, pageSize && margins && { size: pageSize, margins });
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
          await readWordDocument(zip),
          baseName,
          (pdfDoc, bytes, path) => embedOfficePicture(pdfDoc, bytes, path, docProfile),
          onProgress
        );
        onProgress?.(100, t('Done'));
        return { blob, fileName: `${baseName}.pdf`, mimeType: 'application/pdf', pageCount, note };
      } catch (error) {
        if (error instanceof JobStopped) throw error;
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
        throw new AppError(t('This Word document contains no readable text.'));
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
    const htmlResult = await mammoth.convertToHtml({ arrayBuffer }, targetFormat === 'html' ? WORD_TO_HTML : undefined);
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
  .center { text-align: center; }
  .right { text-align: right; }
  .justify { text-align: justify; }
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
      throw new AppError(t('This Word document contains no extractable text.'));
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
      throw new (primary.size === 0 ? FileError : AppError)(t('The uploaded text file is empty.'));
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
  table { border-collapse: collapse; margin: 1.5rem 0; }
  th, td { border: 1px solid #cbd5e1; padding: 0.5rem 0.75rem; }
  blockquote { border-left: 3px solid #cbd5e1; margin-left: 0; padding-left: 1rem; }
  img { max-width: 100%; height: auto; }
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
      let result = await renderBlocksToPdfBlob(blocks, baseName, onProgress, docProfile);
      if (result.lostLetters && !docProfile.skipGraphics && !blocks.some((block) => block.type === 'image')) {
        // The pages made from Word files can show emoji, Chinese letters and the like.
        const zip = await JSZip.loadAsync(await blocksToDocxBlob(blocks, docProfile));
        result = { lostLetters: false, ...(await renderWordToPdf(zip, await readWordDocument(zip), baseName, async () => null, onProgress)) };
      }
      const { blob, pageCount, note } = result;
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
    let rawBuf: ArrayBuffer | null = null;
    if (sourceFormat === 'csv') {
      workbook = readCsvForDisplay(await readTextFile(primary));
    } else {
      rawBuf = await primary.arrayBuffer();
      const zip = await JSZip.loadAsync(rawBuf).catch(() => null);
      if (zip) refuseIfHuge(zip);
      if (await isDamagedZip(rawBuf, zip)) throw unreadableOfficeFile(primary.name);
      try {
        workbook = readWorkbookForDisplay(rawBuf);
      } catch (err) {
        throw unreadableOfficeFile(primary.name, err);
      }
    }

    interface ParsedSheet {
      name: string;
      rows: string[][];
      maxCols: number;
    }

    const parsedSheets: ParsedSheet[] = [];
    let hiddenParts = removeHiddenRowsAndColumns(workbook);
    const formulaNote = () =>
      workbook.emptyFormulas &&
      t(
        workbook.emptyFormulas === 1
          ? '{n} formula cell is empty in the PDF, because this file was saved without the results. Open it in Excel, save it, then convert it again.'
          : '{n} formula cells are empty in the PDF, because this file was saved without the results. Open it in Excel, save it, then convert it again.',
        { n: workbook.emptyFormulas }
      );
    const hiddenNote = () =>
      hiddenParts &&
      t('Hidden sheets, rows or columns were left out, as when printing from Excel. Unhide them first if you want them in the PDF.');

    // Only .xlsx files tell how their cells look; Eco quality keeps to plain tables.
    if (sourceFormat === 'xlsx' && rawBuf && !docProfile.skipGraphics) {
      try {
        const zip = await JSZip.loadAsync(rawBuf);
        const sheets = await readSheetsForPdf(zip, workbook, docProfile.tier === 'pro' || docProfile.tier === 'ultra');
        if (sheets) {
          rawBuf = null;
          const { blob, pageCount, note } = await renderWordToPdf(
            zip, sheets.doc, baseName, (pdfDoc, bytes, path) => embedOfficePicture(pdfDoc, bytes, path, docProfile), onProgress
          );
          hiddenParts ||= !!workbook.Workbook?.Sheets?.some((sheet) => sheet.Hidden);
          onProgress?.(100, t('Done'));
          return {
            blob,
            fileName: `${baseName}.pdf`,
            mimeType: 'application/pdf',
            pageCount,
            note:
              [
                formulaNote(),
                note,
                sheets.hasRules && t('Colours that Excel adds by itself (conditional formatting) were left out.'),
                hiddenNote(),
              ]
                .filter(Boolean)
                .join(' ') || undefined,
          };
        }
      } catch (error) {
        if (error instanceof JobStopped) throw error;
        // Better a plain table with all the text than no PDF.
        console.error('Could not keep the look of this spreadsheet:', error);
      }
    }
    rawBuf = null;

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
      throw new AppError(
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
          formulaNote(),
          lostLettersNote(),
          workbook.hasPictures && t('Charts, pictures and text boxes in the spreadsheet were left out.'),
          hiddenNote(),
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

    const { doc, slideCount, hidden, simplified, previewText } = await readSlides(zip, docProfile.skipGraphics, onProgress);
    const { blob, note } = await renderWordToPdf(
      zip, doc, baseName, (pdfDoc, bytes, path) => embedOfficePicture(pdfDoc, bytes, path, docProfile), onProgress
    );
    onProgress?.(100, t('Done'));
    return {
      blob,
      fileName: `${baseName}.pdf`,
      mimeType: 'application/pdf',
      pageCount: slideCount,
      previewText: previewText || undefined,
      note:
        [
          note,
          simplified > 0 &&
            t(simplified === 1 ? '{n} drawn shape shows as a plain box.' : '{n} drawn shapes show as a plain box.', { n: simplified }),
          hidden > 0 &&
            t(
              hidden === 1
                ? 'The PDF includes {n} hidden slide. Delete them first if others should not see them.'
                : 'The PDF includes {n} hidden slides. Delete them first if others should not see them.',
              { n: hidden }
            ),
        ]
          .filter(Boolean)
          .join(' ') || undefined,
    };
  }

  throw new AppError(t('Conversion from {from} to {to} is not supported.', {
      from: sourceFormat.toUpperCase(),
      to: targetFormat.toUpperCase(),
    }));
}
