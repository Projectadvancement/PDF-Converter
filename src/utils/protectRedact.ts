import { PDFDocument, type PDFPage, PageSizes, StandardFonts, rgb } from 'pdf-lib';
import type * as pdfjsTypes from 'pdfjs-dist';
import type { ProtectOutputResult } from './protectExtras';

export type RedactPatternKind = 'email' | 'phone' | 'id-card';
export type RedactSource = 'draw' | 'search' | RedactPatternKind;

export interface RedactBox {
  id: string;
  pageNumber: number; // 1-indexed
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  source: RedactSource;
  label: string;
  enabled: boolean;
}

export interface VisualTextSpan {
  str: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
}

export interface TextLineSegment {
  charStart: number;
  charEnd: number;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  text: string;
}

export interface ExtractedTextLine {
  pageNumber: number;
  text: string;
  segments: TextLineSegment[];
}

export interface PageExtractedLines {
  pageNumber: number;
  lines: ExtractedTextLine[];
}

export function clampRedactBoxRect(rect: {
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
}): { xPct: number; yPct: number; wPct: number; hPct: number } {
  const wPct = Math.min(0.98, Math.max(0.01, rect.wPct));
  const hPct = Math.min(0.98, Math.max(0.01, rect.hPct));
  const xPct = Math.min(1 - wPct, Math.max(0, rect.xPct));
  const yPct = Math.min(1 - hPct, Math.max(0, rect.yPct));
  return { xPct, yPct, wPct, hPct };
}

export function resizeRedactBoxRect(
  startRect: { xPct: number; yPct: number; wPct: number; hPct: number },
  deltaXPct: number,
  deltaYPct: number
): { xPct: number; yPct: number; wPct: number; hPct: number } {
  const minSize = 0.015;
  const maxW = Math.max(minSize, 1 - startRect.xPct);
  const maxH = Math.max(minSize, 1 - startRect.yPct);
  return {
    xPct: startRect.xPct,
    yPct: startRect.yPct,
    wPct: Math.min(maxW, Math.max(minSize, startRect.wPct + deltaXPct)),
    hPct: Math.min(maxH, Math.max(minSize, startRect.hPct + deltaYPct)),
  };
}

export function applyAffinePoint(
  m: readonly number[],
  x: number,
  y: number
): { x: number; y: number } {
  return {
    x: m[0] * x + m[2] * y + m[4],
    y: m[1] * x + m[3] * y + m[5],
  };
}

export function mapPdfTextItemToVisualSpan(
  item: { str: string; transform: readonly number[]; width: number; height: number },
  viewportTransform: readonly number[],
  viewportWidth: number,
  viewportHeight: number
): VisualTextSpan | null {
  if (!item.str || viewportWidth <= 0 || viewportHeight <= 0) return null;

  const [ta, tb, tc, td, te, tf] = item.transform;
  const baseLen = Math.hypot(ta, tb) || 1;
  const ux = ta / baseLen;
  const uy = tb / baseLen;

  const ascLen = Math.hypot(tc, td);
  const ax = ascLen > 0.001 ? tc / ascLen : -uy;
  const ay = ascLen > 0.001 ? td / ascLen : ux;

  const spanW = Math.max(2, item.width || baseLen * item.str.length * 0.5);
  const spanH = Math.max(item.height || 0, ascLen, baseLen, 6);

  const descOffset = -0.22 * spanH;
  const ascOffset = 0.86 * spanH;

  const c0 = applyAffinePoint(viewportTransform, te + ax * descOffset, tf + ay * descOffset);
  const c1 = applyAffinePoint(
    viewportTransform,
    te + ux * spanW + ax * descOffset,
    tf + uy * spanW + ay * descOffset
  );
  const c2 = applyAffinePoint(viewportTransform, te + ax * ascOffset, tf + ay * ascOffset);
  const c3 = applyAffinePoint(
    viewportTransform,
    te + ux * spanW + ax * ascOffset,
    tf + uy * spanW + ay * ascOffset
  );

  const minX = Math.min(c0.x, c1.x, c2.x, c3.x);
  const maxX = Math.max(c0.x, c1.x, c2.x, c3.x);
  const minY = Math.min(c0.y, c1.y, c2.y, c3.y);
  const maxY = Math.max(c0.y, c1.y, c2.y, c3.y);

  const xPct = Math.min(0.99, Math.max(0, minX / viewportWidth));
  const yPct = Math.min(0.99, Math.max(0, minY / viewportHeight));
  const wPct = Math.min(1 - xPct, Math.max(0.004, (maxX - minX) / viewportWidth));
  const hPct = Math.min(1 - yPct, Math.max(0.008, (maxY - minY) / viewportHeight));

  return {
    str: item.str,
    xPct,
    yPct,
    wPct,
    hPct,
  };
}

export function buildTextLinesFromSpans(
  pageNumber: number,
  spans: VisualTextSpan[]
): ExtractedTextLine[] {
  const nonEmpty = spans.filter((s) => s.str.length > 0);
  if (nonEmpty.length === 0) return [];

  const sorted = [...nonEmpty].sort((a, b) => {
    const ay = a.yPct + a.hPct * 0.5;
    const by = b.yPct + b.hPct * 0.5;
    if (Math.abs(ay - by) > Math.max(a.hPct, b.hPct) * 0.45) {
      return ay - by;
    }
    return a.xPct - b.xPct;
  });

  const clusters: VisualTextSpan[][] = [];
  for (const span of sorted) {
    const spanCy = span.yPct + span.hPct * 0.5;
    const targetCluster = clusters.find((cluster) => {
      const ref = cluster[0];
      const refCy = ref.yPct + ref.hPct * 0.5;
      const tol = Math.max(ref.hPct, span.hPct) * 0.55;
      return Math.abs(spanCy - refCy) <= tol;
    });
    if (targetCluster) {
      targetCluster.push(span);
    } else {
      clusters.push([span]);
    }
  }

  return clusters.map((cluster) => {
    cluster.sort((a, b) => a.xPct - b.xPct);
    let lineText = '';
    const segments: TextLineSegment[] = [];

    for (let i = 0; i < cluster.length; i++) {
      const span = cluster[i];
      if (i > 0) {
        const prev = cluster[i - 1];
        const prevRight = prev.xPct + prev.wPct;
        const gap = span.xPct - prevRight;
        const avgCharW = prev.wPct / Math.max(1, prev.str.length);
        const endsWithSpace = lineText.endsWith(' ');
        const startsWithSpace = span.str.startsWith(' ');
        if (!endsWithSpace && !startsWithSpace && gap > Math.max(0.0025, avgCharW * 0.35)) {
          lineText += ' ';
        }
      }
      const charStart = lineText.length;
      lineText += span.str;
      const charEnd = lineText.length;
      segments.push({
        charStart,
        charEnd,
        xPct: span.xPct,
        yPct: span.yPct,
        wPct: span.wPct,
        hPct: span.hPct,
        text: span.str,
      });
    }

    return {
      pageNumber,
      text: lineText,
      segments,
    };
  });
}

function estimateCharAdvance(ch: string): number {
  if (ch === ' ') return 0.28;
  if ("iIljtfr.,:;!|'()[]{}".includes(ch)) return 0.32;
  if ('1/\\-'.includes(ch)) return 0.42;
  if ('MWwm@%&#'.includes(ch)) return 0.88;
  if (ch >= 'A' && ch <= 'Z') return 0.68;
  if (ch >= '0' && ch <= '9') return 0.56;
  return 0.52;
}

export function extractRectForLineMatch(
  line: ExtractedTextLine,
  matchStart: number,
  matchEnd: number
): { xPct: number; yPct: number; wPct: number; hPct: number } | null {
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;

  for (const seg of line.segments) {
    if (seg.charEnd <= matchStart || seg.charStart >= matchEnd) continue;
    const text = seg.text;
    const segLen = Math.max(1, text.length);
    const localStart = Math.max(0, Math.min(segLen, matchStart - seg.charStart));
    const localEnd = Math.max(0, Math.min(segLen, matchEnd - seg.charStart));

    let totalWeight = 0;
    let startWeight = 0;
    let endWeight = 0;
    for (let i = 0; i < segLen; i++) {
      const w = estimateCharAdvance(text[i] ?? 'a');
      if (i < localStart) startWeight += w;
      if (i < localEnd) endWeight += w;
      totalWeight += w;
    }

    const denom = totalWeight > 0 ? totalWeight : segLen;
    const fracStart = Math.max(0, Math.min(1, startWeight / denom));
    const fracEnd = Math.max(0, Math.min(1, endWeight / denom));

    const sx = seg.xPct + fracStart * seg.wPct;
    const ex = seg.xPct + fracEnd * seg.wPct;

    minX = Math.min(minX, sx);
    maxX = Math.max(maxX, ex);
    minY = Math.min(minY, seg.yPct);
    maxY = Math.max(maxY, seg.yPct + seg.hPct);
  }

  if (!Number.isFinite(minX) || !Number.isFinite(maxX) || maxX <= minX) {
    return null;
  }

  const padX = 0.0045;
  const padY = 0.0025;
  const xPct = Math.max(0, minX - padX);
  const yPct = Math.max(0, minY - padY);
  const wPct = Math.min(1 - xPct, Math.max(0.01, maxX - minX + padX * 2));
  const hPct = Math.min(1 - yPct, Math.max(0.012, maxY - minY + padY * 2));
  return { xPct, yPct, wPct, hPct };
}

export function findSearchMatchesInDocumentLines(
  pages: PageExtractedLines[],
  query: string
): RedactBox[] {
  const cleanQuery = query.trim();
  if (!cleanQuery) return [];

  const lowerQuery = cleanQuery.toLowerCase();
  const matches: RedactBox[] = [];
  let seq = 0;

  for (const page of pages) {
    for (const line of page.lines) {
      const lowerLine = line.text.toLowerCase();
      let fromIdx = 0;
      while (fromIdx <= lowerLine.length - lowerQuery.length) {
        const hitIdx = lowerLine.indexOf(lowerQuery, fromIdx);
        if (hitIdx === -1) break;
        const matchEnd = hitIdx + lowerQuery.length;
        const rect = extractRectForLineMatch(line, hitIdx, matchEnd);
        if (rect) {
          seq++;
          matches.push({
            id: `search-${page.pageNumber}-${seq}-${Math.random().toString(36).slice(2, 6)}`,
            pageNumber: page.pageNumber,
            ...rect,
            source: 'search',
            label: line.text.slice(hitIdx, matchEnd),
            enabled: true,
          });
        }
        fromIdx = matchEnd;
      }
    }
  }

  return matches;
}

const EMAIL_REGEX = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g;
const PHONE_REGEX =
  /(?<![\d-])(?:\+?\d{1,3}[\s.-]?)?(?:\(\d{2,4}\)|\d{2,4})[\s.-]?\d{3,4}[\s.-]?\d{4}(?![\d-])/g;
const SSN_OR_ID_REGEX =
  /(?:\b\d{3}[-\s]\d{2}[-\s]\d{4}\b|\b(?:\d{4}[-\s]?){3}\d{1,4}\b|\b(?:ID|PASSPORT|ACCT|TIN|EIN|DL)[-:\s#]*[A-Z0-9-]{5,14}\b)/gi;

export function detectSmartPatternsInDocumentLines(
  pages: PageExtractedLines[],
  kind: RedactPatternKind
): RedactBox[] {
  const matches: RedactBox[] = [];
  let seq = 0;

  for (const page of pages) {
    for (const line of page.lines) {
      const regex =
        kind === 'email'
          ? new RegExp(EMAIL_REGEX.source, 'g')
          : kind === 'phone'
            ? new RegExp(PHONE_REGEX.source, 'g')
            : new RegExp(SSN_OR_ID_REGEX.source, 'gi');

      let m: RegExpExecArray | null;
      while ((m = regex.exec(line.text)) !== null) {
        const raw = m[0];
        if (kind === 'phone') {
          const digits = raw.replace(/\D/g, '');
          if (digits.length < 7 || digits.length > 15) continue;
        }
        if (kind === 'id-card') {
          const digits = raw.replace(/\D/g, '');
          const isExplicitPrefixedId = /^(?:ID|PASSPORT|ACCT|TIN|EIN|DL)/i.test(raw);
          const isSsn = /^\d{3}[-\s]\d{2}[-\s]\d{4}$/.test(raw);
          if (!isExplicitPrefixedId && !isSsn && (digits.length < 13 || digits.length > 19)) {
            continue;
          }
        }

        const rect = extractRectForLineMatch(line, m.index, m.index + raw.length);
        if (rect) {
          seq++;
          matches.push({
            id: `${kind}-${page.pageNumber}-${seq}-${Math.random().toString(36).slice(2, 6)}`,
            pageNumber: page.pageNumber,
            ...rect,
            source: kind,
            label: raw.trim(),
            enabled: true,
          });
        }
      }
    }
  }

  return matches;
}

export async function extractDocumentTextLines(
  pdfjsDoc: pdfjsTypes.PDFDocumentProxy
): Promise<PageExtractedLines[]> {
  const result: PageExtractedLines[] = [];

  for (let p = 1; p <= pdfjsDoc.numPages; p++) {
    const page = await pdfjsDoc.getPage(p);
    try {
      const viewport = page.getViewport({ scale: 1 });
      const textContent = await page.getTextContent();
      const spans: VisualTextSpan[] = [];
      for (const item of textContent.items) {
        if (!('str' in item) || !item.str) continue;
        const mapped = mapPdfTextItemToVisualSpan(
          item,
          viewport.transform,
          viewport.width,
          viewport.height
        );
        if (mapped) spans.push(mapped);
      }
      result.push({
        pageNumber: p,
        lines: buildTextLinesFromSpans(p, spans),
      });
    } finally {
      page.cleanup();
    }
  }

  return result;
}

/**
 * TRUE permanent pixel-level redaction:
 * - Pages containing enabled redaction boxes are rendered onto an offscreen canvas at 2.0x scale,
 *   painted over with solid #000000 rectangles directly in pixels, and replaced in pdf-lib with
 *   the flattened image (zero underlying text or Ctrl+F data left underneath).
 * - Pages with NO enabled redaction boxes remain completely untouched original vector pages.
 */
/**
 * Swaps a page for a blank one. removePage() alone only unlinks the page: its object, with the
 * original text, stays in the file, and links on other pages can still point at it. So the old
 * object is emptied too.
 */
export function replaceWithBlankPage(
  pdfDoc: PDFDocument,
  pageIndex: number,
  width: number,
  height: number
): PDFPage {
  const originalPageRef = pdfDoc.getPage(pageIndex).ref;
  pdfDoc.removePage(pageIndex);
  pdfDoc.context.assign(
    originalPageRef,
    pdfDoc.context.obj({ Type: 'Page', MediaBox: [0, 0, width, height] })
  );
  return pdfDoc.insertPage(pageIndex, [width, height]);
}

/**
 * pdf-lib saves every object it ever loaded, reachable or not. Copying the visible pages into a
 * fresh document leaves hidden leftovers (and the source's author/title metadata) behind.
 */
export async function saveVisiblePagesOnly(pdfDoc: PDFDocument): Promise<Uint8Array> {
  const cleanDoc = await PDFDocument.create();
  const keptPages = await cleanDoc.copyPages(pdfDoc, pdfDoc.getPageIndices());
  keptPages.forEach((page) => cleanDoc.addPage(page));
  return cleanDoc.save({ useObjectStreams: true });
}

export async function applyRedactionsToPdf(
  sourceFile: File,
  boxes: RedactBox[],
  pdfjsLib: typeof pdfjsTypes,
  onProgress?: (pct: number, msg: string) => void
): Promise<ProtectOutputResult> {
  const enabledBoxes = boxes.filter((b) => b.enabled);
  if (enabledBoxes.length === 0) {
    throw new Error('Draw, search, or detect at least one redaction box before applying.');
  }

  onProgress?.(8, 'Loading PDF in memory...');
  const srcBytes = await sourceFile.arrayBuffer();
  const pdfDoc = await PDFDocument.load(srcBytes, { ignoreEncryption: true });
  const totalPages = pdfDoc.getPageCount();

  const boxesByPage = new Map<number, RedactBox[]>();
  for (const box of enabledBoxes) {
    if (box.pageNumber < 1 || box.pageNumber > totalPages) continue;
    const list = boxesByPage.get(box.pageNumber) ?? [];
    list.push(box);
    boxesByPage.set(box.pageNumber, list);
  }

  if (boxesByPage.size === 0) {
    throw new Error('No valid pages selected for redaction.');
  }

  const loadingTask = pdfjsLib.getDocument({
    data: new Uint8Array(srcBytes),
    useSystemFonts: true,
  });

  let pdfjsDoc: pdfjsTypes.PDFDocumentProxy | null = null;
  let stampedPages = 0;

  try {
    pdfjsDoc = await loadingTask.promise;
    const sortedPageNums = Array.from(boxesByPage.keys()).sort((a, b) => a - b);

    for (let idx = 0; idx < sortedPageNums.length; idx++) {
      const pageNumber = sortedPageNums[idx];
      const pageBoxes = boxesByPage.get(pageNumber) ?? [];
      if (pageBoxes.length === 0) continue;

      onProgress?.(
        Math.round(18 + ((idx + 1) / Math.max(1, sortedPageNums.length)) * 68),
        `Permanently redacting page ${pageNumber} of ${totalPages}...`
      );

      const pageIndex = pageNumber - 1;
      const pdfjsPage = await pdfjsDoc.getPage(pageNumber);
      const offscreen = document.createElement('canvas');

      try {
        const baseViewport = pdfjsPage.getViewport({ scale: 1 });
        const uprightW = Math.max(1, baseViewport.width);
        const uprightH = Math.max(1, baseViewport.height);

        const renderViewport = pdfjsPage.getViewport({ scale: 2.0 });
        offscreen.width = Math.max(1, Math.round(renderViewport.width));
        offscreen.height = Math.max(1, Math.round(renderViewport.height));

        const ctx = offscreen.getContext('2d', { alpha: false });
        if (!ctx) throw new Error('Canvas 2D context unavailable.');

        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, offscreen.width, offscreen.height);

        await pdfjsPage.render({
          canvas: offscreen,
          canvasContext: ctx,
          viewport: renderViewport,
        }).promise;

        // Paint solid #000000 rectangles directly over canvas pixels
        ctx.fillStyle = '#000000';
        for (const box of pageBoxes) {
          const rx = Math.floor(box.xPct * offscreen.width);
          const ry = Math.floor(box.yPct * offscreen.height);
          const rw = Math.max(2, Math.ceil(box.wPct * offscreen.width));
          const rh = Math.max(2, Math.ceil(box.hPct * offscreen.height));
          ctx.fillRect(rx, ry, rw, rh);
        }

        const pngBlob = await new Promise<Blob>((resolve, reject) => {
          offscreen.toBlob(
            (b) => (b ? resolve(b) : reject(new Error('Failed to encode redacted page image.'))),
            'image/png'
          );
        });
        const pngBytes = new Uint8Array(await pngBlob.arrayBuffer());
        const embeddedPng = await pdfDoc.embedPng(pngBytes);

        const flattenedPage = replaceWithBlankPage(pdfDoc, pageIndex, uprightW, uprightH);
        flattenedPage.drawImage(embeddedPng, {
          x: 0,
          y: 0,
          width: uprightW,
          height: uprightH,
        });

        stampedPages++;
      } finally {
        pdfjsPage.cleanup();
        offscreen.width = 0;
        offscreen.height = 0;
      }
    }
  } finally {
    if (pdfjsDoc) {
      await pdfjsDoc.cleanup().catch(() => {});
    }
    await loadingTask.destroy().catch(() => {});
  }

  onProgress?.(93, 'Building permanently redacted PDF...');
  const outBytes = await saveVisiblePagesOnly(pdfDoc);
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, 'Done');

  return {
    blob: new Blob([new Uint8Array(outBytes)], { type: 'application/pdf' }),
    fileName: `${baseName}-redacted.pdf`,
    pageCount: totalPages,
    stampedPages,
  };
}

export async function createSampleRedactPdf(): Promise<File> {
  const doc = await PDFDocument.create();
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const regular = await doc.embedFont(StandardFonts.Helvetica);

  // Page 1: Contains sensitive info (Email, Phone, SSN/Card, custom phrase)
  const p1 = doc.addPage(PageSizes.A4);
  const h1 = p1.getHeight();
  p1.drawText('Employee Onboarding Record — Page 1', {
    x: 56,
    y: h1 - 72,
    size: 18,
    font: bold,
    color: rgb(0.1, 0.13, 0.2),
  });
  p1.drawText('Applicant Email: alice.mercer@acme-corp.com', {
    x: 56,
    y: h1 - 120,
    size: 12,
    font: regular,
    color: rgb(0.15, 0.2, 0.28),
  });
  p1.drawText('Direct Phone: (415) 555-0192', {
    x: 56,
    y: h1 - 146,
    size: 12,
    font: regular,
    color: rgb(0.15, 0.2, 0.28),
  });
  p1.drawText('Tax ID / Card: 123-45-6789  |  4111-2222-3333-4444', {
    x: 56,
    y: h1 - 172,
    size: 12,
    font: regular,
    color: rgb(0.15, 0.2, 0.28),
  });
  p1.drawText('Internal Note: SECRET-COMPENSATION-TIER-9', {
    x: 56,
    y: h1 - 210,
    size: 12,
    font: bold,
    color: rgb(0.65, 0.1, 0.15),
  });

  // Page 2: Public summary page (can remain crisp vector if no boxes added)
  const p2 = doc.addPage(PageSizes.A4);
  const h2 = p2.getHeight();
  p2.drawText('Public Policy Summary — Page 2', {
    x: 56,
    y: h2 - 72,
    size: 18,
    font: bold,
    color: rgb(0.1, 0.13, 0.2),
  });
  p2.drawText('This page contains no sensitive fields and stays crisp selectable vector text.', {
    x: 56,
    y: h2 - 115,
    size: 12,
    font: regular,
    color: rgb(0.25, 0.3, 0.38),
  });

  const bytes = await doc.save();
  return new File([new Uint8Array(bytes)], 'sample-redact-record.pdf', {
    type: 'application/pdf',
  });
}
