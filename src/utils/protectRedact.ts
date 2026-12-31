import { PDFDocument, type PDFPage, PageSizes, StandardFonts, rgb } from 'pdf-lib';
import type * as pdfjsTypes from 'pdfjs-dist';
import { AppError } from './errorText';
import { limitRenderScale } from './formatters';
import { copyPagesInto } from './copyPages';
import { brokenSignatureNote, isSigned, loadPdfForEditing, savePdf } from './loadPdf';
import { getPageText } from './pageText';
import type { ProtectOutputResult } from './protectExtras';
import { t } from './i18n';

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

interface Point {
  x: number;
  y: number;
}

/** What is needed to find single letters inside a piece of text. */
export interface TextLayout {
  /** Start and end of the text along its lower edge, then along its upper edge (0..1 of the page). */
  corners: [Point, Point, Point, Point];
  fontName: string;
  /** Full width, counted in letter sizes. */
  widthEm: number;
  /** False for right-to-left and vertical text: the order of its letters is not their position. */
  splittable: boolean;
}

export interface VisualTextSpan {
  str: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  layout?: TextLayout;
}

export interface TextLineSegment {
  charStart: number;
  charEnd: number;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  text: string;
  layout?: TextLayout;
}

export interface ExtractedTextLine {
  pageNumber: number;
  text: string;
  segments: TextLineSegment[];
  /** Set for words that are not printed on the page: what a comment says, or where a link leads. */
  behind?: 'comment' | 'link';
}

/** Real letter widths, in letter sizes, by font name and letter. */
export type LetterWidths = Map<string, Map<string, number>>;

/** A letter as drawn: the start and end of its place on the baseline, as fractions of the page. */
export interface DrawnLetter {
  text: string;
  from: Point;
  to: Point;
  /** "RRGGBB", when it is one plain colour. */
  color?: string;
}

export interface PageExtractedLines {
  pageNumber: number;
  lines: ExtractedTextLine[];
  letterWidths?: LetterWidths;
  drawnLetters?: DrawnLetter[];
}

export function clampRedactBoxRect(rect: {
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
}): { xPct: number; yPct: number; wPct: number; hPct: number } {
  const wPct = Math.min(1, Math.max(0.002, rect.wPct));
  const hPct = Math.min(1, Math.max(0.002, rect.hPct));
  const xPct = Math.min(1 - wPct, Math.max(0, rect.xPct));
  const yPct = Math.min(1 - hPct, Math.max(0, rect.yPct));
  return { xPct, yPct, wPct, hPct };
}

/**
 * Leaves out boxes that would hide nothing new. A box is only dropped when another one covers it
 * completely, or when the person switched that very box off: "Hoan" must not be skipped after "Hoa".
 */
export function onlyNewBoxes(existing: RedactBox[], incoming: RedactBox[]): RedactBox[] {
  const near = 0.0005;
  const added: RedactBox[] = [];
  for (const box of incoming) {
    const isHidden = [...existing, ...added].some((other) => {
      if (other.pageNumber !== box.pageNumber || other.source !== box.source) return false;
      const gaps = [
        box.xPct - other.xPct,
        box.yPct - other.yPct,
        other.xPct + other.wPct - (box.xPct + box.wPct),
        other.yPct + other.hPct - (box.yPct + box.hPct),
      ];
      return gaps.every((gap) => (other.enabled ? gap > -near : Math.abs(gap) < near));
    });
    if (!isHidden) added.push(box);
  }
  return added;
}

export function resizeRedactBoxRect(
  startRect: { xPct: number; yPct: number; wPct: number; hPct: number },
  deltaXPct: number,
  deltaYPct: number
): { xPct: number; yPct: number; wPct: number; hPct: number } {
  const minSize = 0.005;
  const maxW = Math.max(minSize, 1 - startRect.xPct);
  const maxH = Math.max(minSize, 1 - startRect.yPct);
  return {
    xPct: startRect.xPct,
    yPct: startRect.yPct,
    wPct: Math.min(maxW, Math.max(minSize, startRect.wPct + deltaXPct)),
    hPct: Math.min(maxH, Math.max(minSize, startRect.hPct + deltaYPct)),
  };
}

export function applyAffinePoint(m: readonly number[], x: number, y: number): Point {
  return {
    x: m[0] * x + m[2] * y + m[4],
    y: m[1] * x + m[3] * y + m[5],
  };
}

export function mapPdfTextItemToVisualSpan(
  item: {
    str: string;
    transform: readonly number[];
    width: number;
    height: number;
    dir?: string;
    fontName?: string;
  },
  viewportTransform: readonly number[],
  viewportWidth: number,
  viewportHeight: number
): VisualTextSpan | null {
  if (!item.str || viewportWidth <= 0 || viewportHeight <= 0) return null;

  const [ta, tb, tc, td] = item.transform;
  let [, , , , te, tf] = item.transform;
  const baseLen = Math.hypot(ta, tb) || 1;
  const ux = ta / baseLen;
  const uy = tb / baseLen;

  const ascLen = Math.hypot(tc, td);
  const ax = ascLen > 0.001 ? tc / ascLen : -uy;
  const ay = ascLen > 0.001 ? td / ascLen : ux;

  const spanW = Math.max(2, item.width || baseLen * item.str.length * 0.5);
  const spanH = Math.max(item.height || 0, ascLen, baseLen, 6);

  let descOffset = -0.22 * spanH;
  let ascOffset = 0.86 * spanH;
  if (item.dir === 'ttb') {
    // Vertical text hangs down from its starting point and is centred on it.
    te -= (ux * spanW) / 2;
    tf -= (uy * spanW) / 2;
    descOffset = -spanH - 0.15 * baseLen;
    ascOffset = 0.15 * baseLen;
  }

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
    layout: {
      corners: [c0, c1, c2, c3].map((c) => ({
        x: c.x / viewportWidth,
        y: c.y / viewportHeight,
      })) as TextLayout['corners'],
      fontName: item.fontName ?? '',
      widthEm: item.width / baseLen,
      splittable: item.dir !== 'rtl' && item.dir !== 'ttb',
    },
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
        layout: span.layout,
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

/**
 * Finds a piece of text among the letters drawn on the page. Gives the start and end of each of its
 * letters as fractions of its length, or null when the two do not agree.
 */
function locateDrawnLetters(
  { text, layout }: TextLineSegment,
  drawn: DrawnLetter[]
): Array<[number, number] | null> | null {
  if (!layout) return null;
  const [origin, end, top] = layout.corners;
  const along = { x: end.x - origin.x, y: end.y - origin.y };
  const up = { x: top.x - origin.x, y: top.y - origin.y };
  const area = along.x * up.y - along.y * up.x;
  if (!area) return null;
  const position = (p: Point) => {
    const [dx, dy] = [p.x - origin.x, p.y - origin.y];
    return { u: (dx * up.y - dy * up.x) / area, v: (along.x * dy - along.y * dx) / area };
  };

  let found = '';
  const places: Array<[number, number]> = [];
  for (const letter of drawn) {
    const from = position(letter.from);
    if (from.u < -0.05 || from.u > 1.05 || from.v < 0 || from.v > 0.5) continue;
    const to = position(letter.to);
    for (const part of letter.text) {
      found += part;
      for (let i = 0; i < part.length; i++) places.push([from.u, to.u]);
    }
  }
  const wanted = Array.from({ length: text.length }, (_, i) => text[i].normalize('NFKC').trim());
  const at = found.indexOf(wanted.join(''));
  if (at < 0) return null;
  let next = at;
  const result = wanted.map((part): [number, number] | null => {
    if (!part) return null;
    const hit = places.slice(next, next + part.length);
    next += part.length;
    return [Math.min(...hit.map((h) => h[0])), Math.max(...hit.map((h) => h[1]))];
  });
  const letters = result.filter((r) => r !== null);
  if (letters.length === 0) return null;
  const fits = Math.abs(letters[0][0]) < 0.05 && Math.abs(letters[letters.length - 1][1] - 1) < 0.05;
  return fits ? result : null;
}

/** Where the letters `from`..`to` of a piece of text start and end, as fractions of its length. */
function findLetterRange(
  segment: TextLineSegment,
  from: number,
  to: number,
  { letterWidths, drawnLetters }: Pick<PageExtractedLines, 'letterWidths' | 'drawnLetters'>
): [number, number] {
  const { text, layout } = segment;
  if (layout && !layout.splittable) return [0, 1];

  const drawn = drawnLetters && locateDrawnLetters(segment, drawnLetters);
  const picked = drawn?.slice(from, to).filter((place) => place !== null);
  if (picked?.length) {
    return [Math.min(...picked.map((p) => p[0])), Math.max(...picked.map((p) => p[1]))];
  }

  const fontWidths = layout && letterWidths?.get(layout.fontName);
  const widths = Array.from({ length: text.length }, (_, i) =>
    fontWidths?.get(text[i]) ?? estimateCharAdvance(text[i])
  );
  const natural = widths.reduce((sum, w) => sum + w, 0);
  const candidates = [widths];
  const extra = (layout?.widthEm ?? 0) - natural;
  if (fontWidths && Math.abs(extra) < natural) {
    // The PDF does not say if extra room was added to every letter or only to the spaces, so the
    // box covers both. Without extra room the results are the same.
    const spaces = text.split(' ').length - 1;
    candidates.push(widths.map((w) => w + extra / text.length));
    if (spaces) candidates.push(widths.map((w, i) => (text[i] === ' ' ? w + extra / spaces : w)));
  }

  let start = 1;
  let end = 0;
  for (const candidate of candidates) {
    const total = candidate.reduce((sum, w) => sum + w, 0);
    const before = candidate.slice(0, from).reduce((sum, w) => sum + w, 0);
    const until = candidate.slice(0, to).reduce((sum, w) => sum + w, 0);
    start = Math.min(start, before / total);
    end = Math.max(end, until / total);
  }
  return [start, end];
}

export function extractRectForLineMatch(
  line: ExtractedTextLine,
  matchStart: number,
  matchEnd: number,
  measured: Pick<PageExtractedLines, 'letterWidths' | 'drawnLetters'> = {}
): { xPct: number; yPct: number; wPct: number; hPct: number } | null {
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;

  for (const seg of line.segments) {
    if (seg.charEnd <= matchStart || seg.charStart >= matchEnd) continue;
    const segLen = Math.max(1, seg.text.length);
    const localStart = Math.max(0, Math.min(segLen, matchStart - seg.charStart));
    const localEnd = Math.max(0, Math.min(segLen, matchEnd - seg.charStart));

    const right = seg.xPct + seg.wPct;
    const bottom = seg.yPct + seg.hPct;
    const [lowStart, lowEnd, highStart, highEnd] = seg.layout?.corners ?? [
      { x: seg.xPct, y: bottom },
      { x: right, y: bottom },
      { x: seg.xPct, y: seg.yPct },
      { x: right, y: seg.yPct },
    ];
    for (const frac of findLetterRange(seg, localStart, localEnd, measured)) {
      for (const [a, b] of [
        [lowStart, lowEnd],
        [highStart, highEnd],
      ]) {
        const x = Math.min(1, Math.max(0, a.x + (b.x - a.x) * frac));
        const y = Math.min(1, Math.max(0, a.y + (b.y - a.y) * frac));
        minX = Math.min(minX, x);
        maxX = Math.max(maxX, x);
        minY = Math.min(minY, y);
        maxY = Math.max(maxY, y);
      }
    }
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

interface SearchLetter {
  key: string;
  start: number;
  end: number;
  gapBefore: boolean;
  line: ExtractedTextLine | null;
  /** Widely spaced headings read as "S E C R E T", so gaps mean nothing there. */
  spacedOut: boolean;
}

/** Letters with their accents joined, because the same accented letter can be stored in several ways. */
function toSearchLetters(text: string, line: ExtractedTextLine | null = null): SearchLetter[] {
  const letters = [...text.matchAll(/(\s*)(\S\p{M}*)/gu)].map((m, i) => ({
    key: m[2].normalize('NFC').toLowerCase(),
    start: m.index + m[1].length,
    end: m.index + m[0].length,
    gapBefore: i === 0 || m[1].length > 0,
    line,
  }));
  const gaps = letters.filter((letter) => letter.gapBefore).length;
  const spacedOut = letters.length > 3 && gaps > letters.length * 0.8;
  // Some scans read as "S u i t e  3 0 0" for only part of a line.
  const spacedParts = [...text.matchAll(/(?<!\S)\S\p{M}*(?:\s+\S\p{M}*(?!\S)){3,}/gu)];
  return letters.map((letter) => ({
    ...letter,
    spacedOut:
      spacedOut ||
      spacedParts.some((m) => letter.start >= m.index && letter.end <= m.index + m[0].length),
  }));
}

/** Finds a phrase, also where it wraps onto the next line; each line then gets its own box. */
export function findSearchMatchesInDocumentLines(
  pages: PageExtractedLines[],
  query: string
): RedactBox[] {
  const wanted = toSearchLetters(query);
  if (wanted.length === 0) return [];

  const matches: RedactBox[] = [];
  let seq = 0;

  for (const page of pages) {
    const letters = page.lines.flatMap((line) => toSearchLetters(line.text, line));
    for (let i = 0; i + wanted.length <= letters.length; i++) {
      const isMatch = wanted.every(({ key, gapBefore }, k) => {
        const letter = letters[i + k];
        return (
          letter.key === key && (k === 0 || letter.spacedOut || letter.gapBefore === gapBefore)
        );
      });
      if (!isMatch) continue;

      const hit = letters.slice(i, i + wanted.length);
      for (const line of new Set(hit.map((letter) => letter.line))) {
        if (!line) continue;
        const onLine = hit.filter((letter) => letter.line === line);
        const start = onLine[0].start;
        const end = onLine[onLine.length - 1].end;
        const rect = extractRectForLineMatch(line, start, end, page);
        if (rect) {
          seq++;
          matches.push({
            id: `search-${page.pageNumber}-${seq}-${Math.random().toString(36).slice(2, 6)}`,
            pageNumber: page.pageNumber,
            ...rect,
            source: 'search',
            label: line.text.slice(start, end),
            enabled: true,
          });
        }
      }
      i += wanted.length - 1;
    }
  }

  return matches;
}

const EMAIL_REGEX = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g;
// The second form is for numbers that end in a short group: 0912 345 678, 0171 123 45 67, 0912.34.56.78 or 091 2345 678.
const PHONE_REGEX =
  /(?<![\d-])(?:(?:\+?\d{1,3}[\s.-]?)?(?:\(\d{2,4}\)|\d{2,4})[\s.-]?\d{3,4}[\s.-]?\d{4}(?![\d-])|(?<!\d[\s.,])(?:\+\d{1,3}[\s.-]?|0)\d{2,3}[\s.-](?:\d{3}[\s.-](?:\d{3}|\d{2}[\s.-]\d{2})|\d{2}(?:[\s.-]\d{2}){2,3}|\d{4}[\s.-]\d{2,3})(?![\d-]))/g;

/** Papers with a personal number. A document that names one gets a closer look at all its numbers. */
const ID_PAPERS =
  'cmnd|cmtnd|cmt|cccd|ddcn|can\\s+cuoc|chung\\s+minh(?:\\s+thu)?|dinh\\s+danh|tuy\\s+than|ho\\s+chieu|passport|identity\\s+card';
const NAMES_ID_PAPER = new RegExp(`(?<![a-z])(?:${ID_PAPERS})(?![a-z])`, 'i');
/** What stands before a personal number, without accents. */
const ID_LABELS = [
  new RegExp(
    `(?<![a-z])(?:id|ssn|acct|account|stk|tai\\s+khoan|mst|ma\\s+so\\s+thue|gplx|lai\\s+xe|bang\\s+lai|bhxh|bhyt|bao\\s+hiem\\s+(?:xa\\s+hoi|y\\s+te)|${ID_PAPERS})(?![a-z])`,
    'gi'
  ),
  // Only in capitals: "tin" is Vietnamese for news, and "THÔNG TIN" for information.
  /(?<![A-Za-z]|(?:THONG|BAN)\s+)(?:TIN|EIN|DL)(?![A-Za-z])/g,
];
// At most one colon between the two, or the number belongs to the next field.
const LABELLED_ID =
  /^([^\d:;|]{0,30}?:?[^\d:;|]{0,12}?)(?<![a-z\d])(\d{3}([ .-]?)\d{3}\3\d{3}(?:\3\d{3})?|\d(?: {1,3}\d){8}(?:(?: {1,3}\d){3})?|\d{2,}(?:[ .]\d{2,}(?!\/))+(?:-\d+)?|(?=[a-z-]*\d)[a-z\d]+(?:-[a-z\d]+)*)(?![a-z\d]|[.,/-]\d)/i;
/** Words that can stand right before the number, as in "Passport No. 123". */
const ONLY_NUMBER_WORDS = /^(?:[^a-z]|(?<![a-z])(?:so|no|nr|num|number|card|code|ca\s+nhan|cong\s+dan|nhan\s+dan)(?![a-z]))*$/i;
const DATE = /^(?:\d{1,2}([ .-])\d{1,2}\1\d{2,4}|\d{4}([ .-])\d{1,2}\2\d{1,2})$/;
const MONEY_BEFORE = /(?:[₫$€£¥]|(?<![a-z])(?:vnd|usd|eur))\s*$/i;
const MONEY_AFTER = /^\s*(?:[₫$€£¥%]|(?:d|dong|vnd|usd|eur)(?![a-z]))/i;

// Numbers known by their shape alone.
const SSN = /\b\d{3}[-\s]\d{2}[-\s]\d{4}\b/g;
const CARD = /\b(?:\d{4}[-\s]?){3}\d{1,4}\b/g;
/** Vietnamese citizen IDs have 12 digits and start with 0. */
const CITIZEN_ID = /(?<![\d.,-])0\d{2}([-\s.]?)\d{3}\1\d{3}\1\d{3}(?![\d-])/g;
/** Older Vietnamese ID cards have 9 digits and start with a province from 01 to 38. */
const OLD_ID = /(?<!\w|\d[-.,/])(?:0[1-9]|[12]\d|3[0-8])\d{7}(?!\w|[-.,/]\d)/g;
/** With gaps only when it starts with 0, because amounts are written that way too. */
const OLD_ID_IN_GROUPS = /(?<!\w|\d[-.,/\s])0\d{2}([-\s.])\d{3}\1\d{3}(?!\w|[-.,/]\d|\s\d{2,4}(?![\d./-]))/g;
/** Vietnamese passports: one capital letter, then 7 digits or, on newer ones, 8. */
const PASSPORT = /(?<![\w-])[A-Z]\d{7,8}(?![\w-])/g;
/** Only trusted in a document that names an ID paper somewhere. */
const NEAR_ID_PAPERS = [
  /(?<!\w|\d[-.,/])\d{9}(?!\w|[-.,/]\d)/g,
  /(?<!\w|\d[-.,/\s])\d{3} \d{3} \d{3}(?!\w|[-.,/]\d|\s\d{2,4}(?![\d./-]))/g,
  /(?<!\w|\d\s)\d(?: \d){8}(?:(?: \d){3})?(?!\w|\s\d)/g,
  /(?<![\w-])[A-Z]{2}\d{6,7}(?![\w-])/g,
];

/** The text without accents, and the place each of its letters came from: PDFs store "ế" as one, two or three letters. */
function dropAccents(text: string): { plain: string; from: number[] } {
  let plain = '';
  const from: number[] = [];
  for (let i = 0; i < text.length; i++) {
    const letters = text[i].normalize('NFD').replace(/\p{M}/gu, '').replace('đ', 'd').replace('Đ', 'D');
    for (let k = 0; k < letters.length; k++) from.push(i);
    plain += letters;
  }
  return { plain, from };
}

/** Start and end of every ID, card, tax, licence and account number in a line. */
function findIdNumbers(text: string, namesIdPaper: boolean): [number, number][] {
  const { plain, from } = dropAccents(text);
  const found: [number, number][] = [];
  const add = (start: number, end: number) => {
    if (!found.some(([s, e]) => start < e && end > s)) found.push([start, end]);
  };
  const isMoney = (start: number, end: number) =>
    MONEY_BEFORE.test(plain.slice(0, start)) || MONEY_AFTER.test(plain.slice(end));

  for (const label of ID_LABELS.flatMap((names) => [...plain.matchAll(names)])) {
    const after = label.index + label[0].length;
    const [, between, value] = LABELLED_ID.exec(plain.slice(after)) ?? [];
    if (!value || DATE.test(value)) continue;
    const digits = value.replace(/\D/g, '').length;
    const isClose = ONLY_NUMBER_WORDS.test(between);
    if (value.length < 5 || digits < (isClose ? 2 : 6) || digits > 20) continue;
    // "Account balance: 15.000.000" is an amount, but "CMND: 125.678.901" is not.
    const isAmount = /^(?:[1-9]\d{0,2}(?:\.\d{3})+|\d+\.\d{2})$/.test(value) && !(digits === 9 && NAMES_ID_PAPER.test(label[0]));
    const start = after + between.length;
    if (!isAmount && !isMoney(start, start + value.length)) add(start, start + value.length);
  }

  for (const shape of [SSN, CITIZEN_ID, CARD, PASSPORT, OLD_ID, OLD_ID_IN_GROUPS, ...(namesIdPaper ? NEAR_ID_PAPERS : [])]) {
    for (const { index, 0: value } of plain.matchAll(shape)) {
      const digits = value.replace(/\D/g, '');
      if (shape === CARD && (digits.length < 13 || digits.length > 19)) continue;
      // Round numbers without a name are amounts.
      if (digits.length === 9 && (/^[1-9].*000$/.test(digits) || isMoney(index, index + value.length))) continue;
      add(index, index + value.length);
    }
  }
  return found.sort((a, b) => a[0] - b[0]).map(([start, end]) => [from[start], from[end - 1] + 1]);
}

const findWith = (pattern: RegExp, text: string): [number, number][] =>
  [...text.matchAll(pattern)].map((m) => [m.index, m.index + m[0].length]);

function findPhones(text: string): [number, number][] {
  return findWith(PHONE_REGEX, text).filter(([start, end]) => {
    const digits = text.slice(start, end).replace(/\D/g, '').length;
    return digits >= 7 && digits <= 15;
  });
}

export function detectSmartPatternsInDocumentLines(
  pages: PageExtractedLines[],
  kind: RedactPatternKind
): RedactBox[] {
  const matches: RedactBox[] = [];
  let seq = 0;
  const namesIdPaper =
    kind === 'id-card' && pages.some((page) => page.lines.some(({ text }) => NAMES_ID_PAPER.test(dropAccents(text).plain)));

  for (const page of pages) {
    for (const line of page.lines) {
      // Long web addresses are full of numbers that only look like phones or IDs.
      if (line.behind === 'link' && !/^(?:mailto|tel):/i.test(line.text)) continue;
      const found =
        kind === 'email'
          ? findWith(EMAIL_REGEX, line.text)
          : kind === 'phone'
            ? findPhones(line.text)
            : findIdNumbers(line.text, namesIdPaper);

      for (const [start, end] of found) {
        const rect = extractRectForLineMatch(line, start, end, page);
        if (rect) {
          seq++;
          matches.push({
            id: `${kind}-${page.pageNumber}-${seq}-${Math.random().toString(36).slice(2, 6)}`,
            pageNumber: page.pageNumber,
            ...rect,
            source: kind,
            label: line.text.slice(start, end).trim(),
            enabled: true,
          });
        }
      }
    }
  }

  return matches;
}

/** Letter positions inside a form field are not known, so a match there covers the whole field. */
function boxToLine(
  pageNumber: number,
  text: string,
  box: number[],
  { transform, width, height }: { transform: readonly number[]; width: number; height: number }
): ExtractedTextLine {
  const a = applyAffinePoint(transform, box[0], box[1]);
  const b = applyAffinePoint(transform, box[2], box[3]);
  const clamp = (value: number) => Math.min(1, Math.max(0, value));
  const [left, right] = [clamp(Math.min(a.x, b.x) / width), clamp(Math.max(a.x, b.x) / width)];
  const [top, bottom] = [clamp(Math.min(a.y, b.y) / height), clamp(Math.max(a.y, b.y) / height)];
  return {
    pageNumber,
    text,
    segments: [
      {
        text,
        charStart: 0,
        charEnd: text.length,
        xPct: left,
        yPct: top,
        wPct: right - left,
        hPct: bottom - top,
        layout: {
          corners: [
            { x: left, y: bottom },
            { x: right, y: bottom },
            { x: left, y: top },
            { x: right, y: top },
          ],
          fontName: '',
          widthEm: 0,
          splittable: false,
        },
      },
    ],
  };
}

/** Comments and link addresses travel with a page unseen, so a word found there gets its box on the note or link. */
async function readBehindPage(
  page: pdfjsTypes.PDFPageProxy,
  viewport: pdfjsTypes.PageViewport,
  printed: ExtractedTextLine[]
): Promise<ExtractedTextLine[]> {
  const allPrinted = printed.map((line) => line.text).join('\n');
  const found: ExtractedTextLine[] = [];
  for (const annotation of await page.getAnnotations({ intent: 'any' })) {
    const { subtype, rect, url, unsafeUrl, titleObj, contentsObj } = annotation;
    if (!rect || subtype === 'Widget' || subtype === 'Popup') continue;
    const behind = subtype === 'Link' ? 'link' : 'comment';
    const text: string =
      behind === 'link'
        ? decodeAddress(unsafeUrl ?? url ?? '')
        : [titleObj?.str, contentsObj?.str].filter(Boolean).join('\n');
    // An address that is also printed gets its box there.
    if (!text || allPrinted.includes(text.replace(/^(?:mailto|tel):/i, ''))) continue;
    found.push({ ...boxToLine(page.pageNumber, text, rect, viewport), behind });
  }
  return found;
}

function decodeAddress(url: string): string {
  try {
    return decodeURIComponent(url);
  } catch {
    return url;
  }
}

export async function extractDocumentTextLines(
  pdfjsDoc: pdfjsTypes.PDFDocumentProxy
): Promise<PageExtractedLines[]> {
  const result: PageExtractedLines[] = [];

  for (let p = 1; p <= pdfjsDoc.numPages; p++) {
    const page = await pdfjsDoc.getPage(p);
    try {
      const viewport = page.getViewport({ scale: 1 });
      const spans: VisualTextSpan[] = [];
      const fieldLines: ExtractedTextLine[] = [];
      for (const item of await getPageText(page, true)) {
        if (!item.str) continue;
        if (item.box) {
          fieldLines.push(boxToLine(p, item.str, item.box, viewport));
          continue;
        }
        const mapped = mapPdfTextItemToVisualSpan(
          item,
          viewport.transform,
          viewport.width,
          viewport.height
        );
        if (mapped) spans.push(mapped);
      }
      const lines = [...buildTextLinesFromSpans(p, spans), ...fieldLines];
      result.push({ pageNumber: p, lines: [...lines, ...(await readBehindPage(page, viewport, lines))] });
    } finally {
      page.cleanup();
    }
  }

  return result;
}

/** Warns about pages that search and detection cannot look at. */
export function describeTextlessPages(pages: PageExtractedLines[]): string {
  const textless = pages.filter((page) => page.lines.every((line) => line.behind)).length;
  if (textless === 0) return '';
  if (textless === pages.length) {
    return ` ${t('This PDF has no selectable text (it looks scanned), so nothing can be found automatically. Draw the boxes by hand.')}`;
  }
  return ` ${t('{n} of {total} pages have no selectable text (scanned or blank), so check those by eye.', {
    n: textless,
    total: pages.length,
  })}`;
}

/**
 * Reads where every letter on these pages is drawn, and the letter widths of each font as a
 * fallback, so that boxes sit exactly on the text. Slow on pages with large pictures, so call it
 * only for pages that need boxes.
 */
export async function measureLetterWidths(
  pdfjsDoc: pdfjsTypes.PDFDocumentProxy,
  pages: PageExtractedLines[],
  OPS: typeof pdfjsTypes.OPS
): Promise<void> {
  for (const target of pages) {
    if (target.letterWidths) continue;
    const page = await pdfjsDoc.getPage(target.pageNumber);
    const letterWidths: LetterWidths = new Map();
    const drawnLetters: DrawnLetter[] = [];
    try {
      const { fnArray, argsArray } = await page.getOperatorList();
      const viewport = page.getViewport({ scale: 1 });
      let state = {
        ctm: viewport.transform as readonly number[],
        font: '',
        size: 0,
        charSpacing: 0,
        wordSpacing: 0,
        stretch: 1,
        leading: 0,
        rise: 0,
        color: '000000' as string | undefined,
      };
      const saved: (typeof state)[] = [];
      let textMatrix: readonly number[] = [1, 0, 0, 1, 0, 0];
      let [x, y, lineX, lineY] = [0, 0, 0, 0];
      const moveLine = (dx: number, dy: number) => {
        x = lineX += dx;
        y = lineY += dy;
      };
      const pointAt = (px: number): Point => {
        const inText = applyAffinePoint(textMatrix, px, y + state.rise);
        const p = applyAffinePoint(state.ctm, inText.x, inText.y);
        return { x: p.x / viewport.width, y: p.y / viewport.height };
      };
      const transform = (m: readonly number[]) => {
        const [a, b, c, d, e, f] = state.ctm;
        state.ctm = [
          a * m[0] + c * m[1],
          b * m[0] + d * m[1],
          a * m[2] + c * m[3],
          b * m[2] + d * m[3],
          a * m[4] + c * m[5] + e,
          b * m[4] + d * m[5] + f,
        ];
      };

      fnArray.forEach((fn, i) => {
        const args = argsArray[i];
        if (fn === OPS.save) saved.push({ ...state });
        else if (fn === OPS.paintFormXObjectBegin) {
          saved.push({ ...state });
          if (args[0]) transform(args[0]);
        } else if (fn === OPS.restore || fn === OPS.paintFormXObjectEnd) state = saved.pop() ?? state;
        else if (fn === OPS.transform) transform(args);
        else if (fn === OPS.setFont) [state.font, state.size] = args;
        else if (fn === OPS.setCharSpacing) state.charSpacing = args[0];
        else if (fn === OPS.setWordSpacing) state.wordSpacing = args[0];
        else if (fn === OPS.setHScale) state.stretch = args[0] / 100;
        else if (fn === OPS.setLeading) state.leading = args[0];
        else if (fn === OPS.setTextRise) state.rise = args[0];
        else if (fn === OPS.setFillRGBColor) state.color = /^#([0-9a-f]{6})$/i.exec(String(args[0]))?.[1].toUpperCase();
        else if (fn === OPS.setFillColorN) state.color = undefined;
        else if (fn === OPS.beginText || fn === OPS.setTextMatrix) {
          textMatrix = fn === OPS.setTextMatrix ? args[0] : [1, 0, 0, 1, 0, 0];
          x = y = lineX = lineY = 0;
        } else if (fn === OPS.moveText) moveLine(args[0], args[1]);
        else if (fn === OPS.setLeadingMoveText) {
          state.leading = -args[1];
          moveLine(args[0], args[1]);
        } else if (fn === OPS.nextLine) moveLine(0, -state.leading);
        else if (fn === OPS.showText) {
          const widths = letterWidths.get(state.font) ?? new Map<string, number>();
          letterWidths.set(state.font, widths);
          for (const glyph of args[0]) {
            if (typeof glyph === 'number') {
              x -= ((glyph * state.size) / 1000) * state.stretch;
              continue;
            }
            if (!glyph) continue;
            const from = pointAt(x);
            x += ((glyph.width * state.size) / 1000) * state.stretch;
            // One glyph can stand for several letters, such as "ﬁ".
            const letters: string = (glyph.unicode ?? '').normalize('NFKC');
            if (letters.trim()) drawnLetters.push({ text: letters.trim(), from, to: pointAt(x), color: state.color });
            x += (state.charSpacing + (glyph.isSpace ? state.wordSpacing : 0)) * state.stretch;
            for (const letter of letters) {
              if (letters.length === 1 || !widths.has(letter)) {
                widths.set(letter, glyph.width / 1000 / letters.length);
              }
            }
          }
        }
      });
      target.letterWidths = letterWidths;
      target.drawnLetters = drawnLetters;
    } finally {
      page.cleanup();
    }
  }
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
export async function saveVisiblePagesOnly(pdfDoc: PDFDocument): Promise<Blob> {
  const cleanDoc = await PDFDocument.create();
  const keptPages = await copyPagesInto(cleanDoc, pdfDoc);
  keptPages.forEach((page) => cleanDoc.addPage(page));
  return savePdf(cleanDoc);
}

export async function applyRedactionsToPdf(
  sourceFile: File,
  boxes: RedactBox[],
  openPdf: (data: Uint8Array) => pdfjsTypes.PDFDocumentLoadingTask,
  onProgress?: (pct: number, msg: string) => void
): Promise<ProtectOutputResult> {
  const enabledBoxes = boxes.filter((b) => b.enabled);
  if (enabledBoxes.length === 0) {
    throw new AppError(t('Draw, search, or detect at least one redaction box before applying.'));
  }

  onProgress?.(8, t('Loading PDF in memory...'));
  const loadingTask = openPdf(new Uint8Array(await sourceFile.arrayBuffer()));
  const redactedPages: { pageIndex: number; width: number; height: number; picture: Blob }[] = [];

  // First every page picture is made, then the file is opened for changing, so that a big one is not in memory twice.
  try {
    const pdfjsDoc = await loadingTask.promise;
    const totalPages = pdfjsDoc.numPages;
    const boxesByPage = new Map<number, RedactBox[]>();
    for (const box of enabledBoxes) {
      if (box.pageNumber < 1 || box.pageNumber > totalPages) continue;
      const list = boxesByPage.get(box.pageNumber) ?? [];
      list.push(box);
      boxesByPage.set(box.pageNumber, list);
    }

    if (boxesByPage.size === 0) {
      throw new AppError(t('No valid pages selected for redaction.'));
    }
    const sortedPageNums = Array.from(boxesByPage.keys()).sort((a, b) => a - b);

    for (let idx = 0; idx < sortedPageNums.length; idx++) {
      const pageNumber = sortedPageNums[idx];
      const pageBoxes = boxesByPage.get(pageNumber) ?? [];
      if (pageBoxes.length === 0) continue;

      onProgress?.(
        Math.round(18 + ((idx + 1) / Math.max(1, sortedPageNums.length)) * 60),
        t('Permanently redacting page {page} of {total}...', { page: pageNumber, total: totalPages })
      );

      const pdfjsPage = await pdfjsDoc.getPage(pageNumber);
      const offscreen = document.createElement('canvas');

      try {
        const baseViewport = pdfjsPage.getViewport({ scale: 1 });
        const uprightW = Math.max(1, baseViewport.width);
        const uprightH = Math.max(1, baseViewport.height);

        const renderViewport = pdfjsPage.getViewport({
          // 200 dots per inch, so that small print stays sharp on paper.
          scale: limitRenderScale(uprightW, uprightH, 200 / 72),
        });
        offscreen.width = Math.max(1, Math.round(renderViewport.width));
        offscreen.height = Math.max(1, Math.round(renderViewport.height));

        const ctx = offscreen.getContext('2d', { alpha: false });
        if (!ctx) throw new AppError(t('Canvas 2D context unavailable.'));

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
          // Ends at the far edge rounded up, so that no thin strip under the box stays visible.
          const rw = Math.max(2, Math.ceil((box.xPct + box.wPct) * offscreen.width) - rx);
          const rh = Math.max(2, Math.ceil((box.yPct + box.hPct) * offscreen.height) - ry);
          ctx.fillRect(rx, ry, rw, rh);
        }

        const picture = await new Promise<Blob>((resolve, reject) => {
          offscreen.toBlob(
            (b) => (b ? resolve(b) : reject(new AppError(t('Failed to encode redacted page image.')))),
            'image/png'
          );
        });
        redactedPages.push({ pageIndex: pageNumber - 1, width: uprightW, height: uprightH, picture });
      } finally {
        pdfjsPage.cleanup();
        offscreen.width = 0;
        offscreen.height = 0;
      }
    }
  } finally {
    await loadingTask.destroy().catch(() => {});
  }

  onProgress?.(82, t('Building permanently redacted PDF...'));
  const pdfDoc = await loadPdfForEditing(sourceFile);
  const note = brokenSignatureNote(isSigned(pdfDoc) ? [sourceFile.name] : []);
  const totalPages = pdfDoc.getPageCount();
  for (const [at, { pageIndex, width, height, picture }] of redactedPages.entries()) {
    onProgress?.(Math.round(82 + (at / redactedPages.length) * 11), t('Building permanently redacted PDF...'));
    const image = await pdfDoc.embedPng(await picture.arrayBuffer());
    // Finished right away, or pdf-lib keeps every page unpacked in memory until the end.
    await image.embed();
    replaceWithBlankPage(pdfDoc, pageIndex, width, height).drawImage(image, { x: 0, y: 0, width, height });
  }

  onProgress?.(93, t('Building permanently redacted PDF...'));
  const blob = await saveVisiblePagesOnly(pdfDoc);
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, t('Done'));

  return {
    blob,
    note,
    fileName: `${baseName}-redacted.pdf`,
    pageCount: totalPages,
    stampedPages: redactedPages.length,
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
