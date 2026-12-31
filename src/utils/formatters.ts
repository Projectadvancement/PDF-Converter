import { type PageRules, type PdfTable, findColumns, findRuledTables } from './pdfTables';
import type { TextLook } from './pdfLooks';
import { isVietnamese, t } from './i18n';

export type SourceFormat =
  | 'pdf'
  | 'docx'
  | 'pptx'
  | 'xlsx'
  | 'xls'
  | 'csv'
  | 'md'
  | 'txt'
  | 'png'
  | 'jpg'
  | 'webp';
export type TargetFormat = 'pdf' | 'png' | 'jpg' | 'txt' | 'md' | 'docx' | 'xlsx' | 'html';

export interface FormatOption {
  id: SourceFormat | TargetFormat;
  label: string;
  extension: string;
  accept: string;
}

export const FORMAT_META: Record<SourceFormat | TargetFormat, FormatOption> = {
  pdf: { id: 'pdf', label: t('PDF Document (.pdf)'), extension: '.pdf', accept: '.pdf,application/pdf' },
  docx: {
    id: 'docx',
    label: t('Word Document (.docx)'),
    extension: '.docx',
    accept: '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  pptx: {
    id: 'pptx',
    label: t('PowerPoint Presentation (.pptx)'),
    extension: '.pptx',
    accept: '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  xlsx: {
    id: 'xlsx',
    label: t('Excel Workbook (.xlsx)'),
    extension: '.xlsx',
    accept: '.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  xls: {
    id: 'xls',
    label: 'Excel 97-2003 (.xls)',
    extension: '.xls',
    accept: '.xls,application/vnd.ms-excel',
  },
  csv: {
    id: 'csv',
    label: t('CSV Spreadsheet (.csv)'),
    extension: '.csv',
    accept: '.csv,text/csv',
  },
  md: { id: 'md', label: 'Markdown (.md)', extension: '.md', accept: '.md,.markdown,text/markdown' },
  txt: { id: 'txt', label: t('Plain Text (.txt)'), extension: '.txt', accept: '.txt,text/plain' },
  html: { id: 'html', label: t('HTML Web Page (.html)'), extension: '.html', accept: '.html,text/html' },
  png: { id: 'png', label: t('PNG Image (.png)'), extension: '.png', accept: '.png,image/png' },
  jpg: { id: 'jpg', label: t('JPG Image (.jpg)'), extension: '.jpg', accept: '.jpg,.jpeg,image/jpeg' },
  webp: { id: 'webp', label: t('WebP Image (.webp)'), extension: '.webp', accept: '.webp,image/webp' },
};

export const CONVERSION_MATRIX: Record<SourceFormat, TargetFormat[]> = {
  pdf: ['png', 'jpg', 'txt', 'md', 'docx', 'xlsx'],
  png: ['pdf', 'jpg'],
  jpg: ['pdf', 'png'],
  webp: ['pdf'],
  docx: ['pdf', 'html', 'txt', 'md'],
  pptx: ['pdf'],
  xlsx: ['pdf'],
  xls: ['pdf'],
  csv: ['pdf'],
  txt: ['pdf', 'docx'],
  md: ['pdf', 'docx', 'html'],
};

export function getAvailableTargets(source: SourceFormat): TargetFormat[] {
  return CONVERSION_MATRIX[source] ?? [];
}

const FORMAT_BY_EXTENSION = new Map<string, SourceFormat>([
  ['pdf', 'pdf'],
  ['docx', 'docx'],
  ['pptx', 'pptx'],
  ['xlsx', 'xlsx'],
  ['xls', 'xls'],
  ['csv', 'csv'],
  ['md', 'md'],
  ['markdown', 'md'],
  ['txt', 'txt'],
  ['png', 'png'],
  ['jpg', 'jpg'],
  ['jpeg', 'jpg'],
  ['webp', 'webp'],
]);

const FORMAT_BY_MIME_TYPE = new Map<string, SourceFormat>([
  ['application/pdf', 'pdf'],
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'docx'],
  ['application/vnd.openxmlformats-officedocument.presentationml.presentation', 'pptx'],
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'xlsx'],
  ['application/vnd.ms-excel', 'xls'],
  ['text/csv', 'csv'],
  ['text/markdown', 'md'],
  ['text/plain', 'txt'],
  ['image/png', 'png'],
  ['image/jpeg', 'jpg'],
  ['image/webp', 'webp'],
]);

/** What Merge can put together. */
export const MERGEABLE: SourceFormat[] = ['pdf', 'docx', 'png', 'jpg', 'webp'];

export const isImageFormat = (format: SourceFormat) => format === 'png' || format === 'jpg' || format === 'webp';

/** What several files can all be turned into. Pictures among themselves can always become the same things. */
export function getSharedTargets(formats: SourceFormat[]): TargetFormat[] {
  const targets = getAvailableTargets(formats[0]);
  if (formats.every(isImageFormat)) return targets;
  return targets.filter((target) => formats.every((format) => getAvailableTargets(format).includes(target)));
}

export function detectSourceFormat(fileName: string, mimeType = ''): SourceFormat | null {
  // The name goes first: Windows with Excel installed reports .csv files as old Excel files.
  const extension = fileName.toLowerCase().trim().split('.').pop() ?? '';
  return FORMAT_BY_EXTENSION.get(extension) ?? FORMAT_BY_MIME_TYPE.get(mimeType) ?? null;
}

/** Reads text saved as UTF-8 or UTF-16, or in the older Western encoding Notepad and Excel can use. */
export async function readTextFile(file: Blob): Promise<string> {
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  const text = new TextDecoder().decode(bytes);
  const unreadable = text.match(/\uFFFD/g)?.length ?? 0;
  const readable = text.match(/[^\x00-\x7F\uFFFD]/g)?.length ?? 0;
  return unreadable > readable ? new TextDecoder('windows-1252').decode(bytes) : text;
}

export function formatFileSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  const mb = kb / 1024;
  const size = kb < 1024 ? `${kb.toFixed(kb < 10 ? 1 : 0)} KB` : `${mb.toFixed(mb < 10 ? 2 : 1)} MB`;
  return isVietnamese ? size.replace('.', ',') : size;
}

export function stripExtension(fileName: string): string {
  const idx = fileName.lastIndexOf('.');
  return idx > 0 ? fileName.slice(0, idx) : fileName;
}

export function parsePageRanges(
  input: string,
  totalPages: number
): { pages: number[]; error?: string } {
  if (totalPages < 1) {
    return { pages: [], error: t('The document has no pages.') };
  }
  const trimmed = input.trim();
  if (!trimmed) {
    return { pages: [], error: t('Enter page numbers or ranges (for example: 1-3, 5).') };
  }

  const tokens = trimmed.split(',').map((t) => t.trim()).filter(Boolean);
  if (tokens.length === 0) {
    return { pages: [], error: t('Enter at least one page number.') };
  }

  const selected = new Set<number>();
  for (const token of tokens) {
    const rangeMatch = /^(\d+)\s*-\s*(\d+)$/.exec(token);
    if (rangeMatch) {
      const start = Number.parseInt(rangeMatch[1], 10);
      const end = Number.parseInt(rangeMatch[2], 10);
      if (start < 1 || end < 1 || start > totalPages || end > totalPages) {
        return {
          pages: [],
          error: t('Page range "{range}" is outside 1-{total}.', { range: token, total: totalPages }),
        };
      }
      if (start > end) {
        return {
          pages: [],
          error: t('Invalid range "{range}": start page cannot exceed end page.', { range: token }),
        };
      }
      for (let p = start; p <= end; p++) {
        selected.add(p);
      }
      continue;
    }

    if (/^\d+$/.test(token)) {
      const page = Number.parseInt(token, 10);
      if (page < 1 || page > totalPages) {
        return {
          pages: [],
          error: t('Page {page} is outside 1-{total}.', { page, total: totalPages }),
        };
      }
      selected.add(page);
      continue;
    }

    return {
      pages: [],
      error: t('Invalid page entry "{entry}". Use numbers or ranges like 1-3, 5.', { entry: token }),
    };
  }

  return { pages: Array.from(selected) };
}

/** Writes pages the way they are typed, in their order: [3, 1, 2, 5] becomes "3, 1-2, 5". */
export function formatPageRanges(pages: number[]): string {
  const ranges: [number, number][] = [];
  for (const page of pages) {
    const last = ranges.at(-1);
    if (last && page === last[1] + 1) last[1] = page;
    else ranges.push([page, page]);
  }
  return ranges.map(([start, end]) => (start === end ? `${start}` : `${start}-${end}`)).join(', ');
}

/** All pages in order, except that the chosen ones swap places until they stand in the order they were chosen in. */
export function arrangePages(chosen: number[], totalPages: number): number[] {
  const isChosen = new Set(chosen);
  let next = 0;
  return Array.from({ length: totalPages }, (_, i) => (isChosen.has(i + 1) ? chosen[next++] : i + 1));
}

export interface TextItemCoord {
  str: string;
  x: number;
  y: number;
  height: number;
  width: number;
  /** Stands in for a whole table, so that it is placed in reading order like a line of text. */
  table?: PdfTable;
  /** Stands in for a picture in the same way. */
  picture?: DocBlock;
  look?: TextLook;
}

export interface PdfTextLine {
  text: string;
  x: number;
  endX: number;
  height: number;
  /** Width of the line's first word, used to tell a wrapped line from a deliberate break. */
  firstWordWidth: number;
  /** Distance down from the previous line; null at the top of a page or column. */
  gap: number | null;
  /** Whether the space above is larger than normal line spacing. */
  startsParagraph: boolean;
  /** Whether a wide gap splits the line, as between the cells of a table row. */
  isTableRow: boolean;
  /** Right edge that text in this line's column can reach. */
  columnRight: number;
  /** Left edge of the text in this line's column. */
  columnLeft: number;
  /** The text in runs of one look each, when the looks were read. */
  spans?: TextSpan[];
  /** The line's text in pieces, split at gaps wide enough to separate two table cells. */
  pieces: { x: number; endX: number; text: string; spans?: TextSpan[] }[];
  /** Set when the line is a picture, or a table drawn with borders or shading; `text` then holds all its cells. */
  table?: DocBlock;
}

const byReadingPosition = (a: TextItemCoord, b: TextItemCoord) => {
  const yTol = Math.max(3, Math.min(a.height || 10, b.height || 10) * 0.45);
  return Math.abs(b.y - a.y) > yTol ? b.y - a.y : a.x - b.x;
};

const itemEndX = (item: TextItemCoord) => item.x + Math.max(0, item.width || item.str.length * 4);

export function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)] ?? 0;
}

interface TextSegment {
  x: number;
  endX: number;
  y: number;
  chars: number;
  items: TextItemCoord[];
}

/** Joins items that touch on the same baseline, so a column gap separates two segments. */
function itemsToSegments(items: TextItemCoord[]): TextSegment[] {
  const segments: TextSegment[] = [];
  for (const item of [...items].sort(byReadingPosition)) {
    const last = segments[segments.length - 1];
    const height = item.height || 10;
    const gap = last ? item.x - last.endX : 0;
    if (last && Math.abs(last.y - item.y) <= height * 0.45 && gap > -height && gap < height * 0.95) {
      last.endX = Math.max(last.endX, itemEndX(item));
      last.chars += item.str.length;
      last.items.push(item);
    } else {
      segments.push({
        x: item.x,
        endX: itemEndX(item),
        y: item.y,
        chars: item.str.length,
        items: [item],
      });
    }
  }
  return segments;
}

const onSameLine = (a: { y: number }, b: { y: number }) => Math.abs(a.y - b.y) <= 0.8;

/** Whether `text` carries on a sentence that `before` left unfinished. */
const runsOnFrom = (before: string, text: string) =>
  before.split(' ').length >= 4 &&
  text.split(' ').length >= 4 &&
  !/[.!?:]$/.test(before) &&
  /^\p{Ll}/u.test(text);

/** True for side-by-side columns of running text, false for a table (which reads row by row). */
function isColumnPair(left: TextSegment[], right: TextSegment[], columnX: number): boolean {
  if (left.length < 3 || right.length < 3) return false;
  const leftX = Math.min(...left.map((s) => s.x));
  const rightEnd = Math.max(...right.map((s) => s.endX));
  const isProse = (side: TextSegment[], from: number, to: number) =>
    median(side.map((s) => s.chars)) >= 18 && median(side.map((s) => s.endX - from)) >= (to - from) * 0.6;
  if (isProse(left, leftX, columnX) && isProse(right, columnX, rightEnd)) return true;
  // Beside a table row's label a new cell starts; beside a column of text the sentence runs on.
  const textOf = (s: TextSegment) => s.items.map((item) => item.str).join('').trim();
  const runsPast = (side: TextSegment[], other: TextSegment[]) => {
    const beside = side.flatMap((s, i) => (i > 0 && other.some((o) => onSameLine(o, s)) ? [i] : []));
    const runningOn = beside.filter((i) => runsOnFrom(textOf(side[i - 1]), textOf(side[i])));
    return beside.length >= 3 && runningOn.length >= beside.length * 0.4;
  };
  if (runsPast(left, right) || runsPast(right, left)) return true;
  // Table cells share baselines across a row; independent columns mostly do not.
  const shared = left.filter((l) => right.some((r) => onSameLine(l, r))).length;
  return shared < Math.min(left.length, right.length) * 0.5;
}

/** Splits a page into regions in reading order: full-width text, then each column in turn. */
function splitIntoColumns(items: TextItemCoord[], right: number): { items: TextItemCoord[]; right: number }[] {
  const whole = [{ items, right }];
  const segments = itemsToSegments(items);
  if (segments.length < 6) return whole;
  const pageLeft = Math.min(...segments.map((s) => s.x));
  const pageRight = Math.max(...segments.map((s) => s.endX));

  const rows: TextSegment[][] = [];
  for (const segment of [...segments].sort((a, b) => b.y - a.y)) {
    const row = rows[rows.length - 1];
    if (row && onSameLine(row[0], segment)) row.push(segment);
    else rows.push([segment]);
  }

  interface Band {
    left: TextSegment[];
    right: TextSegment[];
    full: TextSegment[];
  }
  let best: { score: number; x: number; bands: Band[] } | null = null;

  const starts = [...new Set(segments.map((s) => Math.round(s.x)))].sort((a, b) => a - b);
  for (const start of starts) {
    if (start < pageLeft + (pageRight - pageLeft) * 0.2) continue;
    if (segments.filter((s) => Math.abs(s.x - start) <= 3).length < 3) continue;
    const columnX = start - 3;
    const bands: Band[] = [];
    let band: Band = { left: [], right: [], full: [] };
    // Text that crosses the gutter, such as a title, ends one band and starts the next.
    for (const row of rows) {
      if (row.every((s) => s.x >= columnX || s.endX <= columnX - 3)) {
        for (const s of row) (s.x >= columnX ? band.right : band.left).push(s);
      } else {
        if (band.left.length + band.right.length > 0) {
          bands.push(band);
          band = { left: [], right: [], full: [] };
        }
        band.full.push(...row);
      }
    }
    bands.push(band);
    const score = bands
      .filter((b) => isColumnPair(b.left, b.right, columnX))
      .reduce((sum, b) => sum + b.left.length + b.right.length, 0);
    if (score > (best?.score ?? 0)) best = { score, x: columnX, bands };
  }
  if (!best) return whole;

  const { x, bands } = best;
  const regions: { items: TextItemCoord[]; right: number }[] = [];
  let pending: TextItemCoord[] = [];
  const flushPending = () => {
    // What is left may hold columns of its own, split at another place.
    if (pending.length > 0) {
      regions.push(...(pending.length < items.length ? splitIntoColumns(pending, right) : [{ items: pending, right }]));
    }
    pending = [];
  };
  for (const { left, right: rightSide, full } of bands) {
    pending.push(...full.flatMap((s) => s.items));
    if (isColumnPair(left, rightSide, x)) {
      flushPending();
      regions.push(...splitIntoColumns(left.flatMap((s) => s.items), x));
      regions.push(...splitIntoColumns(rightSide.flatMap((s) => s.items), right));
    } else {
      pending.push(...[...left, ...rightSide].flatMap((s) => s.items));
    }
  }
  flushPending();
  return regions;
}

/**
 * On a sideways page the text runs up, down or backwards along the stored coordinates. This turns
 * them so that it runs left to right, which finding lines, columns and tables relies on. `matrix`
 * makes the same turn for anything else on the page.
 */
export function turnTextUpright<T extends TextItemCoord>(
  items: T[],
  directions: number[][],
  pageBox: number[]
): { items: T[]; pageBox: number[]; matrix: number[] } {
  const votes = [0, 0, 0, 0];
  items.forEach((item, i) => {
    const [a = 1, b = 0] = directions[i] ?? [];
    votes[(Math.round(Math.atan2(b, a) / (Math.PI / 2)) + 4) % 4] += item.str.trim().length;
  });
  const quarterTurns = votes.indexOf(Math.max(...votes));
  const [left, bottom, right, top] = pageBox;
  const matrix = [
    [1, 0, 0, 1, 0, 0],
    [0, -1, 1, 0, -bottom, right],
    [-1, 0, 0, -1, right, top],
    [0, 1, -1, 0, top, -left],
  ][quarterTurns];
  if (quarterTurns === 0) return { items, pageBox, matrix };
  const [a, b, c, d, e, f] = matrix;
  const [width, height] = [right - left, top - bottom];
  return {
    items: items.map((item) => ({
      ...item,
      x: a * item.x + c * item.y + e,
      y: b * item.x + d * item.y + f,
    })),
    pageBox: quarterTurns === 2 ? [0, 0, width, height] : [0, 0, height, width],
    matrix,
  };
}

/** `pageBox` is the page's [left, bottom, right, top]. */
export function extractPdfTextLines(
  items: TextItemCoord[],
  pageBox: number[] = [0, 0, 0, 0],
  rules?: PageRules
): PdfTextLine[] {
  let nonEmpty = items.filter((item) => item.str && item.str.trim().length > 0);
  if (nonEmpty.length === 0) return [];
  const pageLeft = nonEmpty.reduce((min, item) => Math.min(min, item.x), Infinity);
  const pageRight = nonEmpty.reduce((max, item) => Math.max(max, itemEndX(item)), 0);
  // Assume the right margin mirrors the left one unless text already runs past it.
  const right = Math.max(pageRight, pageBox[0] + pageBox[2] - pageLeft);
  for (const table of rules ? findRuledTables(rules, nonEmpty) : []) {
    const cellItems = new Set(table.rows.flatMap((row) => row.flatMap((cell) => cell.items)));
    // Text that runs across a border was cut in two, so also drop items by position.
    nonEmpty = nonEmpty.filter((item) => !cellItems.has(item) && !isInTable(item, table));
    nonEmpty.push({
      str: '\uFFFC',
      x: table.left,
      y: table.top - 10,
      width: table.right - table.left,
      height: 10,
      table,
    });
  }
  return splitIntoColumns(nonEmpty, right).flatMap((region) =>
    itemsToLines(region.items, region.right)
  );
}

// U+F0B7 and U+F0A7 are the Symbol and Wingdings bullets that Word writes.
const BULLET = /^[•●○▪‣◦·*–\uF0B7\uF0A7-]\s+/;
const NUMBERED = /^(\(?(?:\d{1,3}[.)]|[a-z]\)))\s+/i;
const LIST_LABEL = /^([•●○▪‣◦·*–\uF0B7\uF0A7-]|\(?(\d{1,3}[.)]|[a-z]\)))$/i;

function isInTable(item: TextItemCoord, table: PdfTable): boolean {
  const x = item.x + (itemEndX(item) - item.x) / 2;
  const y = item.y + (item.height || 10) * 0.3;
  return !item.table && !item.picture && x > table.left && x < table.right && y < table.top && y > table.bottom;
}

function textToCell(text: string, colSpan = 1, rowSpan = 1, spans?: TextSpan[]): TableCell {
  return { spans: spans ?? (text ? [{ text }] : []), colSpan, rowSpan };
}

/** Puts one text behind another with something in between, which takes on the look before it. */
const joinSpans = (a: TextSpan[] | undefined, between: string, b: TextSpan[] | undefined): TextSpan[] | undefined =>
  a && b && [...a.slice(0, -1), ...a.slice(-1).map((last) => ({ ...last, text: last.text + between })), ...b];

/** Leaves out the first letters, such as the bullet of a list. */
function dropLetters(spans: TextSpan[] | undefined, count: number): TextSpan[] | undefined {
  return spans?.flatMap((span) => {
    const text = span.text.slice(count);
    count = Math.max(0, count - span.text.length);
    return text ? [{ ...span, text }] : [];
  });
}

/** Whether text is centred or at the right between two edges. */
function alignmentOf(x: number, endX: number, left: number, right: number, height: number): 'center' | 'right' | undefined {
  const [before, after] = [x - left, right - endX];
  if (before < height * 1.5) return undefined;
  if (Math.abs(before - after) < Math.max(4, height * 0.5)) return 'center';
  return after < height * 0.5 && before > (right - left) * 0.25 ? 'right' : undefined;
}

function toTableBlock(rows: TableCell[][], columnWidths: number[]): DocBlock {
  const text = rows.map((row) => row.map((cell) => spansToText(cell.spans)).join('\t')).join('\n');
  return { type: 'table', text, rows, columnWidths };
}

/** Text of a bordered cell: wrapped lines are joined and separate lines stay separate. */
function readCell(items: TextItemCoord[], left: number, right: number): Pick<TableCell, 'align' | 'spans'> {
  if (items.length === 0) return { spans: [] };
  const padding = Math.max(0, items.reduce((min, item) => Math.min(min, item.x), Infinity) - left);
  const lines = itemsToLines(items, right - Math.min(padding, 8));
  const parts = pdfLinesToBlocks([lines], true).map((block) => {
    const spans = block.spans ?? [{ text: block.text }];
    return block.type === 'li' ? [{ ...spans[0], text: `${block.marker ?? '-'} ${spans[0].text}` }, ...spans.slice(1)] : spans;
  });
  const inset = right - left > 30 ? 5 : 0;
  const sides = new Set(lines.map((line) => line.spans && alignmentOf(line.x, line.endX, left + inset, right - inset, line.height)));
  return { spans: parts.reduce((all, part) => joinSpans(all, '\n', part)!), align: sides.size === 1 ? [...sides][0] : undefined };
}

function itemsToLines(items: TextItemCoord[], regionRight: number): PdfTextLine[] {
  const sorted = [...items].sort(byReadingPosition);

  interface LineBucket {
    y: number;
    height: number;
    items: TextItemCoord[];
  }

  const buckets: LineBucket[] = [];
  for (const item of sorted) {
    const last = buckets[buckets.length - 1];
    const tol = Math.max(3, Math.max(item.height || 10, last?.height || 10) * 0.45);
    if (last && Math.abs(item.y - last.y) <= tol) {
      last.items.push(item);
      last.y = (last.y + item.y) / 2;
      last.height = Math.max(last.height, item.height || 10);
    } else {
      buckets.push({
        y: item.y,
        height: item.height || 10,
        items: [item],
      });
    }
  }

  const lines: PdfTextLine[] = [];
  let prevY: number | null = null;
  let prevHeight = 12;

  const addTables = (parts: TextItemCoord[]) => {
    for (const { table, picture, x, width } of parts) {
      if (!table && !picture) continue;
      const block = picture ?? toTableBlock(
        table!.rows.map((row) =>
          row.map((cell) =>
            ({ ...readCell(cell.items, cell.left, cell.right), colSpan: cell.colSpan, rowSpan: cell.rowSpan })
          )
        ),
        table!.columnWidths
      );
      lines.push({
        text: block.text,
        x,
        endX: x + width,
        height: 0,
        firstWordWidth: 0,
        gap: null,
        startsParagraph: true,
        isTableRow: false,
        columnRight: regionRight,
        columnLeft: 0,
        pieces: [],
        table: block,
      });
      prevY = null;
    }
  };

  for (const bucket of buckets) {
    bucket.items.sort((a, b) => a.x - b.x);
    let lineText = '';
    let lastEndX: number | null = null;
    let lastHeight = 10;
    let isTableRow = false;
    const spans: TextSpan[] = [];
    const pieces: PdfTextLine['pieces'] = [];

    for (const part of bucket.items) {
      if (part.table || part.picture) continue;
      const text = part.str;
      const piece = pieces[pieces.length - 1];
      const startsPiece = !piece || part.x - piece.endX >= (part.height || 10) * 0.95;
      const pieceStart = lineText.length;
      if (lastEndX !== null) {
        const gap = part.x - lastEndX;
        if (gap > (part.height || 10) * 1.5 && !LIST_LABEL.test(lineText.trim())) isTableRow = true;
        const spaceThreshold = Math.max(1.5, Math.min(part.height || 10, lastHeight) * 0.18);
        if (gap > spaceThreshold && !lineText.endsWith(' ') && !text.startsWith(' ')) {
          lineText += ' ';
        }
      }
      lineText += text;
      lastEndX = itemEndX(part);
      lastHeight = part.height || 10;
      const span = { text: lineText.slice(pieceStart), ...part.look };
      spans.push(span);
      if (startsPiece) {
        pieces.push({ x: part.x, endX: lastEndX, text, spans: [span] });
      } else {
        piece.text += span.text;
        piece.spans!.push(span);
        piece.endX = Math.max(piece.endX, lastEndX);
      }
    }

    const tableParts = bucket.items.filter((part) => part.table || part.picture);
    bucket.items = bucket.items.filter((part) => !part.table && !part.picture);
    const hasLooks = bucket.items.some((part) => part.look);

    const cleaned = lineText.replace(/\s+/g, ' ').trim();
    if (!cleaned) {
      addTables(tableParts);
      continue;
    }

    const x = bucket.items[0].x;
    const endX = lastEndX ?? x;
    const gap = prevY === null ? null : prevY - bucket.y;
    lines.push({
      text: cleaned,
      x,
      endX,
      height: bucket.height,
      firstWordWidth: ((endX - x) * cleaned.split(' ')[0].length) / cleaned.length,
      gap,
      startsParagraph: gap !== null && gap > Math.max(prevHeight, bucket.height) * 1.75,
      isTableRow,
      columnRight: regionRight,
      columnLeft: 0,
      spans: hasLooks ? normalizeSpans(spans) : undefined,
      pieces: pieces.map((piece) => ({
        ...piece,
        text: piece.text.replace(/\s+/g, ' ').trim(),
        spans: hasLooks ? normalizeSpans(piece.spans!) : undefined,
      })),
    });
    prevY = bucket.y;
    prevHeight = bucket.height;
    addTables(tableParts);
  }

  // Trust the text's own right edge when it is close to the assumed one or many lines reach it.
  const textRight = lines.reduce((max, line) => Math.max(max, line.endX), 0);
  const textLeft = lines.reduce((min, line) => Math.min(min, line.x), Infinity);
  for (const line of lines) line.columnLeft = textLeft;
  const nearRight = lines.filter((line) => line.endX >= textRight - (textRight - textLeft) * 0.1);
  if (
    textRight - textLeft >= (regionRight - textLeft) * 0.88 ||
    (nearRight.length >= 3 && nearRight.length >= lines.length * 0.3)
  ) {
    for (const line of lines) line.columnRight = textRight;
  }
  return lines;
}

/** Line texts, with an empty string wherever a paragraph gap or a new column starts. */
export function pdfLinesToStrings(lines: PdfTextLine[]): string[] {
  return lines.flatMap((line, i) =>
    line.startsParagraph || (line.gap === null && i > 0) ? ['', line.text] : [line.text]
  );
}

export function groupPdfTextItemsToLines(items: TextItemCoord[]): string[] {
  return pdfLinesToStrings(extractPdfTextLines(items));
}

/** Reads a borderless table starting at `start` from how its text lines up; null when there is none. */
function readAlignedTable(lines: PdfTextLine[], start: number): { block: DocBlock; end: number } | null {
  // A heading row can sit closer together than the rows below it.
  const isTightHeading = lines[start].pieces.length >= 3 && lines[start + 1]?.isTableRow;
  if (!lines[start].isTableRow && !isTightHeading) return null;

  // Take in the following rows, and the wrapped cell text between them.
  let end = start + 1;
  const gaps: number[] = [];
  for (let i = start + 1; i < lines.length; i++) {
    const line = lines[i];
    // Rows are evenly spaced, so a much larger gap ends the table.
    const limit = gaps.length === 0 ? line.height * 4 : Math.max(line.height * 2.2, median(gaps) * 1.8);
    if (line.gap === null || line.gap > limit) break;
    gaps.push(line.gap);
    if (line.isTableRow) end = i + 1;
    // Wrapped text may be long, but several lines back at the left edge are ordinary text again.
    else if (i - end >= 3 && lines.slice(end, i + 1).some((l) => l.x < lines[start].x + l.height)) break;
  }
  // Wrapped text of the last row sits to the right of the first column.
  const columnsOf = (rows: PdfTextLine[]) =>
    findColumns(rows.flatMap((line, row) => line.pieces.map((piece) => ({ ...piece, row }))));
  const firstColumn = columnsOf(lines.slice(start, end))[0];
  while (
    end < lines.length &&
    lines[end].gap !== null &&
    lines[end].gap! < lines[end].height * 1.5 &&
    lines[end].x > firstColumn.endX
  ) {
    end++;
  }

  const run = lines.slice(start, end);
  const columns = columnsOf(run);
  if (columns.length < 2) return null;

  const columnOf = (piece: { x: number; endX: number }) => {
    const first = columns.findIndex((c) => piece.x < c.endX + 2 && piece.endX > c.x - 2);
    const span = columns.filter((c) => piece.x < c.endX + 2 && piece.endX > c.x - 2).length;
    return { first, span };
  };
  const startsRow = (line: PdfTextLine) => columnOf(line.pieces[0]).first === 0;
  const gapOf = (i: number) => run[i]?.gap ?? Infinity;
  // Lines closer than their own height belong to one row whose cells are centred vertically.
  const overlaps = (i: number) => gapOf(i) < run[i].height * 0.85;
  const rowGap = median(
    run.flatMap((l, i) => (i > 0 && l.isTableRow && startsRow(l) && !overlaps(i) ? [gapOf(i)] : []))
  );
  const tightGap = run.reduce((min, _, i) => (i > 0 && !overlaps(i) ? Math.min(min, gapOf(i)) : min), Infinity);
  const isTight = (i: number) => gapOf(i) <= tightGap * 1.15;
  /** Whether a line adds wrapped text to the row above it, rather than starting a new row. */
  const wrapsFrom = (i: number): boolean => {
    if (i === 0) return false;
    if (overlaps(i)) return true;
    const line = run[i];
    if (!startsRow(line)) {
      if (isTight(i) && !startsRow(run[i - 1]) && line.pieces.length <= columns.length / 2) return true;
      // Text of a centred cell can start above its row's label, so go with the nearer neighbour.
      if (gapOf(i + 1) < gapOf(i) * 0.85) return false;
      return gapOf(i) < rowGap * 0.8 || (line.pieces.length === 1 && gapOf(i) < line.height * 1.5);
    }
    if (!startsRow(run[i - 1]) && !wrapsFrom(i - 1)) {
      return isTight(i) && i > 1 && run[i - 1].pieces.length <= columns.length / 2;
    }
    // Two numbers under each other are two rows, however close they are.
    const stacksNumbers = line.pieces.some(
      (piece) =>
        /\d/.test(piece.text) &&
        run[i - 1].pieces.some((p) => /\d/.test(p.text) && columnOf(p).first === columnOf(piece).first)
    );
    return gapOf(i) < rowGap * 0.8 && !stacksNumbers;
  };

  const rows: { text: string; spans?: TextSpan[]; first: number; span: number }[][] = [];
  run.forEach((line, i) => {
    const wraps = wrapsFrom(i);
    if (!wraps) rows.push([]);
    const row = rows[rows.length - 1];
    for (const piece of line.pieces) {
      const { first, span } = columnOf(piece);
      const cell = row.find((c) => c.first < first + span && first < c.first + c.span);
      if (cell) {
        cell.text += ` ${piece.text}`;
        cell.spans = joinSpans(cell.spans, ' ', piece.spans);
      } else row.push({ text: piece.text, spans: piece.spans, first, span });
    }
  });

  // Two lines with a gap, or a page number after a title, are not enough to call it a table.
  const fullRows = rows.filter((row) => row.length >= 2).length;
  if (rows.length < 3 || fullRows < (columns.length > 2 ? 2 : 3) || fullRows < rows.length * 0.6) return null;
  // Text that runs on from row to row is a page of columns, not a table.
  const runningOn = run.filter((line, i) =>
    line.pieces.some(
      (piece) =>
        i > 0 &&
        line.isTableRow &&
        run[i - 1].pieces.some(
          (above) => columnOf(above).first === columnOf(piece).first && runsOnFrom(above.text, piece.text)
        )
    )
  ).length;
  if (runningOn > 2 && runningOn > rows.length * 0.3) return null;

  const cells = rows.map((row) => {
    const out: TableCell[] = [];
    let next = 0;
    for (const { text, spans, first, span } of row.sort((a, b) => a.first - b.first)) {
      while (next < first) {
        out.push(textToCell(''));
        next++;
      }
      out.push(textToCell(text, span, 1, spans));
      next += span;
    }
    for (; next < columns.length; next++) out.push(textToCell(''));
    return out;
  });
  const edges = [
    columns[0].x,
    ...columns.slice(1).map((c, i) => (columns[i].endX + c.x) / 2),
    columns[columns.length - 1].endX,
  ];
  return { block: toTableBlock(cells, edges.slice(1).map((x, i) => x - edges[i])), end };
}

/** Joins a table that carries on at the top of the next page, without its repeated header row. */
function continueTable(last: DocBlock | undefined, next: DocBlock): boolean {
  const [a, b] = [last?.columnWidths, next.columnWidths];
  if (!last?.rows || !next.rows || !a || !b || a.length !== b.length) return false;
  if (a.some((width, i) => Math.abs(width - b[i]) > 3)) return false;
  const textOf = (row: TableCell[]) => row.map((cell) => spansToText(cell.spans)).join('\t');
  const repeatsHeader = textOf(last.rows[0]) === textOf(next.rows[0]);
  Object.assign(last, toTableBlock([...last.rows, ...next.rows.slice(repeatsHeader ? 1 : 0)], a));
  return true;
}

/** Rebuilds paragraphs, headings, lists and tables from the lines of each PDF page. */
export function pdfLinesToBlocks(
  pages: PdfTextLine[][],
  isCell = false,
  bodyHeight = median(pages.flat().flatMap((line) => (line.table ? [] : [line.height])))
): DocBlock[] {
  const blocks: DocBlock[] = [];

  for (const lines of pages) {
    // Widely spaced text has a big gap on every line, so compare with the usual gap as well.
    const usualGap = median(lines.flatMap((line) => (line.gap === null ? [] : [line.gap])));
    const breaksAbove = (line: PdfTextLine | undefined) =>
      !line || line.gap === null || (line.startsParagraph && line.gap > usualGap * 1.3);
    let prev: PdfTextLine | null = null;
    let tableEnd = 0;
    /** Lines of the last block that reach the right edge, and those that do not. */
    let [full, short_] = [0, 0];

    lines.forEach((line, i) => {
      if (i < tableEnd) return;
      const aligned = !line.table && !isCell ? readAlignedTable(lines, i) : null;
      const table = line.table ?? aligned?.block;
      if (table) {
        tableEnd = aligned?.end ?? i + 1;
        prev = null;
        if (table.type === 'image') {
          const align = alignmentOf(line.x, line.endX, line.columnLeft, line.columnRight, 10);
          table.place = { align, left: align ? 0 : line.x - line.columnLeft, before: 0 };
        }
        if (i > 0 || table.type !== 'table' || !continueTable(blocks[blocks.length - 1], table)) blocks.push(table);
        return;
      }
      const last = blocks[blocks.length - 1];
      const bullet = BULLET.exec(line.text);
      const numbered = NUMBERED.exec(line.text);
      const short = line.text.length <= 68 && !/[.!?:,;]$/.test(line.text);
      const large = line.height > bodyHeight * 1.2;
      const sameSize = !!prev && Math.abs(prev.height - line.height) <= prev.height * 0.12;
      const space = line.height * 0.25;
      const wrapped =
        !!prev &&
        !breaksAbove(line) &&
        sameSize &&
        // Cells often fit their text exactly, so a short line there may well be complete.
        !(isCell && prev.text.length < 25 && !/^\p{Ll}/u.test(line.text)) &&
        !prev.isTableRow &&
        !line.isTableRow &&
        (prev.endX + space + line.firstWordWidth > prev.columnRight ||
          // A long line that stops mid-sentence, in a page with an unusually wide right margin.
          (prev.endX - prev.x > (prev.columnRight - prev.x) * 0.6 &&
            /[\p{Ll},;-]$/u.test(prev.text) &&
            /^\p{Ll}/u.test(line.text)));
      // A sentence that runs on from the foot of one column to the top of the next.
      const runsOn =
        i > 0 && line.gap === null && last?.type === 'p' && /[\p{Ll},;-]$/u.test(last.text) && /^\p{Ll}/u.test(line.text);

      if (last && !bullet && !(numbered && /^\(?\d/.test(line.text)) && (wrapped || runsOn)) {
        const between = last.text.endsWith('-') ? '' : ' ';
        last.text += between + line.text;
        last.spans = joinSpans(last.spans, between, line.spans);
        if (last.place && prev) {
          if (full === 0 && short_ === 0 && last.type === 'p' && !last.place.align) {
            // The first line starts further in, or further out, than the rest of the paragraph.
            last.place.first = prev.x - line.x;
            last.place.left = Math.max(0, line.x - line.columnLeft);
          }
          if (Math.abs(prev.endX - prev.columnRight) < 1.5) full += 1;
          else short_ += 1;
          if (last.type === 'p' && !last.place.align && full >= 1 && short_ === 0) last.place.justified = true;
          else last.place.justified = undefined;
          if (line.gap) last.place.pitch = line.gap;
        }
      } else if (bullet) {
        blocks.push({ type: 'li', text: line.text.slice(bullet[0].length), spans: dropLetters(line.spans, bullet[0].length) });
      } else if (numbered && !(short && large)) {
        blocks.push({ type: 'li', marker: numbered[1], text: line.text.slice(numbered[0].length), spans: dropLetters(line.spans, numbered[0].length) });
      } else {
        const isolated = breaksAbove(line) && breaksAbove(lines[i + 1]);
        // With the looks known, a short line that looks like the text around it is no heading.
        const isPlain = !!line.spans && !line.spans.every((span) => span.bold);
        if (short && (large || (isolated && !isPlain))) {
          blocks.push({ type: blocks.length === 0 ? 'h1' : 'h2', text: line.text, spans: line.spans });
        } else {
          blocks.push({ type: 'p', text: line.text, spans: line.spans });
        }
      }
      const added = blocks[blocks.length - 1];
      if (added !== last && !added.spans) delete added.spans;
      if (added !== last && line.spans && !isCell) {
        const align = added.type === 'li' ? undefined : alignmentOf(line.x, line.endX, line.columnLeft, line.columnRight, line.height);
        const inset = added.type === 'li' || align ? 0 : Math.max(0, line.x - line.columnLeft);
        added.place = { align, left: inset < 2 ? 0 : inset, before: line.gap === null ? 0 : Math.max(0, line.gap - line.height * 1.25) };
        [full, short_] = [0, 0];
      }
      prev = line;
    });
  }
  return blocks;
}

/** Joins split accents into single letters and drops whitespace and hyphens the PDF fonts lack. */
function normalizePdfText(text: string): string {
  return text
    .normalize('NFC')
    .replace(/[\t\r\n\u00A0]+/g, ' ')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/[\u2010\u2011]/g, '-');
}

export function sanitizeWinAnsiText(text: string): string {
  return normalizePdfText(text)
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u2014/g, '--')
    .replace(/\u2013/g, '-')
    .replace(/\u2026/g, '...')
    .replace(/[\u2022\u25CF\u25AA]/g, '*')
    .replace(/[^\x20-\x7E\xA0-\xFF]/g, '?');
}

// Characters the bundled Arimo and Cousine fonts add over the built-in PDF fonts: Latin with
// Vietnamese, accents, modern Greek, Cyrillic, currency, arrows and math. pdfFonts.test.ts checks
// them against the font files. Hebrew is left out because nothing here lays out right-to-left text.
const UNICODE_FONT_EXTRAS =
  '\\u0100-\\u0236\\u0238-\\u036F\\u0384-\\u038A\\u038C\\u038E-\\u03A1\\u03A3-\\u03CE\\u03D0-\\u0513' +
  '\\u1E00-\\u1E9B\\u1EA0-\\u1EF9\\u2030\\u2032\\u2033\\u20A0-\\u20B5\\u2116\\u2122\\u2190-\\u2195' +
  '\\u2212\\u221A\\u221E\\u2248\\u2260\\u2264\\u2265';
const UNICODE_FONT_ONLY = new RegExp(`[${UNICODE_FONT_EXTRAS}]`);
const NOT_IN_UNICODE_FONT = new RegExp(
  `[^\\x20-\\x7E\\xA0-\\xFF\\u2012-\\u2022\\u2026\\u25AA\\u25CF${UNICODE_FONT_EXTRAS}]`,
  'gu'
);

/** True when the text has letters the built-in PDF fonts cannot draw but the bundled fonts can. */
export function needsUnicodePdfFont(text: string): boolean {
  return UNICODE_FONT_ONLY.test(normalizePdfText(text));
}

export function sanitizeUnicodePdfText(text: string): string {
  return normalizePdfText(text).replace(NOT_IN_UNICODE_FONT, '?');
}

/** Cleans text for the PDF fonts, and remembers whether any letter had to become "?". */
export function createPdfTextCleaner(unicode: boolean) {
  const clean = unicode ? sanitizeUnicodePdfText : sanitizeWinAnsiText;
  const marks = (text: string) => text.split('?').length;
  let lost = false;
  return {
    cleanText: (text: string) => {
      const cleaned = clean(text);
      lost ||= marks(cleaned) > marks(text);
      return cleaned;
    },
    lostLettersNote: () =>
      lost ? t('Some symbols, such as emoji, ticks or Chinese letters, could not be drawn and show as "?".') : undefined,
  };
}

export interface TextSpan extends TextLook {
  text: string;
  strike?: boolean;
  code?: boolean;
  link?: string;
}

export interface TableCell {
  spans: TextSpan[];
  header?: boolean;
  align?: 'center' | 'right';
  colSpan: number;
  rowSpan: number;
}

export interface DocBlock {
  type: 'h1' | 'h2' | 'h3' | 'p' | 'li' | 'code' | 'table' | 'image' | 'hr';
  /** Plain text of the block. For a table, the text of all its cells; for an image, its alt text. */
  text: string;
  /** Styled runs of `text`; absent when the block is plain. */
  spans?: TextSpan[];
  /** List item: number label such as "3." (absent for bullets) and nesting depth. */
  marker?: string;
  level?: number;
  /** How many quotes the block is inside of. */
  quote?: number;
  rows?: TableCell[][];
  /** Relative column widths, when the source states them. */
  columnWidths?: number[];
  /** Where the text of a PDF sits, in points. */
  place?: {
    align?: 'center' | 'right';
    justified?: boolean;
    left: number;
    /** Extra indent of the first line. */
    first?: number;
    before: number;
    /** Distance from line to line. */
    pitch?: number;
  };
  /** The picture itself, when it does not come from `src`. */
  bytes?: Uint8Array;
  format?: 'png' | 'jpg';
  height?: number;
  /** Image source; only data: URLs can be embedded. */
  src?: string;
  /** Width in points at which the source document shows the image. */
  width?: number;
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
};

function decodeHtmlEntities(input: string): string {
  return input.replace(/&(?:#x([0-9a-f]{1,6})|#(\d{1,7})|([a-z]+));/gi, (whole, hex, dec, name) => {
    if (name) return NAMED_ENTITIES[name.toLowerCase()] ?? whole;
    const code = hex ? parseInt(hex, 16) : Number(dec);
    return code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });
}

function getHtmlAttribute(tag: string, name: string): string | undefined {
  const match = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'i').exec(tag);
  return match ? decodeHtmlEntities(match[1] ?? match[2]) : undefined;
}

export function spansToText(spans: TextSpan[]): string {
  return spans.map((span) => span.text).join('');
}

const LOOKS = ['bold', 'italic', 'underline', 'strike', 'code', 'link', 'font', 'size', 'color'] as const;

/** Collapses whitespace across runs, merges runs of equal style, and trims the ends. */
function normalizeSpans(spans: TextSpan[]): TextSpan[] {
  const out: TextSpan[] = [];
  for (const span of spans) {
    let text = span.text.replace(/[ \t]+/g, ' ').replace(/ ?\n ?/g, '\n');
    const last = out[out.length - 1];
    if (!last || /\s$/.test(last.text)) text = text.replace(/^ /, '');
    if (!last) text = text.trimStart();
    if (!text) continue;
    if (last && LOOKS.every((look) => last[look] === span[look])) {
      last.text += text;
    } else {
      out.push({ ...span, text });
    }
  }
  while (out.length > 0) {
    const last = out[out.length - 1];
    last.text = last.text.trimEnd();
    if (last.text) break;
    out.pop();
  }
  return out;
}

/** Reads the HTML that mammoth (Word) and marked (Markdown) produce. */
export function htmlToBlocks(html: string): DocBlock[] {
  const blocks: DocBlock[] = [];
  const lists: { ordered: boolean; next: number }[] = [];
  const links: (string | undefined)[] = [];
  let spans: TextSpan[] = [];
  let bold = 0;
  let italic = 0;
  let strike = 0;
  let quote = 0;
  let code = 0;
  let pre = false;
  let preText = '';
  let type: DocBlock['type'] = 'p';
  let item: { marker?: string; level: number } | null = null;

  let tableDepth = 0;
  let rows: TableCell[][] = [];
  let cell: TableCell | null = null;
  let imagesInTable: DocBlock[] = [];

  const flush = () => {
    if (cell) {
      // Inside a table, block boundaries become line breaks within the cell.
      if (spans.length > 0 && !/\n$/.test(spans[spans.length - 1].text)) spans.push({ text: '\n' });
      return;
    }
    const clean = normalizeSpans(spans);
    spans = [];
    if (clean.length === 0) return;
    const block: DocBlock = { type, text: spansToText(clean) };
    if (clean.some((span) => span.bold || span.italic || span.strike || span.code || span.link)) block.spans = clean;
    if (quote > 0) block.quote = quote;
    if (type === 'p' && item) {
      block.type = 'li';
      block.level = item.level;
      if (item.marker) block.marker = item.marker;
      item = null;
    }
    blocks.push(block);
  };

  const closeCell = () => {
    if (!cell) return;
    cell.spans = normalizeSpans(spans);
    spans = [];
    cell = null;
  };

  const addText = (raw: string) => {
    const text = decodeHtmlEntities(raw);
    if (pre) {
      preText += text;
      return;
    }
    const span: TextSpan = { text: text.replace(/\s+/g, ' ') };
    if (bold > 0) span.bold = true;
    if (italic > 0) span.italic = true;
    if (strike > 0) span.strike = true;
    if (code > 0) span.code = true;
    const link = links[links.length - 1];
    if (link) span.link = link;
    spans.push(span);
  };

  let pos = 0;
  while (pos < html.length) {
    const open = html.indexOf('<', pos);
    if (open === -1) {
      addText(html.slice(pos));
      break;
    }
    if (open > pos) addText(html.slice(pos, open));
    if (html.startsWith('<!--', open)) {
      const end = html.indexOf('-->', open);
      pos = end === -1 ? html.length : end + 3;
      continue;
    }
    const close = html.indexOf('>', open);
    const nameMatch = /^<(\/?)([a-z][a-z0-9]*)/i.exec(html.slice(open, open + 20));
    if (close === -1 || !nameMatch) {
      addText('<');
      pos = open + 1;
      continue;
    }
    const tag = html.slice(open, close + 1);
    const closing = nameMatch[1] === '/';
    const name = nameMatch[2].toLowerCase();
    const step = closing ? -1 : 1;
    pos = close + 1;

    if (name === 'script' || name === 'style') {
      const end = closing ? -1 : html.toLowerCase().indexOf(`</${name}`, pos);
      if (end !== -1) pos = end;
    } else if (name === 'strong' || name === 'b') {
      bold = Math.max(0, bold + step);
    } else if (name === 'em' || name === 'i') {
      italic = Math.max(0, italic + step);
    } else if (name === 's' || name === 'del' || name === 'strike') {
      strike = Math.max(0, strike + step);
    } else if (name === 'input' && getHtmlAttribute(tag, 'type') === 'checkbox') {
      spans.push({ text: /\schecked\b/i.test(tag) ? '[x] ' : '[ ] ' });
    } else if (name === 'code') {
      code = Math.max(0, code + step);
    } else if (name === 'a') {
      if (closing) {
        links.pop();
      } else {
        const href = getHtmlAttribute(tag, 'href');
        links.push(href && /^(https?:|mailto:)/i.test(href) && URL.canParse(href) ? href : undefined);
      }
    } else if (name === 'br') {
      if (pre) preText += '\n';
      else spans.push({ text: '\n' });
    } else if (name === 'img') {
      const image: DocBlock = {
        type: 'image',
        text: getHtmlAttribute(tag, 'alt') ?? '',
        src: getHtmlAttribute(tag, 'src') ?? '',
      };
      if (tableDepth > 0) {
        imagesInTable.push(image);
      } else {
        flush();
        blocks.push(image);
      }
    } else if (/^h[1-6]$/.test(name)) {
      flush();
      type = closing ? 'p' : name === 'h1' ? 'h1' : name === 'h2' ? 'h2' : 'h3';
    } else if (name === 'ul' || name === 'ol') {
      flush();
      if (closing) lists.pop();
      else lists.push({ ordered: name === 'ol', next: Number(getHtmlAttribute(tag, 'start') ?? 1) });
    } else if (name === 'li') {
      flush();
      item = null;
      if (!closing) {
        const list = lists[lists.length - 1];
        const marker = list?.ordered ? `${list.next++}.` : undefined;
        if (cell) spans.push({ text: `${marker ?? '-'} ` });
        else item = { marker, level: Math.max(0, lists.length - 1) };
      }
    } else if (name === 'pre' && !cell) {
      flush();
      if (closing && preText.trim()) {
        blocks.push({ type: 'code', text: preText.replace(/^\n|\s+$/g, '') });
      }
      pre = !closing;
      preText = '';
    } else if (name === 'table') {
      // A table nested in a cell is flattened into that cell's text.
      if (!closing && tableDepth === 0) {
        flush();
        rows = [];
        imagesInTable = [];
      }
      tableDepth = Math.max(0, tableDepth + step);
      if (closing && tableDepth === 0) {
        closeCell();
        const filled = rows.filter((row) => row.length > 0);
        const text = filled.map((row) => row.map((c) => spansToText(c.spans)).join('\t')).join('\n');
        if (text.trim()) blocks.push({ type: 'table', text, rows: filled });
        blocks.push(...imagesInTable);
        rows = [];
      } else {
        flush();
      }
    } else if (tableDepth === 1 && name === 'tr') {
      closeCell();
      if (!closing) rows.push([]);
    } else if (tableDepth === 1 && (name === 'td' || name === 'th')) {
      closeCell();
      if (!closing) {
        const count = (attr: string) =>
          Math.min(1000, Math.max(1, Math.floor(Number(getHtmlAttribute(tag, attr))) || 1));
        cell = { spans: [], colSpan: count('colspan'), rowSpan: count('rowspan') };
        if (name === 'th') cell.header = true;
        const align = getHtmlAttribute(tag, 'align');
        if (align === 'center' || align === 'right') cell.align = align;
        if (rows.length === 0) rows.push([]);
        rows[rows.length - 1].push(cell);
        spans = [];
      }
    } else if (tableDepth > 1 && (name === 'td' || name === 'th') && closing) {
      spans.push({ text: ' ' });
    } else if (name === 'blockquote') {
      flush();
      quote = Math.max(0, quote + step);
    } else if (name === 'hr' && !cell) {
      flush();
      blocks.push({ type: 'hr', text: '' });
    } else if (/^(p|div|tr|hr|section|article|dt|dd)$/.test(name)) {
      flush();
    }
  }
  flush();

  return blocks;
}

function spansToMarkdown(spans: TextSpan[]): string {
  return spans
    .map((span) => {
      // Markers must touch the text they style, so surrounding spaces stay outside.
      const [, before, body, after] = /^(\s*)([\s\S]*?)(\s*)$/.exec(span.text)!;
      if (!body) return span.text;
      let text = span.code ? `\`${body}\`` : body;
      if (span.italic) text = `*${text}*`;
      if (span.bold) text = `**${text}**`;
      if (span.strike) text = `~~${text}~~`;
      if (span.link) text = `[${text}](${span.link})`;
      return before + text + after;
    })
    .join('');
}

/** Puts each cell at every grid position it covers; positions no cell covers hold null. */
export function tableToGrid(rows: TableCell[][]): (TableCell | null)[][] {
  const grid: (TableCell | null)[][] = rows.map(() => []);
  rows.forEach((row, r) => {
    let c = 0;
    for (const cell of row) {
      while (grid[r][c]) c++;
      for (let dr = 0; dr < cell.rowSpan && r + dr < rows.length; dr++) {
        for (let dc = 0; dc < cell.colSpan; dc++) grid[r + dr][c + dc] = cell;
      }
      c += cell.colSpan;
    }
  });
  const width = Math.max(0, ...grid.map((row) => row.length));
  return grid.map((row) => Array.from({ length: width }, (_, c) => row[c] ?? null));
}

/** Whether position (r, c) is the top-left corner of its cell. */
export function isCellOrigin(grid: (TableCell | null)[][], r: number, c: number): boolean {
  const cell = grid[r][c];
  return !!cell && grid[r - 1]?.[c] !== cell && grid[r][c - 1] !== cell;
}

function tableToMarkdown(rows: TableCell[][]): string {
  const grid = tableToGrid(rows);
  const lines = grid.map((row, r) => {
    const texts = row.map((cell, c) =>
      cell && isCellOrigin(grid, r, c)
        ? spansToMarkdown(cell.spans).replace(/\|/g, '\\|').replace(/\n/g, '<br>')
        : ''
    );
    return `| ${texts.join(' | ')} |`;
  });
  const rules = (grid[0] ?? []).map((cell) => (cell?.align === 'center' ? ' :-: |' : cell?.align === 'right' ? ' --: |' : ' --- |'));
  lines.splice(1, 0, `|${rules.join('')}`);
  return lines.join('\n');
}

export function imagePlaceholder(block: DocBlock): string {
  return block.text ? `[Image: ${block.text}]` : '[Image]';
}

export function blocksToMarkdown(blocks: DocBlock[]): string {
  return blocks
    .map((block) => {
      const text = (block.spans ? spansToMarkdown(block.spans) : block.text).replace(/\n/g, '  \n');
      switch (block.type) {
        case 'h1':
          return `# ${text}`;
        case 'h2':
          return `## ${text}`;
        case 'h3':
          return `### ${text}`;
        case 'li':
          return `${'    '.repeat(block.level ?? 0)}${block.marker ?? '-'} ${text}`;
        case 'code':
          return `\`\`\`\n${block.text}\n\`\`\``;
        case 'table':
          return tableToMarkdown(block.rows ?? []);
        case 'image':
          return imagePlaceholder(block);
        case 'hr':
          return '---';
        default:
          return text.replace(/^/gm, '> '.repeat(block.quote ?? 0));
      }
    })
    .join('\n\n');
}

export type DevicePerformance = 'standard' | 'strong';
export type ImageOutputMode = 'individual' | 'zip';

export function getPdfImageRenderScale(
  tier: DocumentQualityTier | DevicePerformance = 'standard'
): number {
  if (tier === 'eco') return 1.0;
  if (tier === 'pro' || tier === 'strong') return 2.5;
  if (tier === 'ultra') return 3.0;
  return 1.75;
}

/** Plenty for a page on the screen, without filling the memory. */
export const MAX_SCREEN_PIXELS = 64_000_000;

/** Browsers cannot draw a picture above a certain size, so huge pages get the largest scale that works. */
export function limitRenderScale(width: number, height: number, scale: number, maxPixels = 16384 ** 2): number {
  return Math.min(scale, 32767 / Math.max(width, height), Math.sqrt(maxPixels / (width * height)));
}

export type DocumentQualityTier = 'eco' | 'standard' | 'pro' | 'ultra';

export interface DocumentTierProfile {
  tier: DocumentQualityTier;
  scale: number;
  textFirst: boolean;
  skipGraphics: boolean;
  aggressiveCleanup: boolean;
  preserveFullFormatting: boolean;
  highPrecisionAssets: boolean;
  canvasQuality: number;
  pdfMarginPt: number;
  pdfLineHeightScale: number;
  useObjectStreams: boolean;
}

export function getDocumentTierProfile(
  tier: DocumentQualityTier = 'standard'
): DocumentTierProfile {
  switch (tier) {
    case 'eco':
      return {
        tier: 'eco',
        scale: 1.0,
        textFirst: true,
        skipGraphics: true,
        aggressiveCleanup: true,
        preserveFullFormatting: false,
        highPrecisionAssets: false,
        canvasQuality: 0.72,
        pdfMarginPt: 40,
        pdfLineHeightScale: 0.92,
        useObjectStreams: true,
      };
    case 'pro':
      return {
        tier: 'pro',
        scale: 2.5,
        textFirst: false,
        skipGraphics: false,
        aggressiveCleanup: false,
        preserveFullFormatting: true,
        highPrecisionAssets: true,
        canvasQuality: 0.95,
        pdfMarginPt: 56,
        pdfLineHeightScale: 1.06,
        useObjectStreams: true,
      };
    case 'ultra':
      return {
        tier: 'ultra',
        scale: 3.0,
        textFirst: false,
        skipGraphics: false,
        aggressiveCleanup: false,
        preserveFullFormatting: true,
        highPrecisionAssets: true,
        canvasQuality: 1.0,
        pdfMarginPt: 60,
        pdfLineHeightScale: 1.12,
        useObjectStreams: false,
      };
    case 'standard':
    default:
      return {
        tier: 'standard',
        scale: 1.75,
        textFirst: false,
        skipGraphics: false,
        aggressiveCleanup: false,
        preserveFullFormatting: true,
        highPrecisionAssets: false,
        canvasQuality: 0.88,
        pdfMarginPt: 54,
        pdfLineHeightScale: 1.0,
        useObjectStreams: true,
      };
  }
}

export function formatPageImageFileName(
  baseName: string,
  pageNumber: number,
  totalPages: number,
  ext: 'png' | 'jpg'
): string {
  if (totalPages <= 1) {
    return `${baseName}.${ext}`;
  }
  return `${baseName}-page-${String(pageNumber).padStart(3, '0')}.${ext}`;
}

export function formatConvertedImageFileName(
  originalName: string,
  ext: 'png' | 'jpg',
  usedNames?: Set<string>
): string {
  return uniqueFileName(`${stripExtension(originalName) || 'image'}.${ext}`, usedNames ?? new Set());
}

/** The name itself, or with -2, -3... when it was already used. */
export function uniqueFileName(fileName: string, usedNames: Set<string>): string {
  const base = stripExtension(fileName);
  let candidate = fileName;
  for (let n = 2; usedNames.has(candidate.toLowerCase()); n++) {
    candidate = `${base}-${n}${fileName.slice(base.length)}`;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

export function parseSpreadsheetCellValue(raw: string): string | number {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  // "150.000" is 150 thousand in Vietnam and much of Europe, so it stays as written.
  const isUnclear = /^-?[1-9]\d{0,2}\.\d{3}$/.test(trimmed);
  if (!isUnclear && /^-?(0|[1-9]\d*)(\.\d+)?$/.test(trimmed)) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed) && Math.abs(parsed) <= Number.MAX_SAFE_INTEGER) {
      return parsed;
    }
  }
  return trimmed;
}

export function groupPdfTextItemsToTableRows(
  items: TextItemCoord[],
  rules?: PageRules
): (string | number)[][] {
  const visible = items.filter((item) => item.str?.trim());
  const tables = rules ? findRuledTables(rules, visible).sort((a, b) => b.top - a.top) : [];
  // Tables drawn with lines keep exactly their own cells; the text between them is told apart by its gaps.
  const rows: (string | number)[][] = [];
  let rest = visible.filter((item) => !tables.some((table) => isInTable(item, table) || table.rows.some((row) => row.some((cell) => cell.items.includes(item)))));
  for (const table of tables) {
    rows.push(...groupItemsByGaps(rest.filter((item) => item.y >= table.top)));
    rest = rest.filter((item) => item.y < table.top);
    const cells = table.rows.map((row) => row.map((cell) => ({ ...cell, ...readCell(cell.items, cell.left, cell.right) })));
    const grid = tableToGrid(cells);
    rows.push(...grid.map((row, r) => row.map((cell, c) => (cell && isCellOrigin(grid, r, c) ? parseSpreadsheetCellValue(spansToText(cell.spans)) : ''))));
  }
  return [...rows, ...groupItemsByGaps(rest)].filter((row) => row.some((cell) => cell !== ''));
}

function groupItemsByGaps(items: TextItemCoord[]): (string | number)[][] {
  const nonEmpty = items.filter((item) => item.str && item.str.trim().length > 0);
  if (nonEmpty.length === 0) return [];

  const sorted = [...nonEmpty].sort((a, b) => {
    const yTol = Math.max(3, Math.min(a.height || 10, b.height || 10) * 0.45);
    if (Math.abs(b.y - a.y) > yTol) {
      return b.y - a.y;
    }
    return a.x - b.x;
  });

  interface RowBucket {
    y: number;
    height: number;
    items: TextItemCoord[];
  }

  const rowBuckets: RowBucket[] = [];
  for (const item of sorted) {
    const last = rowBuckets[rowBuckets.length - 1];
    const tol = Math.max(3, Math.max(item.height || 10, last?.height || 10) * 0.45);
    if (last && Math.abs(item.y - last.y) <= tol) {
      last.items.push(item);
      last.y = (last.y + item.y) / 2;
      last.height = Math.max(last.height, item.height || 10);
    } else {
      rowBuckets.push({
        y: item.y,
        height: item.height || 10,
        items: [item],
      });
    }
  }

  interface CellSegment {
    x: number;
    endX: number;
    text: string;
  }

  const rowSegments: CellSegment[][] = [];

  for (const bucket of rowBuckets) {
    bucket.items.sort((a, b) => a.x - b.x);
    const segments: CellSegment[] = [];

    for (const part of bucket.items) {
      const partText = part.str.replace(/\s+/g, ' ').trim();
      if (!partText) continue;
      const partWidth = Math.max(0, part.width || partText.length * 4);
      const prev = segments[segments.length - 1];
      const cellGapThreshold = Math.max(10, (part.height || 10) * 0.95);

      if (prev && part.x - prev.endX <= cellGapThreshold) {
        const needsSpace = part.x - prev.endX > Math.max(1.5, (part.height || 10) * 0.15);
        prev.text = needsSpace ? `${prev.text} ${partText}` : `${prev.text}${partText}`;
        prev.endX = Math.max(prev.endX, part.x + partWidth);
      } else {
        segments.push({
          x: part.x,
          endX: part.x + partWidth,
          text: partText,
        });
      }
    }

    if (segments.length > 0) {
      rowSegments.push(segments);
    }
  }

  // Columns are the strips that texts above each other share, so numbers lined up at the right stay in
  // one column. Read from the bottom up, because headings can run across several columns.
  const rows: (string | number)[][] = [];
  let columns: { x: number; endX: number }[] = [];
  let block: CellSegment[][] = [];
  const touched = (segment: CellSegment) => columns.flatMap((c, at) => (segment.x < c.endX && segment.endX > c.x ? [at] : []));
  const finishBlock = () => {
    for (const segments of block) {
      const row: (string | number)[] = [];
      for (const segment of segments) {
        const at = touched(segment)[0] ?? 0;
        row[at] = parseSpreadsheetCellValue(segment.text);
      }
      rows.unshift(Array.from(row, (cell) => cell ?? ''));
    }
    columns = [];
    block = [];
  };
  for (const segments of rowSegments.reverse()) {
    if (segments.length > 1) {
      const places = segments.map((segment) => touched(segment)[0]).filter((at) => at !== undefined);
      if (new Set(places).size < places.length) finishBlock();
    }
    for (const segment of segments) {
      const at = touched(segment);
      if (at.length === 1 && segments.length > 1) {
        const column = columns[at[0]];
        column.x = Math.min(column.x, segment.x);
        column.endX = Math.max(column.endX, segment.endX);
      } else if (at.length === 0 && segments.length > 1) {
        columns.push({ x: segment.x, endX: segment.endX });
        columns.sort((a, b) => a.x - b.x);
      }
    }
    block.push(segments);
  }
  finishBlock();
  return rows;
}

export function emuToPdfPoints(emu: number): number {
  if (!Number.isFinite(emu)) return 0;
  return emu / 12700;
}

export function parseHexRgbColor(hex: string): { r: number; g: number; b: number } | null {
  const clean = hex.replace(/^#/, '').trim();
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return null;
  const r = Number.parseInt(clean.slice(0, 2), 16) / 255;
  const g = Number.parseInt(clean.slice(2, 4), 16) / 255;
  const b = Number.parseInt(clean.slice(4, 6), 16) / 255;
  return { r, g, b };
}

export interface ImageToPdfPlan {
  targetWidth: number;
  targetHeight: number;
  outputMime: 'image/png' | 'image/jpeg';
  jpegQuality: number;
}

export function getImageToPdfPlan(
  uprightWidth: number,
  uprightHeight: number,
  isPng: boolean,
  hasAlpha: boolean,
  tier: DocumentQualityTier = 'standard'
): ImageToPdfPlan {
  const safeW = Math.max(1, Math.round(uprightWidth));
  const safeH = Math.max(1, Math.round(uprightHeight));
  const longest = Math.max(safeW, safeH);

  let maxDim = Number.POSITIVE_INFINITY;
  let jpegQuality = 0.88;
  let outputMime: 'image/png' | 'image/jpeg' = 'image/jpeg';

  if (tier === 'eco') {
    maxDim = 1600;
    jpegQuality = 0.72;
    outputMime = 'image/jpeg';
  } else if (tier === 'pro') {
    maxDim = 3200;
    jpegQuality = 0.95;
    outputMime = isPng && hasAlpha ? 'image/png' : 'image/jpeg';
  } else if (tier === 'ultra') {
    maxDim = Number.POSITIVE_INFINITY;
    jpegQuality = 1.0;
    outputMime = isPng ? 'image/png' : 'image/jpeg';
  } else {
    maxDim = 2200;
    jpegQuality = 0.88;
    outputMime = isPng && hasAlpha ? 'image/png' : 'image/jpeg';
  }

  const ratio = Number.isFinite(maxDim) ? Math.min(1, maxDim / longest) : 1;
  return {
    targetWidth: Math.max(1, Math.round(safeW * ratio)),
    targetHeight: Math.max(1, Math.round(safeH * ratio)),
    outputMime,
    jpegQuality,
  };
}

export function detectHasTransparentPixel(rgbaData: Uint8ClampedArray): boolean {
  for (let i = 3; i < rgbaData.length; i += 4) {
    if (rgbaData[i] < 255) {
      return true;
    }
  }
  return false;
}

export function getDefaultPreviewOpen(
  mimeType: string,
  fileName: string,
  isZip = false,
  hasIndividualImages = false
): boolean {
  const lower = fileName.toLowerCase();
  if (mimeType === 'application/pdf' || lower.endsWith('.pdf')) {
    return true;
  }
  if (
    mimeType.startsWith('image/') ||
    lower.endsWith('.png') ||
    lower.endsWith('.jpg') ||
    lower.endsWith('.jpeg') ||
    hasIndividualImages ||
    isZip
  ) {
    return true;
  }
  return false;
}

export function normalizePreviewText(raw: string, maxChars = 3500): {
  text: string;
  truncated: boolean;
} {
  const normalized = raw.replace(/\r\n/g, '\n').trim();
  if (normalized.length <= maxChars) {
    return { text: normalized, truncated: false };
  }
  return {
    text: normalized.slice(0, maxChars).trimEnd(),
    truncated: true,
  };
}
