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
  pdf: { id: 'pdf', label: 'PDF Document (.pdf)', extension: '.pdf', accept: '.pdf,application/pdf' },
  docx: {
    id: 'docx',
    label: 'Word Document (.docx)',
    extension: '.docx',
    accept: '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  pptx: {
    id: 'pptx',
    label: 'PowerPoint Presentation (.pptx)',
    extension: '.pptx',
    accept: '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  xlsx: {
    id: 'xlsx',
    label: 'Excel Workbook (.xlsx)',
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
    label: 'CSV Spreadsheet (.csv)',
    extension: '.csv',
    accept: '.csv,text/csv',
  },
  md: { id: 'md', label: 'Markdown (.md)', extension: '.md', accept: '.md,.markdown,text/markdown' },
  txt: { id: 'txt', label: 'Plain Text (.txt)', extension: '.txt', accept: '.txt,text/plain' },
  html: { id: 'html', label: 'HTML Web Page (.html)', extension: '.html', accept: '.html,text/html' },
  png: { id: 'png', label: 'PNG Image (.png)', extension: '.png', accept: '.png,image/png' },
  jpg: { id: 'jpg', label: 'JPG Image (.jpg)', extension: '.jpg', accept: '.jpg,.jpeg,image/jpeg' },
  webp: { id: 'webp', label: 'WebP Image (.webp)', extension: '.webp', accept: '.webp,image/webp' },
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

export function detectSourceFormat(fileName: string, mimeType = ''): SourceFormat | null {
  const lower = fileName.toLowerCase().trim();
  if (lower.endsWith('.pdf') || mimeType === 'application/pdf') return 'pdf';
  if (
    lower.endsWith('.docx') ||
    mimeType === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  ) {
    return 'docx';
  }
  if (
    lower.endsWith('.pptx') ||
    mimeType === 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  ) {
    return 'pptx';
  }
  if (
    lower.endsWith('.xlsx') ||
    mimeType === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  ) {
    return 'xlsx';
  }
  if (lower.endsWith('.xls') || mimeType === 'application/vnd.ms-excel') {
    return 'xls';
  }
  if (lower.endsWith('.csv') || mimeType === 'text/csv') {
    return 'csv';
  }
  if (lower.endsWith('.md') || lower.endsWith('.markdown') || mimeType === 'text/markdown') {
    return 'md';
  }
  if (lower.endsWith('.txt') || mimeType === 'text/plain') return 'txt';
  if (lower.endsWith('.png') || mimeType === 'image/png') return 'png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg') || mimeType === 'image/jpeg') return 'jpg';
  if (lower.endsWith('.webp') || mimeType === 'image/webp') return 'webp';
  return null;
}

export function formatFileSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(kb < 10 ? 1 : 0)} KB`;
  const mb = kb / 1024;
  return `${mb.toFixed(mb < 10 ? 2 : 1)} MB`;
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
    return { pages: [], error: 'The document has no pages.' };
  }
  const trimmed = input.trim();
  if (!trimmed) {
    return { pages: [], error: 'Enter page numbers or ranges (for example: 1-3, 5).' };
  }

  const tokens = trimmed.split(',').map((t) => t.trim()).filter(Boolean);
  if (tokens.length === 0) {
    return { pages: [], error: 'Enter at least one page number.' };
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
          error: `Page range "${token}" is outside 1-${totalPages}.`,
        };
      }
      if (start > end) {
        return {
          pages: [],
          error: `Invalid range "${token}": start page cannot exceed end page.`,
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
          error: `Page ${page} is outside 1-${totalPages}.`,
        };
      }
      selected.add(page);
      continue;
    }

    return {
      pages: [],
      error: `Invalid page entry "${token}". Use numbers or ranges like 1-3, 5.`,
    };
  }

  return { pages: Array.from(selected).sort((a, b) => a - b) };
}

export interface TextItemCoord {
  str: string;
  x: number;
  y: number;
  height: number;
  width: number;
}

export function groupPdfTextItemsToLines(items: TextItemCoord[]): string[] {
  const nonEmpty = items.filter((item) => item.str && item.str.trim().length > 0);
  if (nonEmpty.length === 0) return [];

  // Sort top-to-bottom (higher Y first in PDF coordinates), then left-to-right
  const sorted = [...nonEmpty].sort((a, b) => {
    const yTol = Math.max(3, Math.min(a.height || 10, b.height || 10) * 0.45);
    if (Math.abs(b.y - a.y) > yTol) {
      return b.y - a.y;
    }
    return a.x - b.x;
  });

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

  const lines: string[] = [];
  let prevY: number | null = null;
  let prevHeight = 12;

  for (const bucket of buckets) {
    bucket.items.sort((a, b) => a.x - b.x);
    let lineText = '';
    let lastEndX: number | null = null;

    for (const part of bucket.items) {
      const text = part.str;
      if (lastEndX !== null) {
        const gap = part.x - lastEndX;
        const spaceThreshold = Math.max(1.5, (part.height || 10) * 0.18);
        if (gap > spaceThreshold && !lineText.endsWith(' ') && !text.startsWith(' ')) {
          lineText += ' ';
        }
      }
      lineText += text;
      lastEndX = part.x + Math.max(0, part.width || text.length * 4);
    }

    const cleaned = lineText.replace(/\s+/g, ' ').trim();
    if (!cleaned) continue;

    if (prevY !== null) {
      const verticalGap = prevY - bucket.y;
      if (verticalGap > Math.max(prevHeight, bucket.height) * 1.75) {
        lines.push('');
      }
    }

    lines.push(cleaned);
    prevY = bucket.y;
    prevHeight = bucket.height;
  }

  return lines;
}

export function linesToMarkdown(lines: string[]): string {
  const out: string[] = [];
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line) {
      if (out.length > 0 && out[out.length - 1] !== '') {
        out.push('');
      }
      continue;
    }

    const prevEmpty = i === 0 || lines[i - 1] === '';
    const nextEmpty = i === lines.length - 1 || lines[i + 1] === '';

    if (/^[•●▪‣-]\s+/.test(line)) {
      out.push(`- ${line.replace(/^[•●▪‣-]\s+/, '')}`);
    } else if (prevEmpty && nextEmpty && line.length <= 68 && !/[.!?]$/.test(line)) {
      out.push(out.length === 0 ? `# ${line}` : `## ${line}`);
    } else {
      out.push(line);
    }
  }
  return out.join('\n').trim();
}

export function sanitizeWinAnsiText(text: string): string {
  return text
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u2014/g, '--')
    .replace(/\u2013/g, '-')
    .replace(/\u2026/g, '...')
    .replace(/[\u2022\u25CF\u25AA]/g, '*')
    .replace(/\u00A0/g, ' ')
    .replace(/[^\x20-\x7E\xA0-\xFF]/g, '?');
}

export interface DocBlock {
  type: 'h1' | 'h2' | 'h3' | 'p' | 'li' | 'code';
  text: string;
}

function decodeHtmlEntities(input: string): string {
  return input
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&nbsp;/g, ' ');
}

function stripTags(html: string): string {
  return decodeHtmlEntities(html.replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, ''))
    .replace(/[ \t]+/g, ' ')
    .trim();
}

export function htmlToBlocks(html: string): DocBlock[] {
  const blocks: DocBlock[] = [];
  const blockRegex = /<(h1|h2|h3|h4|p|li|blockquote|pre)[^>]*>([\s\S]*?)<\/\1>/gi;
  let match: RegExpExecArray | null;

  while ((match = blockRegex.exec(html)) !== null) {
    const tag = match[1].toLowerCase();
    const rawInner = match[2];
    const text = stripTags(rawInner);
    if (!text) continue;

    if (tag === 'h1') blocks.push({ type: 'h1', text });
    else if (tag === 'h2') blocks.push({ type: 'h2', text });
    else if (tag === 'h3' || tag === 'h4') blocks.push({ type: 'h3', text });
    else if (tag === 'li') blocks.push({ type: 'li', text });
    else if (tag === 'pre') blocks.push({ type: 'code', text });
    else blocks.push({ type: 'p', text });
  }

  if (blocks.length === 0) {
    const plain = stripTags(html);
    if (plain) {
      for (const para of plain.split(/\n{2,}/)) {
        const cleaned = para.trim();
        if (cleaned) blocks.push({ type: 'p', text: cleaned });
      }
    }
  }

  return blocks;
}

export function blocksToMarkdown(blocks: DocBlock[]): string {
  return blocks
    .map((block) => {
      switch (block.type) {
        case 'h1':
          return `# ${block.text}`;
        case 'h2':
          return `## ${block.text}`;
        case 'h3':
          return `### ${block.text}`;
        case 'li':
          return `- ${block.text}`;
        case 'code':
          return `\`\`\`\n${block.text}\n\`\`\``;
        default:
          return block.text;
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
  const base = stripExtension(originalName) || 'image';
  let candidate = `${base}.${ext}`;
  if (!usedNames) {
    return candidate;
  }
  let suffix = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    candidate = `${base}-${suffix}.${ext}`;
    suffix += 1;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

export function parseSpreadsheetCellValue(raw: string): string | number {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(trimmed)) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed) && Math.abs(parsed) <= Number.MAX_SAFE_INTEGER) {
      return parsed;
    }
  }
  return trimmed;
}

export function groupPdfTextItemsToTableRows(
  items: TextItemCoord[]
): (string | number)[][] {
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
  const allXPositions: number[] = [];
  let maxItemHeight = 10;

  for (const bucket of rowBuckets) {
    bucket.items.sort((a, b) => a.x - b.x);
    maxItemHeight = Math.max(maxItemHeight, bucket.height);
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
        allXPositions.push(part.x);
      }
    }

    if (segments.length > 0) {
      rowSegments.push(segments);
    }
  }

  if (rowSegments.length === 0) return [];

  // Cluster segment X coordinates into shared column anchors
  const sortedX = [...allXPositions].sort((a, b) => a - b);
  const colTol = Math.max(14, maxItemHeight * 1.4);
  const colClusters: { sum: number; count: number; anchor: number }[] = [];

  for (const x of sortedX) {
    const last = colClusters[colClusters.length - 1];
    if (last && Math.abs(x - last.anchor) <= colTol) {
      last.sum += x;
      last.count += 1;
      last.anchor = last.sum / last.count;
    } else {
      colClusters.push({ sum: x, count: 1, anchor: x });
    }
  }

  const colAnchors = colClusters.map((c) => c.anchor);
  const rows: (string | number)[][] = [];

  for (const segments of rowSegments) {
    const row: string[] = new Array(colAnchors.length).fill('');
    let minAllowedCol = 0;

    for (const seg of segments) {
      let bestCol = minAllowedCol;
      let bestDist = Infinity;

      for (let c = minAllowedCol; c < colAnchors.length; c++) {
        const dist = Math.abs(seg.x - colAnchors[c]);
        if (dist < bestDist) {
          bestDist = dist;
          bestCol = c;
        }
      }

      if (bestCol < colAnchors.length) {
        if (!row[bestCol]) {
          row[bestCol] = seg.text;
          minAllowedCol = Math.min(colAnchors.length - 1, bestCol + 1);
        } else {
          // If at the rightmost anchor and multiple segments land here, join cleanly
          row[bestCol] = `${row[bestCol]} ${seg.text}`.trim();
        }
      }
    }

    // Trim trailing empty cells per row
    let lastNonEmpty = row.length - 1;
    while (lastNonEmpty >= 0 && !row[lastNonEmpty]) {
      lastNonEmpty -= 1;
    }
    if (lastNonEmpty >= 0) {
      rows.push(
        row.slice(0, lastNonEmpty + 1).map((cell) => parseSpreadsheetCellValue(cell))
      );
    }
  }

  return rows;
}

export function emuToPdfPoints(emu: number): number {
  if (!Number.isFinite(emu)) return 0;
  return emu / 12700;
}

export function resolvePptxTargetPath(baseDir: string, target: string): string {
  const cleanedTarget = target.replace(/\\/g, '/').trim();
  if (cleanedTarget.startsWith('/')) {
    return cleanedTarget.replace(/^\/+/, '');
  }
  const parts = baseDir
    .replace(/\\/g, '/')
    .split('/')
    .filter(Boolean);
  for (const segment of cleanedTarget.split('/')) {
    if (!segment || segment === '.') continue;
    if (segment === '..') {
      parts.pop();
    } else {
      parts.push(segment);
    }
  }
  return parts.join('/');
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
