export type SourceFormat = 'pdf' | 'docx' | 'md' | 'txt' | 'png' | 'jpg' | 'webp';
export type TargetFormat = 'pdf' | 'png' | 'jpg' | 'txt' | 'md' | 'docx' | 'html';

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
  md: { id: 'md', label: 'Markdown (.md)', extension: '.md', accept: '.md,.markdown,text/markdown' },
  txt: { id: 'txt', label: 'Plain Text (.txt)', extension: '.txt', accept: '.txt,text/plain' },
  html: { id: 'html', label: 'HTML Web Page (.html)', extension: '.html', accept: '.html,text/html' },
  png: { id: 'png', label: 'PNG Image (.png)', extension: '.png', accept: '.png,image/png' },
  jpg: { id: 'jpg', label: 'JPG Image (.jpg)', extension: '.jpg', accept: '.jpg,.jpeg,image/jpeg' },
  webp: { id: 'webp', label: 'WebP Image (.webp)', extension: '.webp', accept: '.webp,image/webp' },
};

export const CONVERSION_MATRIX: Record<SourceFormat, TargetFormat[]> = {
  pdf: ['png', 'jpg', 'txt', 'md', 'docx'],
  png: ['pdf'],
  jpg: ['pdf'],
  webp: ['pdf'],
  docx: ['pdf', 'html', 'txt', 'md'],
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

export function getPdfImageRenderScale(performance: DevicePerformance): number {
  return performance === 'strong' ? 2.5 : 1.75;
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

