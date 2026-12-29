import type { PDFPageProxy } from 'pdfjs-dist';
import type { PageTextItem } from './pageText';
import type { PageRules } from './pdfTables';
import { type PageExtractedLines, measureLetterWidths } from './protectRedact';

// Reads how the text of a PDF page looks, and the pictures on it, for PDF to Word.

export interface TextLook {
  font?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** "RRGGBB"; not set for black. */
  color?: string;
}

export interface PagePicture {
  x: number;
  y: number;
  width: number;
  height: number;
  bytes: Uint8Array;
  type: 'png' | 'jpg';
}

type Matrix = readonly number[];
const multiply = (m: Matrix, n: Matrix): number[] => [
  m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
];
/** [left, bottom, right, top] around a rectangle that a matrix may have turned. */
const boundsOf = (m: Matrix, [x1, y1, x2, y2]: Matrix): number[] => {
  const xs = [x1, x2].flatMap((x) => [y1, y2].map((y) => m[0] * x + m[2] * y + m[4]));
  const ys = [x1, x2].flatMap((x) => [y1, y2].map((y) => m[1] * x + m[3] * y + m[5]));
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
};

const KNOWN_FONTS: [RegExp, string][] = [
  [/times|tinos|liberation ?serif|nimbusrom|^cm(r|b|ti|sl)|^sfr|^lmroman/i, 'Times New Roman'],
  [/arial ?narrow/i, 'Arial Narrow'],
  [/arial|arimo|helvetica|liberation ?sans|nimbussan/i, 'Arial'],
  [/calibri|carlito/i, 'Calibri'],
  [/courier|cousine|liberation ?mono|^cmtt|nimbusmon/i, 'Courier New'],
  [/cambria|caladea/i, 'Cambria'],
  [/georgia|gelasio/i, 'Georgia'],
  [/comic ?sans/i, 'Comic Sans MS'],
  [/trebuchet/i, 'Trebuchet MS'],
];
/** The name Word knows a font by: "ABCDEF+TimesNewRomanPS-BoldMT" is Times New Roman. */
export function readFontName(name: string): string | undefined {
  const plain = name.replace(/^[A-Z]{6}\+/, '');
  const known = KNOWN_FONTS.find(([pattern]) => pattern.test(plain));
  if (known) return known[1];
  const family = plain
    .replace(/[-,](?=[A-Z]).*$|(PS)?MT$/g, '')
    .replace(/(Regular|Bold|Italic|Oblique|Light|Medium|Semi|Demi)+$/, '')
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .trim();
  return /^[A-Za-z][A-Za-z ]{2,}$/.test(family) ? family : undefined;
}

const isPale = (color: string) => {
  const [r, g, b] = [0, 2, 4].map((at) => Number.parseInt(color.slice(at, at + 2), 16));
  return r * 0.3 + g * 0.59 + b * 0.11 > 205;
};

/** The look of each piece of text, in the same order. */
export async function readTextLooks(
  page: PDFPageProxy,
  texts: PageTextItem[],
  rules: PageRules,
  matrix: Matrix,
  ops: Record<string, number>
): Promise<TextLook[]> {
  // The letters are measured in shares of the page as it is shown.
  const target: PageExtractedLines = { pageNumber: page.pageNumber, lines: [] };
  await measureLetterWidths({ getPage: async () => page } as never, [target], ops as never);
  const viewport = page.getViewport({ scale: 1 });
  const colors = new Map<number, { x: number; color: string }[]>();
  for (const { from, color, text } of target.drawnLetters ?? []) {
    if (!text.trim() || !color) continue;
    const [x, y] = viewport.convertToPdfPoint(from.x * viewport.width, from.y * viewport.height);
    const row = colors.get(Math.round(y));
    if (row) row.push({ x, color });
    else colors.set(Math.round(y), [{ x, color }]);
  }

  return texts.map(({ str, transform, width, height, fontName }) => {
    let font: { name?: string; bold?: boolean; black?: boolean; italic?: boolean } | undefined;
    try {
      font = fontName ? page.commonObjs.get(fontName) : undefined;
    } catch {
      // A font that could not be loaded: the text keeps the usual look.
    }
    const name = font?.name ?? '';
    const [x, y] = [transform[4], transform[5]];
    const lead = str.length - str.trimStart().length;
    const color = [0, -1, 1]
      .flatMap((step) => colors.get(Math.round(y) + step) ?? [])
      .find((letter) => letter.x >= x - 1 && letter.x <= x + Math.max(2, (width * (lead + 1)) / Math.max(1, str.length)))?.color;
    const [left, base] = [matrix[0] * x + matrix[2] * y + matrix[4], matrix[1] * x + matrix[3] * y + matrix[5]];
    const size = Math.abs(height) || 11;
    return {
      font: readFontName(name),
      size: Math.round(size * 2) / 2,
      bold: !!font?.bold || !!font?.black || /bold|black|heavy/i.test(name) || undefined,
      italic: !!font?.italic || /ital|obliq/i.test(name) || undefined,
      underline:
        (!!str.trim() &&
          rules.horizontal.some(
            (rule) => rule.at < base && rule.at > base - size * 0.17 && rule.from <= left + 1.5 && rule.to >= left + width - 1.5 - (str.length - str.trimEnd().length) * size * 0.3
          )) || undefined,
      // White letters stood on a colour that the Word file does not have, so they turn black.
      color: color && color !== '000000' && !isPale(color) ? color : undefined,
    };
  });
}

interface PdfImage {
  width: number;
  height: number;
  kind?: number;
  data?: Uint8Array | Uint8ClampedArray | null;
  bitmap?: ImageBitmap | null;
}

function toCanvas(image: PdfImage): CanvasImageSource | null {
  if (image.bitmap) return image.bitmap;
  const { width, height, data, kind } = image;
  if (!data) return null;
  const pixels = new ImageData(width, height);
  const out = pixels.data;
  if (kind === 1) {
    const rowSize = (width + 7) >> 3;
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        const at = (y * width + x) * 4;
        out[at] = out[at + 1] = out[at + 2] = data[y * rowSize + (x >> 3)] & (0x80 >> (x & 7)) ? 255 : 0;
        out[at + 3] = 255;
      }
    }
  } else if (kind === 2) {
    for (let from = 0, to = 0; to < out.length; from += 3, to += 4) {
      [out[to], out[to + 1], out[to + 2], out[to + 3]] = [data[from], data[from + 1], data[from + 2], 255];
    }
  } else out.set(data.subarray(0, out.length));
  const canvas = document.createElement('canvas');
  [canvas.width, canvas.height] = [width, height];
  canvas.getContext('2d')!.putImageData(pixels, 0, 0);
  return canvas;
}

/** More pictures than this on one page are the strips and tiles of a drawing, not pictures. */
const MAX_PICTURES = 40;

/** The pictures of a page as they show on it, and how many could not be read. */
export async function readPagePictures(
  page: PDFPageProxy,
  list: { fnArray: ArrayLike<number>; argsArray: ArrayLike<unknown> },
  ops: Record<string, number>,
  startMatrix: Matrix,
  hasText: boolean
): Promise<{ pictures: PagePicture[]; missing: number }> {
  const [left, bottom, right, top] = boundsOf(startMatrix, page.view);
  const found: { matrix: Matrix; clip: number[]; image: string | PdfImage }[] = [];
  let state = { ctm: startMatrix, clip: [left, bottom, right, top] };
  const stack: (typeof state)[] = [];
  let clips = false;
  for (let i = 0; i < list.fnArray.length; i++) {
    const fn = list.fnArray[i];
    const args = list.argsArray[i] as unknown[];
    const cut = (box: Matrix) => {
      const [x1, y1, x2, y2] = boundsOf(state.ctm, box);
      const [a, b, c, d] = state.clip;
      state = { ...state, clip: [Math.max(a, x1), Math.max(b, y1), Math.min(c, x2), Math.min(d, y2)] };
    };
    if (fn === ops.save) stack.push(state);
    else if (fn === ops.restore || fn === ops.paintFormXObjectEnd) state = stack.pop() ?? state;
    else if (fn === ops.transform) state = { ...state, ctm: multiply(state.ctm, args as number[]) };
    else if (fn === ops.paintFormXObjectBegin) {
      stack.push(state);
      if (args?.[0]) state = { ...state, ctm: multiply(state.ctm, args[0] as number[]) };
      if (args?.[1]) cut(args[1] as number[]);
    } else if (fn === ops.clip || fn === ops.eoClip) clips = true;
    else if (fn === ops.constructPath) {
      const box = args?.[2] as number[] | null;
      if (clips && box && Number.isFinite(box[0])) cut(box);
      clips = false;
    } else if (fn === ops.paintImageXObject) found.push({ matrix: state.ctm, clip: state.clip, image: args[0] as string });
    else if (fn === ops.paintInlineImageXObject) found.push({ matrix: state.ctm, clip: state.clip, image: args[0] as PdfImage });
  }

  const pictures: PagePicture[] = [];
  let missing = 0;
  const shown = found.filter(({ matrix, clip }) => {
    const [x1, y1, x2, y2] = boundsOf(matrix, [0, 0, 1, 1]);
    const [width, height] = [Math.min(x2, clip[2]) - Math.max(x1, clip[0]), Math.min(y2, clip[3]) - Math.max(y1, clip[1])];
    // A picture behind all of the text is the paper or a scan.
    return width >= 8 && height >= 8 && !(hasText && width * height > (right - left) * (top - bottom) * 0.8);
  });
  if (shown.length > MAX_PICTURES || typeof document === 'undefined') return { pictures, missing: shown.length };
  for (const { matrix, clip, image } of shown) {
    const box = boundsOf(matrix, [0, 0, 1, 1]);
    const [x1, y1, x2, y2] = [Math.max(box[0], clip[0]), Math.max(box[1], clip[1]), Math.min(box[2], clip[2]), Math.min(box[3], clip[3])];
    const canvas = document.createElement('canvas');
    try {
      const data =
        typeof image === 'string'
          ? await new Promise<PdfImage | null>((resolve) => (image.startsWith('g_') ? page.commonObjs : page.objs).get(image, resolve))
          : image;
      const source = data && toCanvas(data);
      const ctx = canvas.getContext('2d');
      if (!source || !data || !ctx) throw new Error('The picture has no pixels.');
      // As many pixels as the picture has, up to 220 for every inch on paper.
      const density = Math.min(3, Math.max(data.width / Math.hypot(matrix[0], matrix[1]), data.height / Math.hypot(matrix[2], matrix[3])));
      canvas.width = Math.max(1, Math.round((x2 - x1) * density));
      canvas.height = Math.max(1, Math.round((y2 - y1) * density));
      const [a, b, c, d, e, f] = matrix.map((n) => n * density);
      ctx.setTransform(a, -b, -c, d, e + c - x1 * density, y2 * density - f - d);
      ctx.drawImage(source, 0, 0, 1, 1);
      const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
      let isSolid = true;
      for (let at = 3; at < pixels.length && isSolid; at += 4) isSolid = pixels[at] > 250;
      const encode = (type: string) => new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, 0.9));
      let blob = await encode('image/png');
      let type: PagePicture['type'] = 'png';
      if (blob && isSolid && blob.size > 200_000) [blob, type] = [await encode('image/jpeg'), 'jpg'];
      if (!blob) throw new Error('The picture could not be saved.');
      pictures.push({ x: x1, y: y1, width: x2 - x1, height: y2 - y1, bytes: new Uint8Array(await blob.arrayBuffer()), type });
    } catch (error) {
      console.warn('Could not read a picture in this PDF:', error);
      missing += 1;
    } finally {
      canvas.width = canvas.height = 0;
    }
  }
  return { pictures, missing };
}
