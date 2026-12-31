import type JSZip from 'jszip';
import {
  PDFDict,
  PDFDocument,
  type PDFImage,
  PDFName,
  PDFOperator,
  PDFOperatorNames,
  type PDFPage,
  type PDFRef,
  PDFString,
  TextRenderingMode,
  beginText,
  clip,
  clipEvenOdd,
  closePath,
  concatTransformationMatrix,
  drawObject,
  endPath,
  endText,
  fill,
  lineTo,
  moveTo,
  popGraphicsState,
  pushGraphicsState,
  rectangle,
  setCharacterSpacing,
  setDashPattern,
  setFillingRgbColor,
  setFontAndSize,
  setLineWidth,
  setStrokingRgbColor,
  setTextMatrix,
  setGraphicsState,
  setTextRenderingMode,
  showText,
  stroke,
} from 'pdf-lib';
import {
  type Block,
  type Border,
  type Borders,
  type Cell,
  type Drawing,
  type FontRef,
  type Gradient,
  type Inline,
  type ParagraphBlock,
  type RunStyle,
  type Section,
  type TableBlock,
  type TextBox,
  type WordDocument,
  formatNumber,
} from './docxRead';
import { AppError } from './errorText';
import type { Point } from './officeShapes';
import { type LookalikeFamily, type TextFont, embedTextFont } from './pdfFonts';
import { type Phrase, t } from './i18n';

// Lays a Word document out into PDF pages the way Word does: same page size, margins, fonts, line
// breaks, lists, tables and page breaks. Positions count down from the top of the page, in points.

type Rgb = [number, number, number];
const toRgb = (hex: string): Rgb =>
  [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255) as Rgb;

// ---------------------------------------------------------------- Fonts

/** The free fonts that take up exactly as much room as the font the document asks for. */
const SAME_WIDTHS: [RegExp, LookalikeFamily][] = [
  [/^(arial|helvetica|arimo|liberation sans)$/, 'arial'],
  [/^(times new roman|times|tinos|liberation serif)$/, 'times'],
  [/^(calibri|calibri light|carlito)$/, 'calibri'],
  [/^(georgia|gelasio)$/, 'georgia'],
  [/^(courier new|courier|cousine|liberation mono)$/, 'courier'],
];
const SERIF =
  /serif|^\.vntime|roman|garamond|cambria|palatino|bookman|baskerville|century|antiqua|didot|merriweather|playfair|lora|slab|caladea|constantia|spectral|crimson|vollkorn|cormorant/;
const MONO = /mono|consol|courier|code|typewriter/;

function chooseLookalike(font: string, kind: string): { family: LookalikeFamily; exact: boolean } {
  const name = font.toLowerCase();
  const same = SAME_WIDTHS.find(([pattern]) => pattern.test(name));
  if (same) return { family: same[1], exact: true };
  if (kind === 'modern' || MONO.test(name)) return { family: 'courier', exact: false };
  if (kind === 'roman' || (SERIF.test(name) && !/sans/.test(name))) return { family: 'times', exact: false };
  return { family: 'arial', exact: false };
}

// Letters that join, stack or run right to left. Drawing them one by one would garble them, so the
// browser draws them as a picture instead.
const COMPLEX = /[\u0590-\u109f\u1780-\u17ff\ufb1d-\ufdff\ufe70-\ufefc]/;
const CJK = /[\u1100-\u11ff\u2e80-\ua4cf\uac00-\ud7ff\uf900-\ufaff\ufe30-\ufe4f\uff00-\uffef]|[\ud840-\ud888][\udc00-\udfff]/;

/** Characters drawn by the browser with the fonts of this device. Sizes are in ems. */
interface Glyph {
  dataUrl: string;
  width: number;
  pad: number;
  ascent: number;
  height: number;
  image?: PDFImage;
}

function drawGlyph(text: string, style: RunStyle): Glyph | null {
  if (typeof document === 'undefined') return null;
  const canvas = document.createElement('canvas');
  const context = canvas.getContext('2d');
  if (!context) return null;
  const em = 72;
  const font = `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${em}px "${style.font.replace(/["\\]/g, '')}", sans-serif`;
  context.font = font;
  const width = context.measureText(text).width;
  if (width === 0) return null;
  const [pad, ascent, height] = [0.15, 1.1, 1.5];
  canvas.width = Math.ceil(width + pad * 2 * em);
  canvas.height = Math.ceil(height * em);
  context.font = font;
  context.fillStyle = `#${style.color ?? '000000'}`;
  context.fillText(text, pad * em, ascent * em);
  return { dataUrl: canvas.toDataURL('image/png'), width: width / em, pad, ascent, height };
}

// ---------------------------------------------------------------- Drawing on a page

const tracePath = (corners: readonly (readonly [number, number])[]) =>
  corners.map(([x, y], i) => (i === 0 ? moveTo(x, y) : lineTo(x, y)));

type Layer = 'behind' | 'fills' | 'main' | 'front';

type Matrix = [number, number, number, number, number, number];
/** The matrix that first does `a`, then `b`. */
const combine = (a: Matrix, b: Matrix): Matrix => [
  a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
  a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5],
];

/** Values that are only known once all pages are laid out. */
type PageValues = { number: string; total: string; sectionTotal: string };

/** One page being drawn. Draw calls are kept in layers, so shading never covers text or lines. */
class Pen {
  private layers: Record<Layer, PDFOperator[]> = { behind: [], fills: [], main: [], front: [] };
  private names = new Map<PDFRef, PDFName>();
  private only?: Layer;
  /** How drawing is moved, turned and resized right now. */
  private matrix: Matrix = [1, 0, 0, 1, 0, 0];

  constructor(
    readonly page: PDFPage,
    readonly section: Section,
    /** The page number and the like, for text boxes in headers and footers. */
    readonly values: PageValues
  ) {}

  /** Draws everything in `draw` into one layer, in order. */
  within(layer: Layer | undefined, draw: () => void) {
    const outer = this.only;
    this.only = layer ?? outer;
    draw();
    this.only = outer;
  }

  private add(layer: Layer, ...operators: PDFOperator[]) {
    // One at a time: a drawing can have more corners than a call can have arguments.
    for (const operator of operators) this.layers[this.only ?? layer].push(operator);
  }

  private name(tag: string, ref: PDFRef, font = false): PDFName {
    let name = this.names.get(ref);
    if (!name) {
      name = font ? this.page.node.newFontDictionary(tag, ref) : this.page.node.newXObject(tag, ref);
      this.names.set(ref, name);
    }
    return name;
  }

  text(text: string, font: TextFont, style: RunStyle, size: number, x: number, baseline: number) {
    const rgb = toRgb(style.color ?? '000000');
    this.add(
      'main',
      beginText(),
      setFillingRgbColor(...rgb),
      setFontAndSize(this.name('F', font.pdf.ref, true), size),
      setTextMatrix(1, 0, font.fakeItalic ? 0.21 : 0, 1, x, this.section.height - baseline),
      ...(style.spacing ? [setCharacterSpacing(style.spacing)] : []),
      ...(font.fakeBold
        ? [setTextRenderingMode(TextRenderingMode.FillAndOutline), setStrokingRgbColor(...rgb), setLineWidth(size * 0.03)]
        : []),
      showText(font.pdf.encodeText(text)),
      ...(font.fakeBold ? [setTextRenderingMode(TextRenderingMode.Fill)] : []),
      ...(style.spacing ? [setCharacterSpacing(0)] : []),
      endText()
    );
  }

  rect(x: number, y: number, width: number, height: number, color: string, layer: Layer = 'fills') {
    this.add(
      layer,
      setFillingRgbColor(...toRgb(color)),
      rectangle(x, this.section.height - y - height, width, height),
      fill()
    );
  }

  line(x1: number, y1: number, x2: number, y2: number, border: Border) {
    const { width, style } = border;
    const dash = /dash/i.test(style) ? [width * 4, width * 3] : /^dot/i.test(style) ? [width, width * 1.5] : [];
    const draw = (shift: number, thickness: number) => {
      const [dx, dy] = y1 === y2 ? [0, shift] : [shift, 0];
      this.add(
        'main',
        setLineWidth(thickness),
        moveTo(x1 + dx, this.section.height - y1 - dy),
        lineTo(x2 + dx, this.section.height - y2 - dy),
        stroke()
      );
    };
    this.add('main', setStrokingRgbColor(...toRgb(border.color)), setDashPattern(dash, 0));
    if (style === 'double') [-width, width].forEach((shift) => draw(shift, width));
    else draw(0, width);
    if (dash.length > 0) this.add('main', setDashPattern([], 0));
  }

  /** Draws the outline of a shape, and an arrowhead where a line has one. */
  shape(x: number, y: number, { fill: color, gradient, line: border, outline }: TextBox) {
    const { paths, closed, arrows, hasHoles } = outline!;
    const at = paths.map((path) => path.map(([px, py]) => [x + px, this.section.height - y - py] as const));
    if (gradient) this.shade(at.flat(), gradient, [...at.flatMap(tracePath), hasHoles ? clipEvenOdd() : clip(), endPath()]);
    else if (color) this.add('main', setFillingRgbColor(...toRgb(color)), ...at.flatMap(tracePath), hasHoles ? PDFOperator.of(PDFOperatorNames.FillEvenOdd) : fill());
    if (!border) return;
    const { width, style } = border;
    const dash = /dash/i.test(style) ? [width * 4, width * 3] : /dot/i.test(style) ? [width, width * 1.5] : [];
    this.add(
      'main', setStrokingRgbColor(...toRgb(border.color)), setLineWidth(width), setDashPattern(dash, 0),
      ...at.flatMap((path) => [...tracePath(path), ...(closed ? [closePath()] : [])]), stroke(), setDashPattern([], 0)
    );
    if (closed) return;
    const size = Math.max(5, width * 3);
    const path = at[0];
    for (const [tip, from, wanted] of [[path[0], path[1], arrows[0]], [path[path.length - 1], path[path.length - 2], arrows[1]]] as const) {
      const length = Math.hypot(tip[0] - from[0], tip[1] - from[1]);
      if (!wanted || !length) continue;
      const [dx, dy] = [((tip[0] - from[0]) / length) * size, ((tip[1] - from[1]) / length) * size];
      this.add(
        'main', setFillingRgbColor(...toRgb(border.color)),
        ...tracePath([tip, [tip[0] - dx - dy / 2, tip[1] - dy + dx / 2], [tip[0] - dx + dy / 2, tip[1] - dy - dx / 2]]), fill()
      );
    }
  }

  /** Fills an outline with colours that run into each other. */
  private shade(corners: (readonly [number, number])[], { stops, angle, center = [0.5, 0.5] }: Gradient, outline: PDFOperator[]) {
    let [left, right, bottom, top] = [corners[0][0], corners[0][0], corners[0][1], corners[0][1]];
    for (const [x, y] of corners) [left, right, bottom, top] = [Math.min(left, x), Math.max(right, x), Math.min(bottom, y), Math.max(top, y)];
    const [cx, cy, w, h] = [(left + right) / 2, (bottom + top) / 2, right - left, top - bottom];
    const [cos, sin] = [Math.cos(((angle ?? 0) * Math.PI) / 180), Math.sin(((angle ?? 0) * Math.PI) / 180)];
    const [mx, my] = [left + w * center[0], top - h * center[1]];
    const reach = (Math.abs(w * cos) + Math.abs(h * sin)) / 2;
    const { context } = this.page.doc;
    const makeShading = (colors: number[][]) =>
      context.obj({
        ShadingType: angle === undefined ? 3 : 2,
        ColorSpace: colors[0].length === 1 ? 'DeviceGray' : 'DeviceRGB',
        Coords:
          angle === undefined
            ? [mx, my, 0, mx, my, Math.hypot(Math.max(mx - left, right - mx), Math.max(my - bottom, top - my))]
            : [cx - cos * reach, cy + sin * reach, cx + cos * reach, cy - sin * reach],
        Extend: [true, true],
        Function: {
          FunctionType: 3, Domain: [0, 1], Bounds: stops.slice(1, -1).map(({ at }) => at),
          Encode: stops.slice(1).flatMap(() => [0, 1]),
          Functions: colors.slice(1).map((color, i) => ({ FunctionType: 2, Domain: [0, 1], N: 1, C0: colors[i], C1: color })),
        },
      });
    const { Resources } = this.page.node.normalizedEntries();
    const name = PDFName.of(`Sh${this.shades++}`);
    const list = Resources.lookupMaybe(PDFName.of('Shading'), PDFDict) ?? context.obj({});
    list.set(name, makeShading(stops.map(({ color }) => toRgb(color))));
    Resources.set(PDFName.of('Shading'), list);
    const fade: PDFOperator[] = [];
    if (stops.some(({ opacity }) => opacity !== undefined)) {
      // The same run of colours in grey says how much shows at each place.
      const mask = context.formXObject([PDFOperator.of(PDFOperatorNames.ShadingFill, [PDFName.of('Sh')])], {
        BBox: context.obj([left - 1, bottom - 1, right + 1, top + 1]),
        Group: context.obj({ S: 'Transparency', CS: 'DeviceGray' }),
        Resources: context.obj({ Shading: { Sh: makeShading(stops.map(({ opacity = 1 }) => [opacity])) } }),
      });
      const state = context.register(context.obj({ Type: 'ExtGState', SMask: { S: 'Luminosity', G: context.register(mask) } }));
      fade.push(setGraphicsState(this.page.node.newExtGState('GS', state)));
    }
    this.add(
      'main', pushGraphicsState(), ...fade, ...outline,
      PDFOperator.of(PDFOperatorNames.ShadingFill, [name]), popGraphicsState()
    );
  }
  private shades = 1;

  image(
    image: PDFImage, x: number, y: number, width: number, height: number,
    crop: [number, number, number, number] = [0, 0, 0, 0], rotation = 0
  ) {
    const [left, top, right, bottom] = crop;
    const shownX = Math.max(0.01, 1 - left - right);
    const shownY = Math.max(0.01, 1 - top - bottom);
    const angle = (-rotation * Math.PI) / 180;
    const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
    this.add(
      'main',
      pushGraphicsState(),
      // Around the middle of the picture, so that turning keeps it in place.
      concatTransformationMatrix(cos, sin, -sin, cos, x + width / 2, this.section.height - y - height / 2),
      ...(crop.some((side) => side !== 0)
        ? [rectangle(-width / 2, -height / 2, width, height), clip(), endPath()]
        : []),
      concatTransformationMatrix(
        width / shownX, 0, 0, height / shownY,
        -width / 2 - (left * width) / shownX, -height / 2 - (bottom * height) / shownY
      ),
      drawObject(this.name('Im', image.ref)),
      popGraphicsState()
    );
  }

  /** Draws everything in `draw` after moving, turning or resizing it. */
  private transformed(matrix: Matrix, draw: () => void, ...first: PDFOperator[]) {
    const outer = this.matrix;
    this.within(this.only ?? 'main', () => {
      this.matrix = combine(matrix, outer);
      this.add('main', pushGraphicsState(), concatTransformationMatrix(...matrix), ...first);
      draw();
      this.add('main', popGraphicsState());
      this.matrix = outer;
    });
  }

  /** Draws everything in `draw` turned clockwise around a point, and mirrored if asked. */
  around(x: number, y: number, degrees: number, [flipX, flipY]: [boolean, boolean], draw: () => void) {
    if (degrees % 360 === 0 && !flipX && !flipY) return draw();
    const [cos, sin] = [Math.cos((degrees * Math.PI) / 180), -Math.sin((degrees * Math.PI) / 180)];
    const [cx, cy] = [x, this.section.height - y];
    const [sx, sy] = [flipX ? -1 : 1, flipY ? -1 : 1];
    const [a, b, c, d] = [cos * sx, sin * sx, -sin * sy, cos * sy];
    this.transformed([a, b, c, d, cx - a * cx - c * cy, cy - b * cx - d * cy], draw);
  }

  /** Draws everything in `draw` larger or smaller; the point (x, y) stays where it is. */
  scaled(scale: number, x: number, y: number, draw: () => void) {
    if (scale === 1) return draw();
    this.transformed([scale, 0, 0, scale, x * (1 - scale), (this.section.height - y) * (1 - scale)], draw);
  }

  /** Draws everything in `draw` so that what lies behind it shows through. */
  faded(opacity: number, draw: () => void) {
    if (opacity >= 1) return draw();
    const state = this.page.doc.context.register(this.page.doc.context.obj({ Type: 'ExtGState', ca: opacity, CA: opacity }));
    this.transformed([1, 0, 0, 1, 0, 0], draw, setGraphicsState(this.page.node.newExtGState('GS', state)));
  }

  /** Draws only the part of `draw` that lies inside an outline. */
  clipped(x: number, y: number, paths: Point[][], draw: () => void) {
    const outline = paths.flatMap((path) => tracePath(path.map(([px, py]) => [x + px, this.section.height - y - py] as const)));
    this.transformed([1, 0, 0, 1, 0, 0], draw, ...outline, clip(), endPath());
  }

  /** Draws text turned sideways; (x, y) and `length` say where its lines start on the page and how long they are. */
  turned(up: boolean, x: number, y: number, length: number, draw: () => void) {
    const { height } = this.section;
    this.within(this.only ?? 'main', () => {
      this.add(
        'main',
        pushGraphicsState(),
        up
          ? concatTransformationMatrix(0, 1, -1, 0, x + height, height - y - length)
          : concatTransformationMatrix(0, -1, 1, 0, x - height, height - y)
      );
      draw();
      this.add('main', popGraphicsState());
    });
  }

  link(x: number, y: number, width: number, height: number, target: PDFRef | string) {
    const { context } = this.page.doc;
    const top = this.section.height - y;
    const [a, b, c, d, e, f] = this.matrix;
    const corners = [[x, top], [x + width, top], [x, top - height], [x + width, top - height]];
    const [xs, ys] = [corners.map(([px, py]) => a * px + c * py + e), corners.map(([px, py]) => b * px + d * py + f)];
    this.page.node.addAnnot(
      context.register(
        context.obj({
          Type: 'Annot', Subtype: 'Link', Border: [0, 0, 0],
          Rect: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)],
          A: { Type: 'Action', S: 'URI', URI: PDFString.of(String(target).replace(/[^\x21-\x7e]+/g, encodeURIComponent).replace(/[()\\]/g, '\\$&')) },
        })
      )
    );
  }

  finish() {
    const { behind, fills, main, front } = this.layers;
    for (const layer of [behind, fills, main, front]) for (const operator of layer) this.page.pushOperators(operator);
  }
}

// ---------------------------------------------------------------- Layout

/** The smallest thing that is placed in a line: a word, a space, a tab, a picture. */
interface Piece {
  width: number;
  ascent: number;
  descent: number;
  gap: number;
  style?: RunStyle;
  size: number;
  text?: string;
  font?: TextFont;
  glyph?: Glyph;
  space?: boolean;
  /** The line may end after this piece. */
  breakAfter?: boolean;
  tab?: { stop?: 'center' | 'right' | 'left' };
  to?: 'line' | 'page' | 'column';
  note?: string;
  bookmark?: string;
  drawing?: Drawing;
  rule?: { height: number; color: string };
}

/** A piece of content that is placed on a page as a whole: a text line or a table row. */
interface Chunk {
  height: number;
  /** Bottom part of the height that is only line spacing and may hang over the end of the page. */
  overhang?: number;
  /** Space above, left out at the top of a page that filled up. */
  before: number;
  after: number;
  /** Stay on the same page as the next chunk. */
  keep: boolean;
  pageBefore?: boolean;
  /** The next chunk starts on a new page or column. */
  to?: 'page' | 'column';
  notes: string[];
  /** Height of the part that must fit before the chunk may start at the end of a page. */
  minimum?: number;
  split?: (available: number, force: boolean) => [Chunk, Chunk] | null;
  /** Table heading rows to repeat when this chunk starts a new page. */
  heading?: Chunk[];
  draw: (pen: Pen, x: number, y: number) => void;
}

/** A picture that text flows around, in the coordinates of the column. */
interface Obstacle {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

const NO_BORDER = null;
const heightOf = (chunks: Chunk[]) => chunks.reduce((sum, c) => sum + c.before + c.height + c.after, 0);

export interface WordPdfResult {
  blob: Blob;
  pageCount: number;
  note?: string;
}

export async function renderWordToPdf(
  zip: JSZip,
  doc: WordDocument,
  title: string,
  embedPicture: (pdfDoc: PDFDocument, bytes: Uint8Array, path: string) => Promise<PDFImage | null>,
  onProgress?: (pct: number, msg: string) => void
): Promise<WordPdfResult> {
  const pdfDoc = await PDFDocument.create();
  if (title) pdfDoc.setTitle(title);

  onProgress?.(45, t('Loading fonts and pictures...'));
  const fonts = await loadFonts(pdfDoc, zip, doc);
  const images = new Map<string, PDFImage>();
  let missingPictures = 0;
  for (const path of doc.pictures) {
    const bytes = await zip.file(path)?.async('uint8array');
    const image = bytes ? await embedPicture(pdfDoc, bytes, path) : null;
    if (image) images.set(path, image);
    else missingPictures += 1;
  }

  onProgress?.(60, t('Laying out pages...'));
  const glyphs = new Map<string, Glyph | null>();
  let missingLetters = false;
  const bookmarks = new Map<string, { page: PDFPage; top: number }>();
  const localLinks: { page: PDFPage; rect: number[]; name: string }[] = [];

  /** Cuts text into words and spaces, each with the font that can draw it. */
  const shape = (text: string, style: RunStyle): Piece[] => {
    const pieces: Piece[] = [];
    if (style.smallCaps && !style.caps) {
      for (const part of text.match(/\p{Ll}+|\P{Ll}+/gu) ?? []) {
        const small = /\p{Ll}/u.test(part);
        pieces.push(
          ...shape(small ? part.toLocaleUpperCase() : part, {
            ...style, smallCaps: false, size: small ? style.size * 0.8 : style.size,
          })
        );
      }
      return pieces;
    }
    const size = style.vertical ? style.size * 0.65 : style.size;
    const { main, spare } = fonts(style);
    const metrics = { ascent: main.ascent * size, descent: main.descent * size, gap: main.lineGap * size };
    const add = (part: string, font: TextFont | undefined, glyph?: Glyph) => {
      const last = pieces[pieces.length - 1];
      const space = part === ' ';
      const ends = space || /[-\u2013\u2014\u200b]$/.test(part) || CJK.test(part);
      if (font && last?.font === font && !last.breakAfter && !space) {
        last.text += part;
        last.breakAfter = ends;
      } else if (space && last?.space && last.font === font) {
        last.text += part;
      } else {
        pieces.push({ width: 0, ...metrics, style, size, text: part, font, glyph, space, breakAfter: ends });
      }
    };
    for (const cluster of splitClusters(style.caps ? text.toLocaleUpperCase() : text)) {
      const plain = cluster.replace(/[\u00ad\u200c-\u200f\u2060\ufeff]/g, '');
      if (!plain) continue;
      if (plain === '\u200b') {
        if (pieces.length > 0) pieces[pieces.length - 1].breakAfter = true;
        continue;
      }
      const drawable = plain === '\u2011' ? (main.has(plain) ? plain : '-') : plain;
      const font = COMPLEX.test(drawable) ? undefined : [main, spare].find((f) => f?.has(drawable));
      if (font) {
        // A hyphen standing in for one that must not end the line.
        add(drawable, font);
        if (plain === '\u2011') pieces[pieces.length - 1].breakAfter = false;
        continue;
      }
      const key = [drawable, style.font, style.bold, style.italic, style.color].join('|');
      if (!glyphs.has(key)) glyphs.set(key, drawGlyph(drawable, style));
      const glyph = glyphs.get(key);
      if (glyph) {
        add(drawable, undefined, glyph);
      } else {
        missingLetters = true;
        add('?', main);
      }
    }
    for (const piece of pieces) {
      const letters = [...piece.text!].length;
      piece.width = (piece.font ? piece.font.width(piece.text!) : piece.glyph!.width) * size + letters * style.spacing;
    }
    return pieces;
  };

  const toPieces = (inlines: Inline[], page?: PageValues): Piece[] =>
    inlines.flatMap((inline): Piece[] => {
      const flat = { width: 0, ascent: 0, descent: 0, gap: 0, size: 0 };
      switch (inline.kind) {
        case 'text': return shape(inline.text, inline.style);
        case 'field':
          return shape(
            { NUMPAGES: page?.total, SECTIONPAGES: page?.sectionTotal }[inline.name] ?? page?.number ?? '1',
            inline.style
          );
        case 'note': return shape(inline.text, inline.style).map((piece) => ({ ...piece, note: inline.id }));
        case 'tab': return [{ ...lineOf(inline.style), tab: { stop: inline.stop }, breakAfter: true }];
        case 'break': return [{ ...lineOf(inline.style), to: inline.to }];
        case 'bookmark': return [{ ...flat, bookmark: inline.name }];
        case 'rule': return [{ ...flat, rule: inline, ascent: inline.height + 4, descent: 4 }];
        case 'drawing':
          // Readies the letters inside, as all pictures of letters are stored before drawing starts.
          inline.parts.forEach((part) => part.box && measureBlocks(part.box.blocks));
          return inline.anchor
            ? [{ ...flat, drawing: inline }]
            : [{ ...flat, drawing: inline, width: inline.width, ascent: inline.height, breakAfter: true }];
      }
    });

  const lineOf = (style: RunStyle): Piece => {
    const { main } = fonts(style);
    const { size } = style;
    return { width: 0, ascent: main.ascent * size, descent: main.descent * size, gap: main.lineGap * size, size, style };
  };

  interface PlacedPiece {
    piece: Piece;
    x: number;
    width: number;
    /** The right or centre tab stop that placed the text after this tab. */
    stop?: number;
  }

  /** Works out where every piece of a line starts, following the tab stops. */
  const place = (line: Piece[], start: number, block: ParagraphBlock, width: number): PlacedPiece[] => {
    const { style } = block;
    let x = start;
    return line.map((piece, i) => {
      let pieceWidth = piece.width;
      let reach: number | undefined;
      if (piece.tab) {
        const { stop } = piece.tab;
        const custom = stop && { align: stop, position: stop === 'center' ? width / 2 : stop === 'right' ? width : 0 };
        const candidates = [
          ...style.tabs,
          // A hanging indent works as a tab stop: it lines the text up behind the number.
          ...(style.first < 0 ? [{ position: style.left, align: 'left' }] : []),
        ].filter((tab) => tab.position > x + 0.05);
        const next =
          custom ??
          candidates.sort((a, b) => a.position - b.position)[0] ?? {
            position: (Math.floor(x / doc.tabWidth + 0.001) + 1) * doc.tabWidth,
            align: 'left',
          };
        let following = 0;
        if (next.align !== 'left') {
          reach = next.position;
          const until = line.findIndex((p, at) => at > i && p.tab);
          const rest = line.slice(i + 1, until < 0 ? undefined : until);
          while (rest[rest.length - 1]?.space) rest.pop();
          const total = rest.reduce((sum, p) => sum + p.width, 0);
          following = next.align === 'center' ? total / 2 : total;
          if (next.align === 'decimal') {
            const point = rest.findIndex((p) => /[.,]/.test(p.text ?? ''));
            const [digits, at] = [rest[point]?.text ?? '', rest[point]?.text?.search(/[.,]/) ?? 0];
            if (point >= 0) {
              following =
                rest.slice(0, point).reduce((sum, p) => sum + p.width, 0) +
                (rest[point].font?.width(digits.slice(0, at)) ?? 0) * rest[point].size;
            }
          }
        }
        pieceWidth = Math.max(0, next.position - x - following);
        piece = { ...piece, text: 'leader' in next ? (next.leader as string | undefined) : undefined };
      }
      const placed = { piece, x, width: pieceWidth, stop: reach };
      x += pieceWidth;
      return placed;
    });
  };

  interface Context {
    /** Width of the column or cell. */
    width: number;
    section: Section;
    page?: PageValues;
    obstacles: Obstacle[];
    /** Distance from the start of this flow of text. */
    y: number;
  }

  const drawBox = (pen: Pen, box: TextBox, x: number, y: number, w: number, frameHeight: number, section: Section) => {
    const [left, top, right, bottom] = box.inset;
    const chunks = layoutBlocks(box.blocks, { width: Math.max(10, w - left - right), section, page: pen.values, obstacles: [], y: 0 });
    const content = heightOf(chunks) + top + bottom;
    const h = box.fitsText ? content : frameHeight;
    if (box.outline) pen.shape(x, y, box);
    else if (box.fill) pen.rect(x, y, w, h, box.fill);
    if (box.line && !box.outline) {
      for (const [x1, y1, x2, y2] of [[x, y, x + w, y], [x, y + h, x + w, y + h], [x, y, x, y + h], [x + w, y, x + w, y + h]]) {
        pen.line(x1, y1, x2, y2, box.line);
      }
    }
    let at = y + top + Math.max(0, h - content) * box.align;
    for (const chunk of chunks) {
      chunk.draw(pen, x + left, at + chunk.before);
      at += chunk.before + chunk.height + chunk.after;
    }
  };

  /** Draws a shape on a slide with its text. */
  const drawSlideBox = (pen: Pen, box: TextBox, x: number, y: number, w: number, h: number, isTurned: boolean, section: Section) => {
    if (box.outline) pen.shape(x, y, box);
    if (box.blocks.length === 0) return;
    const { turn, noWrap, shrink } = box.slide!;
    const [cx, cy] = [x + w / 2, y + h / 2];
    const isSideways = Math.abs(Math.sin((turn * Math.PI) / 180)) > 0.7;
    const [width, height] = isSideways ? [h, w] : [w, h];
    const [left, top, right, bottom] = box.inset;
    const [x0, y0] = [cx - width / 2, cy - height / 2];
    const inner = Math.max(10, width - left - right);
    const most = noWrap ? Math.max(inner, Math.min(measureBlocks(box.blocks)[1] + 1, section.width - 8)) : inner;
    const lay = (scale: number) => layoutBlocks(box.blocks, { width: most / scale, section, obstacles: [], y: 0 });
    const room = height - top - bottom;
    // Text may spill out of its box, as in PowerPoint, but must never run off the slide.
    const toEdge =
      isTurned || turn % 360 !== 0
        ? Number.POSITIVE_INFINITY
        : box.align === 0 ? section.height - y0 - top
          : box.align === 1 ? y0 + height - bottom
            : 2 * Math.min(cy, section.height - cy);
    // The stand-in fonts are not exactly as tall as the real ones, so a little too much is no reason to shrink.
    const limit = shrink ? room * 1.04 : Math.max(room, toEdge);
    let scale = 1;
    let chunks = lay(scale);
    while (heightOf(chunks) * scale > limit && scale > 0.1) {
      scale *= 0.95;
      chunks = lay(scale);
    }
    const first = box.blocks.find((block) => block.kind === 'paragraph');
    const side = { center: 0.5, right: 1 }[first?.kind === 'paragraph' ? first.style.align : ''] ?? 0;
    const wantedX = x0 + left - (most - inner) * side;
    const startX = most > inner && toEdge !== Number.POSITIVE_INFINITY ? Math.min(Math.max(wantedX, 4), section.width - most - 4) : wantedX;
    const startY = y0 + top + (room - heightOf(chunks) * scale) * box.align;
    pen.around(cx, cy, turn, [false, false], () =>
      pen.scaled(scale, startX, startY, () => {
        let at = startY;
        for (const chunk of chunks) {
          chunk.draw(pen, startX, at + chunk.before);
          at += chunk.before + chunk.height + chunk.after;
        }
      })
    );
  };

  const drawDrawing = (pen: Pen, drawing: Drawing, x: number, y: number, section: Section, layer?: Layer) =>
    pen.within(layer, () => pen.scaled(drawing.scale ?? 1, x, y, () => {
      for (const part of drawing.parts) {
        const [px, py] = [x + part.x, y + part.y];
        const { picture, box, width, height, turn = 0, opacity = 1 } = part;
        const image = picture && images.get(picture.path);
        const [cx, cy] = [px + width / 2, py + height / 2];
        const drawImage = () =>
          pen.around(cx, cy, 0, picture!.flip ?? [false, false], () =>
            pen.image(image!, px, py, width, height, picture!.crop, picture!.rotation)
          );
        pen.faded(opacity, () =>
          pen.around(cx, cy, turn, [false, false], () => {
            if (image && picture!.clip) pen.clipped(px, py, picture!.clip, drawImage);
            else if (image) drawImage();
            if (box?.slide) drawSlideBox(pen, box, px, py, width, height, turn % 360 !== 0, section);
            else if (box) drawBox(pen, box, px, py, width, height, section);
          })
        );
      }
    }));

  /** Where an anchored drawing goes, given the corner of its paragraph's column. */
  const anchorPosition = (drawing: Drawing, column: number, columnWidth: number, top: number, section: Section) => {
    const { margins } = section;
    const anchor = drawing.anchor!;
    const inPage = section.width - margins.left - margins.right;
    const [x0, w] = {
      page: [0, section.width], margin: [margins.left, inPage], leftMargin: [0, margins.left],
      rightMargin: [section.width - margins.right, margins.right],
    }[anchor.xFrom] ?? [column, columnWidth];
    const bodyTop = Math.abs(margins.top);
    const [y0, h] = {
      page: [0, section.height], margin: [bodyTop, section.height - bodyTop - Math.abs(margins.bottom)],
      topMargin: [0, bodyTop], bottomMargin: [section.height - Math.abs(margins.bottom), Math.abs(margins.bottom)],
    }[anchor.yFrom] ?? [top, 0];
    const align = (value: string | undefined, start: number, room: number, size: number, offset: number) =>
      value === 'center' ? start + (room - size) / 2
        : value === 'right' || value === 'bottom' || value === 'outside' ? start + room - size
          : value ? start : start + offset;
    return {
      x: align(anchor.xAlign, x0, w, drawing.width, anchor.x),
      // Word keeps a drawing on the page of its paragraph.
      y: Math.min(align(anchor.yAlign, y0, h, drawing.height, anchor.y), Math.max(0, section.height - drawing.height)),
    };
  };

  const layoutParagraph = (block: ParagraphBlock, context: Context): Chunk[] => {
    const { style, label } = block;
    const { width, section } = context;
    let pieces = toPieces(block.inlines, context.page);
    let labelShift = 0;
    if (label) {
      const shown = shape(label.text, label.style).map((piece) => ({ ...piece, breakAfter: false, space: false }));
      const labelWidth = shown.reduce((sum, piece) => sum + piece.width, 0);
      labelShift = label.align === 'right' ? -labelWidth : label.align === 'center' ? -labelWidth / 2 : 0;
      const suffix: Piece[] =
        label.suffix === 'tab'
          ? [{ ...lineOf(label.style), tab: {} }]
          : label.suffix === 'space' ? shape('\u00a0', label.style) : [];
      pieces = [...shown, ...suffix, ...pieces];
    }

    interface Line {
      pieces: PlacedPiece[];
      left: number;
      limit: number;
      drop: number;
      to?: 'page' | 'column';
      last: boolean;
    }
    const lines: Line[] = [];
    const empty = lineOf(block.mark);
    const measureLine = (line: Piece[]) => {
      const solid = line.filter((piece) => piece.ascent > 0);
      const sized = solid.length > 0 ? solid : [empty];
      const tallest = (list: Piece[]) => {
        const [ascent, descent, gap] = (['ascent', 'descent', 'gap'] as const).map((key) =>
          Math.max(...list.map((piece) => piece[key]))
        );
        return { ascent, descent, natural: ascent + descent + gap };
      };
      const all = tallest(sized);
      // Line spacing enlarges the text, not the pictures in it.
      const text = sized.filter((piece) => !piece.drawing);
      const extra = tallest(text.length > 0 ? text : [empty]).natural * (style.line - 1);
      const height =
        style.lineRule === 'exact' ? style.line
          : style.lineRule === 'atLeast' ? Math.max(style.line, all.natural) : all.natural + extra;
      return { ...all, height };
    };
    const roughHeight = Math.max(1, measureLine([]).height);
    let flowY = context.y + style.before;

    // Pictures anchored here push the text aside from this paragraph on.
    for (const { drawing } of pieces) {
      if (!drawing?.anchor || drawing.anchor.wrap === 'none') continue;
      const { wrap, gap } = drawing.anchor;
      const base = section.margins.left;
      const at = anchorPosition(drawing, base, width, 0, section);
      const top = context.y + (/^(paragraph|line)?$/.test(drawing.anchor.yFrom) ? Math.max(0, drawing.anchor.y) : 0);
      const [left, right] = [at.x - base - gap[0], at.x - base + drawing.width + gap[2]];
      if (right <= 0 || left >= width) continue;
      context.obstacles.push({
        left: wrap === 'topBottom' ? 0 : left,
        right: wrap === 'topBottom' ? width : right,
        top: top - gap[1],
        bottom: top + drawing.height + gap[3],
      });
    }

    let line: Piece[] = [];
    let room = { left: 0, limit: 0, drop: 0 };
    const openLine = () => {
      const left = style.left + (lines.length === 0 ? style.first + labelShift : 0);
      const limit = width - style.right;
      room = { left, limit, drop: 0 };
      for (let tries = 0; tries < 50; tries++) {
        const y = flowY + room.drop;
        const blocking = context.obstacles.filter((o) => o.top < y + roughHeight && o.bottom > y);
        room.left = left;
        room.limit = limit;
        for (const o of blocking) {
          if (o.left - room.left >= room.limit - o.right) room.limit = Math.min(room.limit, o.left);
          else room.left = Math.max(room.left, o.right + Math.max(0, left - style.left) + (label ? -Math.min(0, style.first) : 0));
        }
        if (blocking.length === 0 || room.limit - room.left >= 36) break;
        room.drop = Math.min(...blocking.map((o) => o.bottom)) - flowY + 0.01;
      }
    };
    const closeLine = (last: boolean, to?: 'page' | 'column') => {
      const placed = place(line, room.left, block, width);
      lines.push({ pieces: placed, ...room, last, to });
      flowY += room.drop + measureLine(line).height;
      line = [];
      openLine();
    };
    const endOf = (candidate: Piece[]) => {
      const placed = place(candidate, room.left, block, width);
      while (placed[placed.length - 1]?.piece.space) placed.pop();
      const last = placed[placed.length - 1];
      // Headers often have a tab stop beyond the margin; Word lets their text reach that far.
      const beyond = Math.max(0, ...placed.map(({ stop }) => (stop ?? 0) - room.limit));
      return last ? last.x + last.width - beyond : room.left;
    };
    const hasTabs = pieces.some((piece) => piece.tab);
    // Newer Word versions squeeze the spaces of a justified line by up to a quarter to fit one more word.
    const canSqueeze = style.align === 'both' && doc.compatibility >= 15 && !hasTabs;
    const squeeze = () =>
      canSqueeze ? line.reduce((sum, piece) => sum + (piece.space ? piece.width : 0), 0) * MAX_SQUEEZE : 0;

    openLine();
    let used = 0;
    for (let i = 0; i < pieces.length; ) {
      if (line.length === 0) used = room.left;
      if (pieces[i].to) {
        const { to } = pieces[i];
        line.push(pieces[i]);
        i += 1;
        const rest = pieces.slice(i).some((piece) => !piece.bookmark && !piece.drawing?.anchor);
        if (to === 'line') closeLine(false);
        else closeLine(!rest, to);
        if (!rest && to !== 'line') {
          lines[lines.length - 1].pieces.push(...pieces.slice(i).map((piece) => ({ piece, x: 0, width: 0 })));
          i = pieces.length;
        }
        continue;
      }
      // A word can span several pieces, for example when part of it is bold.
      let end = i + 1;
      while (end < pieces.length && !pieces[end - 1].breakAfter && !pieces[end].space && !pieces[end].to && !pieces[end].tab) {
        end += 1;
      }
      const word = pieces.slice(i, end);
      const wordWidth = word.reduce((sum, piece) => sum + piece.width, 0);
      const wordEnd = hasTabs ? endOf([...line, ...word]) : used + (word[0].space ? 0 : wordWidth);
      const isEmpty = line.every((piece) => piece.bookmark || piece.drawing?.anchor);
      if (wordEnd <= room.limit + squeeze() + 0.05 || word[0].space) {
        line.push(...word);
        used += wordWidth;
        i = end;
      } else if (!isEmpty && !(label && line.length <= 2 && lines.length === 0 && line.every((p) => !p.space && !p.breakAfter))) {
        closeLine(false);
      } else {
        // The word is longer than a whole line.
        const long = word.findIndex((_, at) => endOf([...line, ...word.slice(0, at + 1)]) > room.limit);
        const piece = word[Math.max(0, long)];
        const letters = splitClusters(piece.text ?? '');
        if (!piece.font || letters.length < 2) {
          if (long > 0) line.push(...word.slice(0, long));
          else line.push(...word.slice(0, 1));
          i += Math.max(1, long);
          if (i < pieces.length) closeLine(false);
          continue;
        }
        let fits = letters.length - 1;
        const cut = (from: number, to?: number): Piece => {
          const text = letters.slice(from, to).join('');
          return { ...piece, text, width: piece.font!.width(text) * piece.size + [...text].length * piece.style!.spacing };
        };
        while (fits > 1 && endOf([...line, ...word.slice(0, long), cut(0, fits)]) > room.limit) fits -= 1;
        line.push(...word.slice(0, long), { ...cut(0, fits), breakAfter: false });
        pieces.splice(i + long, 1, cut(fits));
        i += long;
        closeLine(false);
      }
    }
    if (line.length > 0 || lines.length === 0 || pieces[pieces.length - 1]?.to === 'line') closeLine(true);
    else lines[lines.length - 1].last = true;

    const chunks = lines.map(({ pieces: placed, left, limit, drop, to, last }, index): Chunk => {
      const solid = placed.filter(({ piece }) => !piece.bookmark && !piece.drawing?.anchor);
      const { ascent, descent, natural, height } = measureLine(solid.map(({ piece }) => piece));
      const baseline = style.lineRule === 'auto' ? ascent : height - (natural - ascent);

      let lastSolid = solid.length;
      while (lastSolid > 0 && (solid[lastSolid - 1].piece.space || solid[lastSolid - 1].piece.to)) lastSolid -= 1;
      const end = lastSolid > 0 ? solid[lastSolid - 1].x + solid[lastSolid - 1].width : left;
      const slack = limit - end;
      const lastTab = placed.reduce((found, { piece }, at) => (piece.tab ? at : found), -1);
      const visible = new Set(solid.slice(0, lastSolid));
      const isJustified = style.align === 'both' && (slack < 0 || (!last && !solid.some(({ piece }) => piece.to)));
      const spaces = isJustified
        ? placed.reduce((sum, p, at) => sum + (at > lastTab && p.piece.space && visible.has(p) ? p.piece.text!.length : 0), 0)
        : 0;
      let shift = style.align === 'center' ? Math.max(0, slack / 2) : style.align === 'right' ? Math.max(0, slack) : 0;
      const final = placed.map((p, at) => {
        const extra = at > lastTab && p.piece.space && visible.has(p) && spaces > 0 ? (slack * p.piece.text!.length) / spaces : 0;
        const moved = { ...p, x: p.x + shift, width: p.width + extra };
        shift += extra;
        return moved;
      });

      const isFirst = index === 0;
      const isLast = index === lines.length - 1;
      const { borders, background } = style;
      const edge = (name: 'top' | 'bottom') => (borders[name] ? borders[name]!.space + borders[name]!.width : 0);
      const padTop = isFirst ? edge('top') : 0;
      const padBottom = isLast ? edge('bottom') : 0;
      return {
        height: drop + padTop + height + padBottom,
        overhang: style.lineRule === 'auto' && !padBottom ? Math.max(0, height - ascent - descent) : 0,
        before: isFirst ? style.before : 0,
        after: isLast ? style.after : 0,
        keep:
          (isLast ? style.keepNext : style.keepLines) ||
          (style.widowControl && !isLast && (isFirst || index === lines.length - 2)),
        pageBefore: isFirst && style.pageBreakBefore,
        to,
        notes: placed.flatMap(({ piece }) => piece.note ?? []),
        draw: (pen, x, y) => {
          const top = y + drop;
          const [boxLeft, boxRight] = [x + Math.min(style.left, style.left + style.first), x + width - style.right];
          const boxHeight = padTop + height + padBottom;
          if (background) pen.rect(boxLeft, top, boxRight - boxLeft, boxHeight, background);
          const { left: l, right: r, top: t, bottom: b } = borders;
          if (l) pen.line(boxLeft - l.space, top, boxLeft - l.space, top + boxHeight, l);
          if (r) pen.line(boxRight + r.space, top, boxRight + r.space, top + boxHeight, r);
          const [from, to2] = [boxLeft - (l?.space ?? 0), boxRight + (r?.space ?? 0)];
          if (t && isFirst) pen.line(from, top, to2, top, t);
          if (b && isLast) pen.line(from, top + boxHeight, to2, top + boxHeight, b);
          drawLine(pen, final, x, top + padTop + baseline, ascent, { top, column: x, columnWidth: width, limit: x + limit });
        },
      };
    });
    // Text beside a picture stays on the page of the picture.
    let y = context.y;
    for (const chunk of chunks) {
      if (context.obstacles.some((o) => y < o.bottom && y >= o.top)) chunk.keep = true;
      y += chunk.before + chunk.height + chunk.after;
    }
    if (chunks.some((chunk) => chunk.to === 'page')) context.obstacles.length = 0;
    if (style.overlay && chunks.length === 1) Object.assign(chunks[0], { height: 0, before: 0, after: 0 });
    return chunks;

    function drawLine(
      pen: Pen, placed: PlacedPiece[], x0: number, baseline: number, ascent: number,
      place: { top: number; column: number; columnWidth: number; limit: number }
    ) {
      let run: { text: string; x: number; end: number; piece: Piece } | null = null;
      const flush = () => {
        if (!run?.piece.style) return;
        const { style: s, size, font } = run.piece;
        const raised = baseline - s.raise - (s.vertical === 'superscript' ? s.size * 0.33 : s.vertical === 'subscript' ? -s.size * 0.14 : 0);
        pen.text(run.text, font!, s, size, run.x, raised);
        run = null;
      };
      // Decorations run on over the spaces between words that share them.
      const decorate = (same: (s: RunStyle) => string | undefined | false, draw: (from: number, to: number, piece: Piece) => void) => {
        let open: { from: number; to: number; piece: Piece; value: string } | null = null;
        for (const p of placed) {
          const value = (p.piece.style && !p.piece.to && same(p.piece.style)) || '';
          if (open && value === open.value) {
            open.to = p.x + p.width;
            continue;
          }
          if (open) draw(x0 + open.from, x0 + open.to, open.piece);
          open = value ? { from: p.x, to: p.x + p.width, piece: p.piece, value } : null;
        }
        if (open) draw(x0 + open.from, x0 + open.to, open.piece);
      };
      decorate((s) => s.background && `${s.background}|${s.size}`, (from, to, { ascent: up, descent: down, style: s }) =>
        pen.rect(from, baseline - up, to - from, up + down, s!.background!)
      );
      for (const { piece, x, width: w } of placed) {
        const at = x0 + x;
        if (piece.bookmark) bookmarks.set(piece.bookmark, { page: pen.page, top: place.top });
        if (piece.rule) pen.rect(place.column, baseline - 4 - piece.rule.height / 2, place.columnWidth, piece.rule.height, piece.rule.color);
        if (piece.drawing) {
          if (piece.drawing.anchor) {
            const spot = anchorPosition(piece.drawing, place.column, place.columnWidth, place.top, pen.section);
            const { behind, wrap } = piece.drawing.anchor;
            drawDrawing(pen, piece.drawing, spot.x, spot.y, pen.section, behind ? 'behind' : wrap === 'none' ? 'front' : undefined);
          } else {
            drawDrawing(pen, piece.drawing, at, baseline - piece.ascent, pen.section);
          }
        }
        if (piece.tab && piece.text && piece.style && w > 0) {
          const mark = { dot: '.', hyphen: '-', underscore: '_', middleDot: '·', heavy: '_' }[piece.text];
          const { main } = fonts(piece.style);
          const step = mark ? main.width(mark) * piece.size : 0;
          const count = step ? Math.floor((w - step) / step) : 0;
          if (count > 0) pen.text(mark!.repeat(count), main, { ...piece.style, spacing: 0 }, piece.size, at + w - count * step - step / 2, baseline);
        }
        if (piece.glyph?.image) {
          const { glyph, size } = piece;
          pen.image(glyph.image!, at - glyph.pad * size, baseline - (piece.style?.raise ?? 0) - glyph.ascent * size, (glyph.width + 2 * glyph.pad) * size, glyph.height * size);
        }
        if (!piece.font || !piece.text) {
          flush();
          continue;
        }
        if (run && run.piece.font === piece.font && run.piece.style === piece.style && run.piece.size === piece.size && Math.abs(run.end - at) < 0.01) {
          run.text += piece.text;
        } else {
          flush();
          run = { text: piece.text, x: at, end: at, piece };
        }
        // Where the letters themselves end: a stretched space makes the next word a new run.
        run.end = at + piece.width;
      }
      flush();
      const rule = (color: string | undefined, size: number): Border => ({
        width: Math.max(0.4, size * 0.055), color: color ?? '000000', style: 'single', space: 0,
      });
      decorate((s) => s.underline && `${s.color}`, (from, to, { size, style: s }) =>
        pen.line(from, baseline + size * 0.12, to, baseline + size * 0.12, rule(s!.color, size))
      );
      decorate((s) => s.strike && `${s.color}|${s.size}`, (from, to, { size, style: s }) =>
        pen.line(from, baseline - size * 0.27, to, baseline - size * 0.27, rule(s!.color, size))
      );
      decorate((s) => s.link, (from, to, { size, style: s }) => {
        const target = s!.link!;
        if (target.startsWith('#')) {
          const top = pen.section.height - (baseline - ascent);
          localLinks.push({ page: pen.page, rect: [from, top - ascent - size * 0.25, to, top], name: target.slice(1) });
        } else if (/^(https?|mailto|tel|ftp):/i.test(target)) {
          pen.link(from, baseline - size * 0.85, to - from, size * 1.1, target);
        }
      });
    }
  };

  // ---- Tables

  interface PlacedCell {
    x: number;
    width: number;
    items: { y: number; chunk: Chunk }[];
    bottom: number;
    left: number;
    background?: string;
    borders: Borders;
  }

  const makeRow = (cells: PlacedCell[], height: number, extra: Partial<Chunk>, canSplit: boolean): Chunk => {
    // How far a row must get on a page before it may be split there.
    const starts = cells.map(({ items }) => {
      let at = 0;
      while (items[at]?.chunk.keep && at < items.length - 1) at += 1;
      return items[at] ? items[at].y + items[at].chunk.height : 0;
    });
    return {
      height, before: 0, after: 0, keep: false,
      minimum: canSplit ? Math.min(height, Math.max(0, ...starts)) : height,
      ...extra,
      notes: cells.flatMap((cell) => cell.items.flatMap(({ chunk }) => chunk.notes)),
      draw: (pen, x, y) => {
        for (const cell of cells) {
          if (cell.background) pen.rect(x + cell.x, y, cell.width, height, cell.background);
        }
        for (const cell of cells) {
          for (const { y: at, chunk } of cell.items) chunk.draw(pen, x + cell.x + cell.left, y + at);
          const { top, bottom, left, right } = cell.borders;
          const [x1, x2] = [x + cell.x, x + cell.x + cell.width];
          // Horizontal lines reach over the corners, so that no gaps show there.
          const reach = Math.max(left?.width ?? 0, right?.width ?? 0) / 2;
          if (left) pen.line(x1, y, x1, y + height, left);
          if (right) pen.line(x2, y, x2, y + height, right);
          if (top) pen.line(x1 - reach, y, x2 + reach, y, top);
          if (bottom) pen.line(x1 - reach, y + height, x2 + reach, y + height, bottom);
        }
      },
      split: (available, force) => {
        if (!canSplit && !force) return null;
        const first: PlacedCell[] = [];
        const rest: PlacedCell[] = [];
        for (const cell of cells) {
          let count = cell.items.findIndex(({ y, chunk }) => y + chunk.height > available - 0.01);
          if (count < 0) count = cell.items.length;
          else while (count > 0 && cell.items[count - 1].chunk.keep) count -= 1;
          if (count === 0 && cell.items.length > 0) {
            if (!force) return null;
            count = 1;
          }
          const moved = cell.items.slice(count);
          const start = moved[0]?.y ?? 0;
          first.push({ ...cell, items: cell.items.slice(0, count) });
          rest.push({ ...cell, items: moved.map(({ y, chunk }) => ({ y: y - start + 2, chunk })) });
        }
        if (rest.every((cell) => cell.items.length === 0)) return null;
        const end = (part: PlacedCell[]) =>
          Math.max(0, ...part.flatMap((cell) => cell.items.map(({ y, chunk }) => y + chunk.height + cell.bottom)));
        return [
          makeRow(first, Math.min(end(first), Math.max(available, 1)), { ...extra, keep: false }, true),
          makeRow(rest, end(rest), extra, true),
        ];
      },
    };
  };

  /** Widest unbreakable part and full width of some content. */
  const measureBlocks = (blocks: Block[], page?: PageValues): [least: number, most: number] => {
    let [least, most] = [0, 0];
    for (const block of blocks) {
      if (block.kind === 'table') {
        const total = block.columns.reduce((sum, w) => sum + w, 0);
        [least, most] = [Math.max(least, total), Math.max(most, total)];
        block.rows.forEach((row) => row.cells.forEach((cell) => measureBlocks(cell.blocks, page)));
      } else if (block.kind === 'paragraph') {
        const indent = block.style.left + block.style.right;
        // Readies the letters of a bullet too.
        if (block.label) shape(block.label.text, block.label.style);
        let [word, line] = [0, indent + (block.label ? 0 : Math.max(0, block.style.first))];
        for (const piece of toPieces(block.inlines, page)) {
          if (piece.to) line = indent;
          line += piece.tab ? doc.tabWidth : piece.width;
          most = Math.max(most, line);
          word = piece.space ? 0 : word + piece.width;
          least = Math.max(least, word + indent);
          if (piece.breakAfter) word = 0;
        }
      }
    }
    return [least, most];
  };

  const columnWidths = (table: TableBlock, available: number): number[] => {
    const count = Math.max(
      table.columns.length,
      ...table.rows.map((row) => row.skip + row.cells.reduce((sum, cell) => sum + cell.span, 0))
    );
    const widths = Array.from({ length: count }, (_, i) => table.columns[i] ?? 0);
    const eachCell = (visit: (cell: Cell, column: number) => void) => {
      for (const row of table.rows) {
        let column = row.skip;
        for (const cell of row.cells) {
          visit(cell, column);
          column += cell.span;
        }
      }
    };
    if (widths.some((w) => w <= 0)) {
      eachCell((cell, column) => {
        if (cell.span === 1 && cell.width && widths[column] <= 0) widths[column] = cell.width;
      });
    }
    const wanted =
      table.width?.type === 'pct' ? (available * table.width.value) / 5000
        : table.width?.type === 'dxa' && table.width.value > 0 ? table.width.value / 20 : 0;
    if (!table.fixed || widths.some((w) => w <= 0)) {
      const least = new Array<number>(count).fill(8);
      const most = new Array<number>(count).fill(8);
      eachCell((cell, column) => {
        if (cell.span > 1) return;
        const [min, max] = cell.turned ? [sideways(cell), sideways(cell)] : measureBlocks(cell.blocks);
        const padding = cell.margins.left + cell.margins.right + 0.5;
        least[column] = Math.max(least[column], min + padding);
        most[column] = Math.max(most[column], max + padding);
      });
      // Some programs leave the column widths to Word, which then fits them to the text.
      if (widths.some((w, i) => w < least[i] - 1)) {
        const target = wanted || available;
        const sum = (list: number[]) => list.reduce((total, w) => total + w, 0);
        if (sum(most) <= target) {
          const stretch = wanted ? target / sum(most) : 1;
          return most.map((w) => w * stretch);
        }
        const [min, extra] = [sum(least), sum(most) - sum(least)];
        if (min >= target) return least.map((w) => (w * target) / min);
        return least.map((w, i) => w + ((target - min) * (most[i] - w)) / extra);
      }
    }
    const total = widths.reduce((sum, w) => sum + w, 0);
    if (table.width?.type === 'pct' && wanted > 0 && Math.abs(total - wanted) > 1) return widths.map((w) => (w * wanted) / total);
    return widths;
  };

  const turnedChunks = (cell: Cell, length: number, section: Section) =>
    layoutBlocks(cell.blocks, { width: Math.max(1, length), section, obstacles: [], y: 0 });
  /** Room that the lines of a turned cell need side by side. */
  const sideways = (cell: Cell) => heightOf(turnedChunks(cell, 1e4, sections[0].section));

  /** Text turned sideways in a cell; it is laid out once the height of the cell is known. */
  const turnedChunk = (cell: Cell, placed: PlacedCell, height: number): Chunk => ({
    height: 1, before: 0, after: 0, keep: false,
    notes: turnedChunks(cell, 1e4, sections[0].section).flatMap((chunk) => chunk.notes),
    draw: (pen, x, y) => {
      const { top, bottom, left, right } = cell.margins;
      // shortcut: a cell that goes on over several pages shows its turned text on the first one.
      const length = Math.min(height - top - bottom, pen.section.height - Math.abs(pen.section.margins.bottom) - y);
      const chunks = turnedChunks(cell, length, pen.section);
      const spare = Math.max(0, placed.width - left - right - heightOf(chunks)) * ({ center: 0.5, bottom: 1 }[cell.align] ?? 0);
      const isUp = cell.turned === 'up';
      const start = isUp ? x + spare : x + placed.width - left - right - spare;
      pen.turned(isUp, start, y, length, () => {
        let at = 0;
        for (const chunk of chunks) {
          chunk.draw(pen, 0, at + chunk.before);
          at += chunk.before + chunk.height + chunk.after;
        }
      });
    },
  });

  const layoutTable = (table: TableBlock, context: Context): Chunk[] => {
    if (table.rows.length === 0) return [];
    const widths = columnWidths(table, context.width);
    const edges = widths.reduce((list, w) => [...list, list[list.length - 1] + w], [0]);
    const total = edges[edges.length - 1];
    const firstMargin = table.rows[0].cells[0].margins.left;
    const origin =
      table.align === 'center' ? (context.width - total) / 2
        : table.align === 'right' ? context.width - total
          : table.indent - (doc.compatibility < 15 ? firstMargin : 0);

    interface OpenCell {
      cell: Cell;
      placed: PlacedCell;
      row: number;
      last: number;
      column: number;
      content: number;
    }
    const open: OpenCell[] = [];
    const rowCells: PlacedCell[][] = table.rows.map(() => []);
    table.rows.forEach((row, r) => {
      let column = row.skip;
      for (const cell of row.cells) {
        const [x, right] = [edges[column], edges[Math.min(column + cell.span, edges.length - 1)]];
        const above = cell.merge === 'continue' ? open.find((o) => o.column === column && o.last === r - 1 && o.cell.merge) : undefined;
        const placed: PlacedCell = {
          x, width: right - x, items: [], left: cell.margins.left, bottom: cell.margins.bottom,
          background: above ? above.cell.background : cell.background, borders: { ...cell.borders },
        };
        rowCells[r].push(placed);
        if (above) {
          above.last = r;
          placed.borders.top = NO_BORDER;
          rowCells[r - 1].find((c) => c.x === x)!.borders.bottom = NO_BORDER;
        } else {
          let y = cell.margins.top;
          const inner = Math.max(1, placed.width - cell.margins.left - cell.margins.right);
          // Also readies the letters, as all pictures of letters are stored before drawing starts.
          const longest = cell.turned ? measureBlocks(cell.blocks)[1] : 0;
          if (longest > 0) y += Math.min(longest + 1, context.section.height / 3);
          else for (const chunk of layoutBlocks(cell.blocks, { ...context, width: inner, obstacles: [], y: 0 })) {
            y += chunk.before;
            placed.items.push({ y, chunk });
            y += chunk.height + chunk.after;
          }
          open.push({ cell, placed, row: r, last: r, column, content: y + cell.margins.bottom });
        }
        column += cell.span;
      }
    });

    const single = new Map<number, OpenCell[]>();
    for (const o of open) {
      if (o.last !== o.row) continue;
      if (single.has(o.row)) single.get(o.row)!.push(o);
      else single.set(o.row, [o]);
    }
    const heights = table.rows.map((row, r) => {
      if (row.heightRule === 'exact' && row.height) return row.height;
      return Math.max(row.height, ...(single.get(r) ?? []).map((o) => o.content));
    });
    for (const o of open) {
      const have = heights.slice(o.row, o.last + 1).reduce((sum, h) => sum + h, 0);
      if (o.last > o.row && o.content > have) heights[o.last] += o.content - have;
    }
    for (const o of open) {
      const have = heights.slice(o.row, o.last + 1).reduce((sum, h) => sum + h, 0);
      const push = Math.max(0, have - o.content) * ({ center: 0.5, bottom: 1 }[o.cell.align] ?? 0);
      const items =
        o.cell.turned && o.placed.items.length === 0
          ? [{ y: o.cell.margins.top, chunk: turnedChunk(o.cell, o.placed, have) }]
          : o.placed.items.map((item) => ({ ...item, y: item.y + push }));
      // A cell merged over several rows hands its lines on to the row they fall in.
      let top = 0;
      for (let r = o.row; r <= o.last; r++) {
        const isEnd = r === o.last;
        rowCells[r].find((c) => c.x === o.placed.x)!.items = items
          .filter(({ y }) => y >= top - (r === o.row ? 1e6 : 0) && (isEnd || y < top + heights[r]))
          .map((item) => ({ ...item, y: item.y - top }));
        top += heights[r];
      }
    }

    const headingCount = table.rows.findIndex((row) => !row.header);
    const chunks = rowCells.map((cells, r) => {
      const chunk = makeRow(cells, heights[r], { keep: !!cells[0]?.items[cells[0].items.length - 1]?.chunk.keep }, !table.rows[r].cantSplit);
      return withOrigin(chunk, origin);
    });
    if (headingCount > 0) {
      const heading = chunks.slice(0, headingCount);
      for (const chunk of heading) chunk.keep = true;
      for (const chunk of chunks.slice(headingCount)) chunk.heading = heading;
    }
    return chunks;
  };

  const withOrigin = (chunk: Chunk, origin: number): Chunk => ({
    ...chunk,
    draw: (pen, x, y) => chunk.draw(pen, x + origin, y),
    split:
      chunk.split &&
      ((available, force) => {
        const parts = chunk.split!(available, force);
        return parts && [withOrigin(parts[0], origin), { ...withOrigin(parts[1], origin), heading: chunk.heading }];
      }),
  });

  const layoutBlocks = (blocks: Block[], context: Context): Chunk[] => {
    const chunks: Chunk[] = [];
    blocks.forEach((block, i) => {
      if (block.kind === 'section') return;
      let laidOut: Chunk[];
      if (block.kind === 'table') {
        const blocking = context.obstacles.filter((o) => o.bottom > context.y);
        laidOut = layoutTable(block, context);
        // Tables do not flow around pictures here: they start below them.
        if (blocking.length > 0 && laidOut[0]) laidOut[0].before += Math.max(...blocking.map((o) => o.bottom)) - context.y;
      } else {
        const [previous, next] = [blocks[i - 1], blocks[i + 1]];
        const style = { ...block.style };
        const isSame = (other?: Block) => other?.kind === 'paragraph' && other.style.styleId === style.styleId;
        if (style.contextualSpacing && isSame(previous)) style.before = 0;
        if (style.contextualSpacing && isSame(next)) style.after = 0;
        // Neighbours with the same frame share one frame.
        const frame = JSON.stringify(style.borders);
        const shares = (other?: Block) => other?.kind === 'paragraph' && frame !== '{}' && JSON.stringify(other.style.borders) === frame;
        if (shares(previous)) style.borders = { ...style.borders, top: style.borders.between ?? null };
        if (shares(next)) style.borders = { ...style.borders, bottom: null };
        if (style.pageBreakBefore) context.obstacles.length = 0;
        laidOut = layoutParagraph({ ...block, style }, context);
      }
      context.y += heightOf(laidOut);
      chunks.push(...laidOut);
    });
    return chunks;
  };

  // ---- Pages

  interface Page {
    section: Section;
    isFirst: boolean;
    number: number;
    top: number;
    bottom: number;
    draws: ((pen: Pen) => void)[];
    notes: string[];
    notesHeight: number;
  }
  const pages: Page[] = [];
  const noteWidth = (section: Section) => section.width - section.margins.left - section.margins.right;
  const noteChunks = (id: string, section: Section) =>
    layoutBlocks(doc.notes.get(id) ?? [], { width: noteWidth(section), section, obstacles: [], y: 0 });
  const edgeBlocks = (page: Page, which: 'headers' | 'footers'): Block[] => {
    const set = page.section[which];
    if (page.isFirst && page.section.titlePage) return set.first ?? [];
    if (doc.evenAndOdd && page.number % 2 === 0) return set.even ?? [];
    return set.default ?? [];
  };
  const edgeChunks = (page: Page, which: 'headers' | 'footers', values: PageValues) =>
    layoutBlocks(edgeBlocks(page, which), {
      width: noteWidth(page.section), section: page.section, page: values, obstacles: [], y: 0,
    });
  const roughValues: PageValues = { number: '1', total: '1', sectionTotal: '1' };

  const sections: { section: Section; blocks: Block[] }[] = [];
  let pending: Block[] = [];
  for (const block of [...doc.blocks.slice(0, -1), ...doc.endnotes, doc.blocks[doc.blocks.length - 1]]) {
    if (block.kind !== 'section') {
      pending.push(block);
      continue;
    }
    // A section without its own header or footer goes on with the one before.
    const previous = sections[sections.length - 1]?.section;
    block.headers = { ...previous?.headers, ...block.headers };
    block.footers = { ...previous?.footers, ...block.footers };
    sections.push({ section: block, blocks: pending });
    pending = [];
  }

  let hasContent = false;
  let y = 0;
  let columnTop = 0;
  for (const [index, { section, blocks }] of sections.entries()) {
    const { margins } = section;
    const columnWidth = (noteWidth(section) - (section.columns - 1) * section.columnGap) / section.columns;
    let isFirst = true;
    let column = 0;
    /** The current page filled up, as opposed to a page break in the document. */
    let ranOver = false;
    let page = pages[pages.length - 1];

    const newPage = () => {
      page = {
        section, isFirst, top: 0, bottom: 0, draws: [], notes: [], notesHeight: 0,
        number: isFirst && section.firstPageNumber !== undefined ? section.firstPageNumber : (pages[pages.length - 1]?.number ?? 0) + 1,
      };
      isFirst = false;
      // Tall headers and footers push the text further in, unless the margin is fixed (negative).
      page.top = Math.abs(margins.top);
      if (margins.top >= 0) page.top = Math.max(page.top, margins.header + heightOf(edgeChunks(page, 'headers', roughValues)));
      const footer = heightOf(edgeChunks(page, 'footers', roughValues));
      page.bottom = section.height - Math.abs(margins.bottom);
      if (margins.bottom >= 0 && footer > 0) page.bottom = Math.min(page.bottom, section.height - margins.footer - footer);
      page.bottom = Math.max(page.bottom, page.top + 40);
      pages.push(page);
      column = 0;
      y = columnTop = page.top;
    };
    const advance = (to: 'page' | 'column') => {
      if (to === 'column' && column < section.columns - 1) {
        column += 1;
        y = columnTop;
      } else {
        newPage();
      }
    };

    const before = sections[index - 1]?.section;
    if (section.type !== 'continuous' || !before || before.width !== section.width || before.height !== section.height) {
      newPage();
      if (section.type === 'evenPage' && page.number % 2 === 1) newPage();
      if (section.type === 'oddPage' && page.number % 2 === 0) newPage();
    } else {
      isFirst = false;
      columnTop = y;
    }

    const queue = layoutBlocks(blocks, { width: columnWidth, section, obstacles: [], y: 0 });
    // Word fills columns evenly when the text goes on below them.
    let columnLimit = Number.POSITIVE_INFINITY;
    const evenOut = section.columns > 1 && sections[index + 1]?.section.type === 'continuous';
    if (evenOut) {
      const total = heightOf(queue);
      const highest = Math.max(0, ...queue.map((c) => c.before + c.height + c.after));
      if (total / section.columns + highest < page.bottom - y) columnLimit = y + total / section.columns + highest / 2;
    }
    let lowest = y;

    const noteHeight = (chunks: Chunk[]) => {
      const added = chunks.flatMap((c) => c.notes).filter((id) => !page.notes.includes(id));
      if (added.length === 0) return 0;
      return added.reduce((sum, id) => sum + heightOf(noteChunks(id, section)), page.notes.length === 0 ? 12 : 0);
    };
    const roomLeft = (extraNotes = 0) => Math.min(page.bottom, columnLimit) - page.notesHeight - extraNotes - y;
    const put = (chunk: Chunk) => {
      const atTop = y === columnTop;
      const start = y + (atTop && ranOver ? 0 : chunk.before);
      page.notesHeight += noteHeight([chunk]);
      page.notes.push(...chunk.notes.filter((id) => !page.notes.includes(id)));
      const x = margins.left + column * (columnWidth + section.columnGap);
      page.draws.push((pen) => chunk.draw(pen, x, start));
      y = start + chunk.height + chunk.after;
      lowest = Math.max(lowest, y);
      hasContent = true;
      ranOver = false;
    };

    for (let i = 0; i < queue.length; ) {
      const chunk = queue[i];
      const atTop = () => y === columnTop;
      if (chunk.pageBefore && !(atTop() && column === 0)) {
        newPage();
        ranOver = false;
      }
      let end = i;
      while (queue[end].keep && end + 1 < queue.length && !queue[end].to && !queue[end + 1].pageBefore) end += 1;
      const group = queue.slice(i, end + 1);
      const tail = group[group.length - 1];
      const heading = atTop() && ranOver ? (chunk.heading ?? []) : [];
      const measure = (last: number) =>
        heightOf(heading) + heightOf(group) - tail.after - tail.height + last - (atTop() && ranOver ? chunk.before : 0);
      const notes = noteHeight(group);
      const fits = measure(tail.minimum ?? tail.height - (tail.overhang ?? 0)) <= roomLeft(notes) + 0.01;
      const pageRoom = page.bottom - page.top;
      const breakPage = () => {
        advance('column');
        ranOver = true;
      };
      if (!fits && !atTop() && measure(tail.minimum ?? tail.height - (tail.overhang ?? 0)) <= pageRoom) {
        breakPage();
        continue;
      }
      heading.forEach(put);
      // The group fits, or is too long for any page and has to break somewhere.
      const count = fits ? Math.max(1, group.length - 1) : 1;
      for (const part of group.slice(0, count)) {
        const space = roomLeft(noteHeight([part])) - (y === columnTop && ranOver ? 0 : part.before);
        if (part.height - (part.overhang ?? 0) <= space + 0.01) {
          put(part);
          i += 1;
          continue;
        }
        const pieces = part.split?.(space, y === columnTop);
        if (pieces) {
          put(pieces[0]);
          queue.splice(i, 1, pieces[1]);
          breakPage();
        } else if (y === columnTop || (heading.length > 0 && part === chunk)) {
          put(part);
          i += 1;
        } else {
          breakPage();
        }
        break;
      }
      const placed = queue[i - 1];
      if (placed?.to && y !== columnTop && i > 0 && placed === group[Math.min(count, group.length) - 1]) {
        advance(placed.to);
        ranOver = false;
      }
    }
    if (section.columns > 1) y = lowest;
  }
  if (!doc.isSlides && (!hasContent || (doc.texts.every(({ text }) => !text.trim()) && images.size === 0))) {
    throw new AppError(t('This Word document contains no extractable text.'));
  }

  // ---- Drawing

  onProgress?.(80, t('Drawing pages...'));
  const drawn: Pen[] = [];
  const finalChunks = pages.map((page) => {
    const values: PageValues = {
      number: formatNumber(page.number, page.section.numberFormat),
      total: String(pages.length),
      sectionTotal: String(pages.filter((p) => p.section === page.section).length),
    };
    return { values, header: edgeChunks(page, 'headers', values), footer: edgeChunks(page, 'footers', values) };
  });
  for (const glyph of glyphs.values()) if (glyph) glyph.image = await pdfDoc.embedPng(glyph.dataUrl);

  for (const [index, page] of pages.entries()) {
    const { section } = page;
    const pen = new Pen(pdfDoc.addPage([section.width, section.height]), section, finalChunks[index].values);
    if (doc.pageColor) pen.rect(0, 0, section.width, section.height, doc.pageColor, 'behind');
    if (section.frame.pages === 'allPages' || (section.frame.pages === 'firstPage') === page.isFirst) {
      const { borders: { left, right, top, bottom }, fromPage } = section.frame;
      const inset = (border: Border | null | undefined, margin: number) =>
        !border ? 0 : fromPage ? border.space : Math.max(0, Math.abs(margin) - border.space);
      const [x1, x2] = [inset(left, section.margins.left), section.width - inset(right, section.margins.right)];
      const [y1, y2] = [inset(top, section.margins.top), section.height - inset(bottom, section.margins.bottom)];
      if (left) pen.line(x1, y1, x1, y2, left);
      if (right) pen.line(x2, y1, x2, y2, right);
      if (top) pen.line(x1, y1, x2, y1, top);
      if (bottom) pen.line(x1, y2, x2, y2, bottom);
    }
    const stack = (chunks: Chunk[], top: number) => {
      let at = top;
      for (const chunk of chunks) {
        chunk.draw(pen, section.margins.left, at + chunk.before);
        at += chunk.before + chunk.height + chunk.after;
      }
    };
    const { header, footer } = finalChunks[index];
    stack(header, section.margins.header);
    stack(footer, section.height - section.margins.footer - heightOf(footer));
    if (page.notes.length > 0) {
      const top = page.bottom - page.notesHeight + 6;
      pen.line(section.margins.left, top, section.margins.left + 144, top, { width: 0.5, color: '000000', style: 'single', space: 0 });
      stack(page.notes.flatMap((id) => noteChunks(id, section)), top + 6);
    }
    for (const draw of page.draws) draw(pen);
    drawn.push(pen);
    if (index % 20 === 19) await new Promise((resolve) => setTimeout(resolve, 0));
  }
  for (const pen of drawn) pen.finish();
  for (const { page, rect, name } of localLinks) {
    const target = bookmarks.get(name);
    if (!target) continue;
    const { context } = pdfDoc;
    page.node.addAnnot(
      context.register(
        context.obj({
          Type: 'Annot', Subtype: 'Link', Border: [0, 0, 0], Rect: rect,
          Dest: [target.page.ref, 'XYZ', null, target.page.getHeight() - target.top, null],
        })
      )
    );
  }

  onProgress?.(95, t('Saving PDF...'));
  const bytes = await pdfDoc.save();
  const count = (n: number, one: Phrase, many: Phrase) => (n > 0 ? [t(n === 1 ? one : many, { n })] : []);
  const leftOut = [
    ...count(doc.leftOut.equations, '{n} equation', '{n} equations'),
    ...count(doc.leftOut.drawings, '{n} drawn shape', '{n} drawn shapes'),
    ...count(missingPictures, '{n} picture', '{n} pictures'),
  ];
  const replaced = [...fonts.replaced];
  return {
    blob: new Blob([bytes as BlobPart], { type: 'application/pdf' }),
    pageCount: pages.length,
    note:
      [
        leftOut.length > 0 && t('Left out: {parts}.', { parts: leftOut.join(t(' and ')) }),
        replaced.length > 0 &&
          t(
            replaced.length === 1
              ? 'This file does not contain the font {fonts}, so a similar one was used. Lines and pages may break in slightly different places.'
              : 'This file does not contain the fonts {fonts}, so a similar one was used. Lines and pages may break in slightly different places.',
            { fonts: replaced.join(', ') }
          ),
        missingLetters && t('Some symbols could not be drawn and show as "?".'),
      ]
        .filter(Boolean)
        .join(' ') || undefined,
  };
}

const MAX_SQUEEZE = 0.25;

const segmenter =
  typeof Intl !== 'undefined' && 'Segmenter' in Intl ? new Intl.Segmenter(undefined, { granularity: 'grapheme' }) : null;

/** Splits text into what a reader sees as single characters; joined scripts stay together as words. */
function splitClusters(text: string): string[] {
  // Plain Latin text, Vietnamese included, is the usual case and needs no segmenting.
  if (!/[^\u0000-\u02ff\u1e00-\u206f]/.test(text)) return [...text];
  const clusters: string[] = [];
  for (const cluster of segmenter ? [...segmenter.segment(text)].map((s) => s.segment) : [...text]) {
    const last = clusters.length - 1;
    if (last >= 0 && COMPLEX.test(cluster) && COMPLEX.test(clusters[last])) clusters[last] += cluster;
    else clusters.push(cluster);
  }
  return clusters;
}

type FontPicker = ((style: RunStyle) => { main: TextFont; spare?: TextFont }) & { replaced: Set<string> };

/** Loads every font the document uses, plus a spare one for letters that some of them lack. */
async function loadFonts(pdfDoc: PDFDocument, zip: JSZip, doc: WordDocument): Promise<FontPicker> {
  const loaded = new Map<string, TextFont>();
  const faces = new Map<string, Partial<Record<string, Uint8Array>>>();
  const replaced = new Set<string>();
  const keyOf = (style: RunStyle) => `${style.font.toLowerCase()}|${style.bold}|${style.italic}`;

  const load = async (family: LookalikeFamily, bold: boolean, italic: boolean) => {
    const key = `*${family}|${bold}|${italic}`;
    if (!loaded.has(key)) loaded.set(key, await embedTextFont(pdfDoc, family, bold, italic));
    return loaded.get(key)!;
  };
  const readFace = async ({ path, key }: FontRef): Promise<Uint8Array | undefined> => {
    const bytes = await zip.file(path)?.async('uint8array');
    // Word scrambles the first 32 bytes with the font's key; Google Docs uses a key of zeros.
    const digits = key.replace(/[^0-9a-f]/gi, '');
    if (bytes && digits.length === 32) {
      const mask = digits.match(/../g)!.reverse().map((pair) => Number.parseInt(pair, 16));
      for (let i = 0; i < 32; i++) bytes[i] ^= mask[i % 16];
    }
    return bytes;
  };

  const wanted = new Map<string, RunStyle>();
  const collect = (blocks: Block[]) => {
    for (const block of blocks) {
      if (block.kind === 'paragraph') {
        wanted.set(keyOf(block.mark), block.mark);
        for (const inline of block.inlines) {
          if ('style' in inline) wanted.set(keyOf(inline.style), inline.style);
          if (inline.kind === 'drawing') inline.parts.forEach((part) => part.box && collect(part.box.blocks));
        }
        if (block.label) wanted.set(keyOf(block.label.style), block.label.style);
      } else if (block.kind === 'table') {
        block.rows.forEach((row) => row.cells.forEach((cell) => collect(cell.blocks)));
      } else {
        [...Object.values(block.headers), ...Object.values(block.footers)].forEach(collect);
      }
    }
  };
  [doc.blocks, doc.endnotes, ...doc.notes.values()].forEach(collect);
  const textStyles = new Set(doc.texts.filter(({ text }) => text.trim()).map(({ style }) => keyOf(style)));

  for (const [key, style] of wanted) {
    const name = style.font.toLowerCase();
    const refs = doc.embeddedFonts.get(name);
    if (refs) {
      if (!faces.has(name)) {
        const entries = await Promise.all(Object.entries(refs).map(async ([face, ref]) => [face, await readFace(ref)]));
        faces.set(name, Object.fromEntries(entries) as Record<string, Uint8Array>);
      }
      try {
        loaded.set(key, await embedTextFont(pdfDoc, faces.get(name)!, style.bold, style.italic));
        continue;
      } catch (error) {
        console.warn(`The font ${style.font} inside the Word file cannot be read; using a similar one.`, error);
      }
    }
    const { family, exact } = chooseLookalike(style.font, doc.fontKinds.get(name) ?? '');
    if (!exact && textStyles.has(key)) replaced.add(style.font);
    loaded.set(key, await load(family, style.bold, style.italic));
  }

  // The spare font is only fetched when some letter needs it.
  const spares = new Map<string, TextFont>();
  for (const { text, style } of doc.texts) {
    const key = keyOf(style);
    const main = loaded.get(key);
    const spareKey = `${style.bold}|${style.italic}`;
    if (main && !spares.has(spareKey) && [...text].some((char) => !main.has(char))) {
      spares.set(spareKey, await load('arial', style.bold, style.italic));
    }
  }
  const pick = (style: RunStyle) => ({
    main: loaded.get(keyOf(style)) ?? [...loaded.values()][0],
    spare: spares.get(`${style.bold}|${style.italic}`),
  });
  return Object.assign(pick, { replaced });
}
