import * as dingbats from 'dingbat-to-unicode';
import type JSZip from 'jszip';
import { FileError } from './errorText';
import { t } from './i18n';
import { drawChart } from './officeChart';
import { readThemeColors } from './officeLook';
import { type Point, isOpenShape, shapePaths } from './officeShapes';

// Reads a Word (.docx) file into paragraphs, tables and page settings with every style already
// worked out. All lengths are in points. docxToPdf.ts turns the result into pages.

export interface RunStyle {
  font: string;
  size: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  caps: boolean;
  smallCaps: boolean;
  hidden: boolean;
  /** "RRGGBB" */
  color?: string;
  background?: string;
  vertical?: 'superscript' | 'subscript';
  /** Extra space after each letter. */
  spacing: number;
  raise: number;
  /** A web address, or "#name" for a place in this document. */
  link?: string;
}

export interface TabStop {
  position: number;
  align: string;
  leader?: string;
}

export interface Border {
  width: number;
  color: string;
  style: string;
  space: number;
}
export type Edge = 'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV' | 'between';
export type Borders = Partial<Record<Edge, Border | null>>;

export interface ParagraphStyle {
  align: string;
  left: number;
  right: number;
  /** Extra indent of the first line; negative for a hanging indent. */
  first: number;
  before: number;
  after: number;
  line: number;
  lineRule: string;
  keepNext: boolean;
  keepLines: boolean;
  widowControl: boolean;
  pageBreakBefore: boolean;
  contextualSpacing: boolean;
  /** The next paragraph starts at the same height, as beside a page number in a frame of its own. */
  overlay?: boolean;
  tabs: TabStop[];
  background?: string;
  borders: Borders;
  numId?: string;
  level?: number;
  styleId?: string;
}

export interface Picture {
  path: string;
  crop: [left: number, top: number, right: number, bottom: number];
  rotation: number;
  /** Mirrored left to right, upside down. */
  flip?: [boolean, boolean];
  /** Only the part inside this outline shows, in points from the top left of the picture. */
  clip?: Point[][];
}

/** Colours that run into each other. */
export interface Gradient {
  /** How far along each colour is, from 0 to 1; `opacity` is only set when the colours fade in or out. */
  stops: { at: number; color: string; opacity?: number }[];
  /** Direction in degrees, clockwise from the right; without one, the colours spread from the middle. */
  angle?: number;
  /** Where that middle is, as a share of the width and height. */
  center?: Point;
}

export interface TextBox {
  blocks: Block[];
  fill?: string;
  line?: Border;
  inset: [left: number, top: number, right: number, bottom: number];
  /** The box is as tall as its text. */
  fitsText: boolean;
  /** 0 puts the text at the top of the box, 1 at the bottom. */
  align: number;
  /** Corners of a shape that is not a plain box, in points from its top left; outlines inside others can be holes. */
  outline?: { paths: Point[][]; closed: boolean; arrows: [start: boolean, end: boolean]; hasHoles?: boolean };
  gradient?: Gradient;
  /** How a slide places the text: it may stick out of its shape, but is made smaller before it leaves the slide. */
  slide?: {
    /** Degrees that the text is turned within the shape. */
    turn: number;
    /** Lines only end where the author ended them. */
    noWrap: boolean;
    /** The text is made smaller to fit in the shape. */
    shrink: boolean;
  };
}

/** A picture or text box, placed either in the text line or at a position on the page. */
export interface Drawing {
  kind: 'drawing';
  width: number;
  height: number;
  /** The parts are drawn this much larger or smaller. */
  scale?: number;
  parts: {
    x: number; y: number; width: number; height: number; picture?: Picture; box?: TextBox;
    /** Degrees that it is turned around its middle. */
    turn?: number;
    /** 1 when it hides what is behind it. */
    opacity?: number;
  }[];
  anchor?: {
    xFrom: string;
    x: number;
    xAlign?: string;
    yFrom: string;
    y: number;
    yAlign?: string;
    wrap: 'none' | 'beside' | 'topBottom';
    behind: boolean;
    gap: [left: number, top: number, right: number, bottom: number];
  };
}

export type Inline =
  | { kind: 'text'; text: string; style: RunStyle }
  | { kind: 'field'; name: string; style: RunStyle }
  | { kind: 'tab'; style: RunStyle; stop?: 'center' | 'right' | 'left' }
  | { kind: 'break'; to: 'line' | 'page' | 'column'; style: RunStyle }
  | { kind: 'note'; id: string; text: string; style: RunStyle }
  | { kind: 'rule'; height: number; color: string }
  | { kind: 'bookmark'; name: string }
  | Drawing;

export interface ParagraphBlock {
  kind: 'paragraph';
  style: ParagraphStyle;
  inlines: Inline[];
  /** Style of the paragraph mark, which gives an empty line its height. */
  mark: RunStyle;
  /** The list number or bullet, with what follows it. */
  label?: { text: string; style: RunStyle; suffix: string; align: string };
}

export interface Cell {
  blocks: Block[];
  span: number;
  merge?: 'start' | 'continue';
  width?: number;
  background?: string;
  borders: Borders;
  margins: { top: number; bottom: number; left: number; right: number };
  align: string;
  /** Text turned sideways, read from the bottom up or from the top down. */
  turned?: 'up' | 'down';
}

export interface TableBlock {
  kind: 'table';
  columns: number[];
  width?: { value: number; type: string };
  fixed: boolean;
  align: string;
  indent: number;
  rows: { cells: Cell[]; skip: number; height: number; heightRule: string; cantSplit: boolean; header: boolean }[];
}

export interface Section {
  kind: 'section';
  type: string;
  width: number;
  height: number;
  margins: { top: number; bottom: number; left: number; right: number; header: number; footer: number };
  columns: number;
  columnGap: number;
  firstPageNumber?: number;
  numberFormat: string;
  titlePage: boolean;
  /** Frame around the page, measured from the page edge or from the text. */
  frame: { borders: Borders; fromPage: boolean; pages: string };
  headers: Record<string, Block[]>;
  footers: Record<string, Block[]>;
}

export type Block = ParagraphBlock | TableBlock | Section;

export interface WordDocument {
  blocks: Block[];
  notes: Map<string, Block[]>;
  endnotes: Block[];
  texts: { text: string; style: RunStyle }[];
  pictures: Set<string>;
  embeddedFonts: Map<string, Partial<Record<'regular' | 'bold' | 'italic' | 'boldItalic', FontRef>>>;
  fontKinds: Map<string, string>;
  tabWidth: number;
  /** The Word version whose layout rules the file asks for: 15 is Word 2013 and newer. */
  compatibility: number;
  evenAndOdd: boolean;
  pageColor?: string;
  leftOut: { equations: number; drawings: number };
  /** The pages are slides, which may be empty. */
  isSlides?: boolean;
}

export interface FontRef {
  path: string;
  key: string;
}

export interface Part {
  root: Element | null;
  rels: Map<string, { target: string; external: boolean }>;
}

type ParagraphProps = Partial<ParagraphStyle>;
type RunProps = Partial<RunStyle>;

interface Style {
  paragraph: ParagraphProps;
  run: RunProps;
  /** Style element chain, base first. */
  chain: Element[];
}

interface Inherited {
  /** Colour behind the text. */
  paper?: string;
  paragraph: ParagraphProps;
  run: RunProps;
}

const HIGHLIGHTS: Record<string, string> = {
  black: '000000', blue: '0000FF', cyan: '00FFFF', green: '00FF00', magenta: 'FF00FF', red: 'FF0000',
  yellow: 'FFFF00', white: 'FFFFFF', darkBlue: '000080', darkCyan: '008080', darkGreen: '008000',
  darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0',
};

export const children = (el: Element | null | undefined, name?: string): Element[] =>
  Array.from(el?.childNodes ?? []).filter(
    (node): node is Element => node.nodeType === 1 && (!name || (node as Element).localName === name)
  );
export const child = (el: Element | null | undefined, ...path: string[]): Element | undefined =>
  path.reduce<Element | null | undefined>((at, name) => children(at, name)[0], el) ?? undefined;
export const descendants = (el: Element, name: string) => Array.from(el.getElementsByTagNameNS('*', name));
export const attribute = (el: Element | null | undefined, name: string, prefix = 'w'): string | undefined =>
  el?.getAttribute(prefix ? `${prefix}:${name}` : name) || undefined;
const POINTS: Record<string, number> = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, pi: 12 };
const number = (el: Element | null | undefined, name: string, scale: number, prefix = 'w') => {
  const text = attribute(el, name, prefix) ?? '';
  const value = Number.parseFloat(text);
  if (!Number.isFinite(value)) return undefined;
  // "Strict Open XML" files write "72pt" and "50%" where others write 1440 and 2500.
  const points = POINTS[/[a-z]+$/.exec(text)?.[0] ?? ''];
  if (points) return value * points * (scale === 1 / 2 ? 1 : 20 * scale);
  return value * (text.endsWith('%') ? (prefix ? 50 : 1000) : 1) * scale;
};
const TWIP = 1 / 20;
const EMU = 1 / 12700;
const isOn = (el: Element) => !/^(0|false|off|none)$/.test(attribute(el, 'val') ?? '');
const color = (value: string | undefined) =>
  value && /^[0-9a-f]{6}$/i.test(value) ? value.toUpperCase() : undefined;

function assign<T extends object, K extends keyof T>(target: T, key: K, value: T[K] | undefined) {
  if (value !== undefined) target[key] = value;
}

function readShading(el: Element | undefined): string | undefined {
  if (!el) return undefined;
  return attribute(el, 'val') === 'solid' ? color(attribute(el, 'color')) : color(attribute(el, 'fill'));
}

function readBorders(el: Element | undefined): Borders {
  const borders: Borders = {};
  for (const edge of children(el)) {
    const name = { start: 'left', end: 'right' }[edge.localName] ?? edge.localName;
    const style = attribute(edge, 'val') ?? 'none';
    borders[name as Edge] = /^(nil|none)$/.test(style)
      ? null
      : {
          width: Math.max(0.25, number(edge, 'sz', 1 / 8) ?? 0.5),
          color: color(attribute(edge, 'color')) ?? '000000',
          space: number(edge, 'space', 1) ?? 0,
          style,
        };
  }
  return borders;
}

function mergeParagraph(...all: ParagraphProps[]): ParagraphProps {
  return all.reduce((base, next) => {
    const tabs = [...(base.tabs ?? [])];
    for (const tab of next.tabs ?? []) {
      const same = tabs.findIndex((t) => Math.abs(t.position - tab.position) < 0.5);
      if (same >= 0) tabs.splice(same, 1);
      tabs.push(tab);
    }
    return { ...base, ...next, tabs };
  }, {});
}

export function formatNumber(value: number, format: string): string {
  const letters = () => String.fromCharCode(97 + ((value - 1) % 26)).repeat(Math.ceil(value / 26));
  const roman = () => {
    let rest = value;
    let text = '';
    for (const [size, digits] of [
      [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
      [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
    ] as const) {
      for (; rest >= size; rest -= size) text += digits;
    }
    return text;
  };
  if (value > 0) {
    if (format === 'lowerLetter') return letters();
    if (format === 'upperLetter') return letters().toUpperCase();
    if (format === 'lowerRoman') return roman();
    if (format === 'upperRoman') return roman().toUpperCase();
  }
  if (format === 'none') return '';
  return format === 'decimalZero' ? String(value).padStart(2, '0') : String(value);
}

/** Word writes text without a colour of its own in white on a dark background. */
function isDark(paper: string | undefined): boolean {
  if (!paper) return false;
  const [r, g, b] = [0, 2, 4].map((at) => Number.parseInt(paper.slice(at, at + 2), 16));
  return r * 0.3 + g * 0.59 + b * 0.11 < 62;
}

/** Letters typed in a symbol font are pictures there; this gives the matching standard characters. */
export function readSymbols(text: string, font: string): string {
  const isPrivate = /[\uf000-\uf0ff]/.test(text);
  if (!isPrivate && !/^(symbol|wingdings|webdings)/i.test(font)) return text;
  const typeface = /^(symbol|wingdings|webdings)/i.test(font) ? font : 'Symbol';
  return [...text]
    .map((char) => {
      const code = char.charCodeAt(0);
      const symbol = dingbats.codePoint(typeface, code >= 0xf000 ? code - 0xf000 : code);
      return symbol?.string ?? (code >= 0xf000 ? '•' : char);
    })
    .join('');
}

// Letters 0xA1 to 0xFE in the old Vietnamese ".Vn" fonts (TCVN3); a dot marks codes that they do not use.
const TCVN3 =
  'ĂÂÊÔƠƯĐăâêôơưđ......àảãáạ.ằẳẵắ.......ặầẩẫấậè.ẻẽéẹềểễếệìỉ...ĩíịò.ỏõóọồổỗốộờởỡớợù.ủũúụừửữứựỳỷỹýỵ';

/** Without those fonts their text reads as "Céng hßa"; this gives the normal letters. */
function readTcvn3(text: string): string {
  if (/[\u0100-\u1eff]/.test(text)) return text; // Normal letters already.
  return text.replace(/[\u00a1-\u00fe\uf0a1-\uf0fe]/g, (char) => {
    const letter = TCVN3[(char.charCodeAt(0) & 0xff) - 0xa1];
    return letter === '.' ? char : letter;
  });
}

export const BASE_RUN: RunStyle = {
  font: 'Times New Roman', size: 10, bold: false, italic: false, underline: false, strike: false,
  caps: false, smallCaps: false, hidden: false, spacing: 0, raise: 0,
};
export const BASE_PARAGRAPH: ParagraphStyle = {
  align: 'left', left: 0, right: 0, first: 0, before: 0, after: 0, line: 1, lineRule: 'auto',
  keepNext: false, keepLines: false, widowControl: true, pageBreakBefore: false,
  contextualSpacing: false, tabs: [], borders: {},
};

/** Reads one file of an Office document, with the files it points to. */
export async function readPart(zip: JSZip, path: string): Promise<Part> {
  const parser = new DOMParser();
  const parse = async (name: string) => {
    const xml = await zip.file(name)?.async('string');
    return xml ? parser.parseFromString(xml.replace(/^\uFEFF/, ''), 'text/xml').documentElement : null;
  };
  const slash = path.lastIndexOf('/') + 1;
  const folder = path.slice(0, slash);
  const rels: Part['rels'] = new Map();
  for (const rel of children(await parse(`${folder}_rels/${path.slice(slash)}.rels`))) {
    const target = rel.getAttribute('Target') ?? '';
    const external = rel.getAttribute('TargetMode') === 'External';
    rels.set(rel.getAttribute('Id') ?? '', {
      external,
      target: external
        ? target
        : target.startsWith('/')
          ? target.slice(1)
          : decodeURIComponent(new URL(target, `file:///${folder}`).pathname.slice(1)),
    });
  }
  return { root: await parse(path), rels };
}

/** Adds letters and tabs to a line, with old Vietnamese and symbol fonts turned into normal letters. */
export function addTextTo(doc: WordDocument, out: Inline[], raw: string, style: RunStyle) {
  if (style.hidden || !raw) return;
  const isTcvn3 = /^\.vn/i.test(style.font) && !doc.embeddedFonts.has(style.font.toLowerCase());
  // The fonts with an H at the end have capitals only.
  if (isTcvn3 && /[a-z]H$/.test(style.font)) style = { ...style, caps: true };
  const text = readSymbols(isTcvn3 ? readTcvn3(raw) : raw, style.font).normalize('NFC').replace(/[\r\n]/g, ' ');
  text.split('\t').forEach((part, i) => {
    if (i > 0) out.push({ kind: 'tab', style });
    if (!part) return;
    doc.texts.push({ text: part, style });
    out.push({ kind: 'text', text: part, style });
  });
}

/** The positions of a shape's yellow handles, which say how round or pointed it is. */
export function readAdjustments(geometry: Element | undefined): (number | undefined)[] {
  const values: (number | undefined)[] = [];
  for (const guide of children(child(geometry, 'avLst'), 'gd')) {
    const value = Number(/^val (-?\d+)/.exec(guide.getAttribute('fmla') ?? '')?.[1] ?? Number.NaN);
    if (Number.isFinite(value)) values[Number(/\d+$/.exec(guide.getAttribute('name') ?? '')?.[0] ?? 1) - 1] = value;
  }
  return values;
}

export async function readWordDocument(zip: JSZip): Promise<WordDocument> {
  const loadPart = (path: string) => readPart(zip, path);

  const main = await loadPart(
    [...(await loadPart('')).rels.values()].find((rel) => /document\d*\.xml$/.test(rel.target))?.target ??
      'word/document.xml'
  );
  const partPath = (file: string) =>
    [...main.rels.values()].find((rel) => rel.target.endsWith(`/${file}`))?.target ?? `word/${file}`;
  const [styles, numbering, settings, fontTable, footnotes, endnotes] = await Promise.all(
    ['styles.xml', 'numbering.xml', 'settings.xml', 'fontTable.xml', 'footnotes.xml', 'endnotes.xml'].map(
      (file) => loadPart(partPath(file))
    )
  );
  const themePath = [...main.rels.values()].find((rel) => /theme\d*\.xml$/.test(rel.target))?.target;
  const themePart: Part = themePath ? await loadPart(themePath) : { root: null, rels: new Map() };
  const theme = themePart.root;
  const charts = new Map<string, Part>();
  for (const { target } of main.rels.values()) if (/\/charts\/chart[^/]*\.xml$/.test(target)) charts.set(target, await loadPart(target));

  const doc: WordDocument = {
    blocks: [],
    notes: new Map(),
    endnotes: [],
    texts: [],
    pictures: new Set(),
    embeddedFonts: new Map(),
    fontKinds: new Map(),
    tabWidth: number(child(settings.root, 'defaultTabStop'), 'val', TWIP) || 36,
    compatibility:
      number(
        children(child(settings.root, 'compat'), 'compatSetting').find(
          (el) => attribute(el, 'name') === 'compatibilityMode'
        ),
        'val',
        1
      ) ?? 12,
    evenAndOdd: children(settings.root, 'evenAndOddHeaders').some(isOn),
    pageColor: children(settings.root, 'displayBackgroundShape').some(isOn)
      ? color(attribute(child(main.root, 'background'), 'color'))
      : undefined,
    leftOut: { equations: 0, drawings: 0 },
  };

  for (const font of children(fontTable.root, 'font')) {
    const name = (attribute(font, 'name') ?? '').toLowerCase();
    doc.fontKinds.set(name, attribute(child(font, 'family'), 'val') ?? '');
    for (const [tag, style] of [
      ['embedRegular', 'regular'], ['embedBold', 'bold'], ['embedItalic', 'italic'], ['embedBoldItalic', 'boldItalic'],
    ] as const) {
      const el = child(font, tag);
      const path = fontTable.rels.get(attribute(el, 'id', 'r') ?? '')?.target;
      if (!path) continue;
      const faces = doc.embeddedFonts.get(name) ?? {};
      faces[style] = { path, key: attribute(el, 'fontKey') ?? '' };
      doc.embeddedFonts.set(name, faces);
    }
  }

  const themeFont = (name: string) => {
    const latin = theme && descendants(theme, name.startsWith('major') ? 'majorFont' : 'minorFont')[0];
    return attribute(child(latin, 'latin'), 'typeface', '');
  };

  /** The first colour in a drawing's fill or line; theme colours come with changes in brightness. */
  const drawingColor = (el: Element | undefined): string | undefined => {
    const [plain] = el ? descendants(el, 'srgbClr') : [];
    const [themed] = el ? descendants(el, 'schemeClr') : [];
    const name = attribute(themed, 'val', '') ?? '';
    const entry = theme && themed && child(descendants(theme, 'clrScheme')[0], { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }[name] ?? name);
    const base =
      color(attribute(plain, 'val', '')) ??
      color(attribute(child(entry, 'srgbClr'), 'val', '') ?? attribute(child(entry, 'sysClr'), 'lastClr', ''));
    if (!base) return undefined;
    const change = (kind: string, otherwise: number) => number(child(plain ?? themed, kind), 'val', 1 / 100000, '') ?? otherwise;
    const scale = change('lumMod', 1) * change('shade', 1);
    const lift = change('lumOff', 0);
    const tint = change('tint', 1);
    return [0, 2, 4]
      .map((at) => {
        const value = (Number.parseInt(base.slice(at, at + 2), 16) / 255) * scale + lift;
        return Math.round(Math.min(1, value * tint + 1 - tint) * 255).toString(16).padStart(2, '0');
      })
      .join('')
      .toUpperCase();
  };

  const readRunProps = (el: Element | undefined): RunProps => {
    const props: RunProps = {};
    for (const p of children(el)) {
      const value = attribute(p, 'val');
      switch (p.localName) {
        case 'rFonts': {
          const themed = attribute(p, 'asciiTheme') ?? attribute(p, 'hAnsiTheme');
          assign(props, 'font', (themed && themeFont(themed)) || attribute(p, 'ascii') || attribute(p, 'hAnsi'));
          break;
        }
        case 'b': props.bold = isOn(p); break;
        case 'i': props.italic = isOn(p); break;
        case 'u': props.underline = isOn(p); break;
        case 'strike': case 'dstrike': props.strike = isOn(p); break;
        case 'caps': props.caps = isOn(p); break;
        case 'smallCaps': props.smallCaps = isOn(p); break;
        case 'vanish': props.hidden = isOn(p); break;
        case 'sz': assign(props, 'size', number(p, 'val', 1 / 2)); break;
        case 'color': props.color = color(value); break;
        case 'highlight': props.background = HIGHLIGHTS[value ?? '']; break;
        case 'shd': if (!('background' in props) || !props.background) props.background = readShading(p); break;
        case 'vertAlign':
          props.vertical = value === 'superscript' || value === 'subscript' ? value : undefined;
          break;
        case 'spacing': assign(props, 'spacing', number(p, 'val', TWIP)); break;
        case 'position': assign(props, 'raise', number(p, 'val', 1 / 2)); break;
      }
    }
    return props;
  };

  const readParagraphProps = (el: Element | undefined): ParagraphProps => {
    const props: ParagraphProps = {};
    for (const p of children(el)) {
      switch (p.localName) {
        case 'jc': {
          const value = attribute(p, 'val') ?? 'left';
          props.align =
            { start: 'left', end: 'right', distribute: 'both' }[value] ?? (/kashida/i.test(value) ? 'both' : value);
          break;
        }
        case 'ind': {
          assign(props, 'left', number(p, 'left', TWIP) ?? number(p, 'start', TWIP));
          assign(props, 'right', number(p, 'right', TWIP) ?? number(p, 'end', TWIP));
          const hanging = number(p, 'hanging', TWIP);
          assign(props, 'first', hanging !== undefined ? -hanging : number(p, 'firstLine', TWIP));
          break;
        }
        case 'spacing': {
          const isAuto = (name: string) => /^(1|true|on)$/.test(attribute(p, name) ?? '');
          assign(props, 'before', isAuto('beforeAutospacing') ? 14 : number(p, 'before', TWIP));
          assign(props, 'after', isAuto('afterAutospacing') ? 14 : number(p, 'after', TWIP));
          const rule = attribute(p, 'lineRule') ?? 'auto';
          const line = number(p, 'line', rule === 'auto' ? 1 / 240 : TWIP);
          if (line) Object.assign(props, { line, lineRule: rule });
          break;
        }
        case 'keepNext': props.keepNext = isOn(p); break;
        case 'keepLines': props.keepLines = isOn(p); break;
        case 'widowControl': props.widowControl = isOn(p); break;
        case 'pageBreakBefore': props.pageBreakBefore = isOn(p); break;
        case 'contextualSpacing': props.contextualSpacing = isOn(p); break;
        case 'shd': props.background = readShading(p); break;
        case 'pBdr': props.borders = readBorders(p); break;
        case 'tabs':
          props.tabs = children(p, 'tab').map((tab) => ({
            position: number(tab, 'pos', TWIP) ?? 0,
            // "num" is the old name for the tab stop behind a list number.
            align: attribute(tab, 'val')?.replace(/^(num|start)$/, 'left').replace('end', 'right') ?? 'left',
            leader: attribute(tab, 'leader'),
          }));
          break;
        case 'numPr':
          assign(props, 'numId', attribute(child(p, 'numId'), 'val'));
          assign(props, 'level', number(child(p, 'ilvl'), 'val', 1));
          break;
        case 'pStyle': assign(props, 'styleId', attribute(p, 'val')); break;
      }
    }
    return props;
  };

  // Styles
  const styleElements = new Map<string, Element>();
  let defaultParagraphStyle = '';
  let defaultTableStyle = '';
  for (const style of children(styles.root, 'style')) {
    const id = attribute(style, 'styleId') ?? '';
    styleElements.set(id, style);
    if (/^(1|true|on)$/.test(attribute(style, 'default') ?? '')) {
      if (attribute(style, 'type') === 'paragraph') defaultParagraphStyle = id;
      if (attribute(style, 'type') === 'table') defaultTableStyle = id;
    }
  }
  const defaults = child(styles.root, 'docDefaults');
  const defaultRun = readRunProps(child(defaults, 'rPrDefault', 'rPr'));
  const defaultParagraph = readParagraphProps(child(defaults, 'pPrDefault', 'pPr'));
  const resolvedStyles = new Map<string, Style>();
  const getStyle = (id: string | undefined): Style => {
    const known = resolvedStyles.get(id ?? '');
    if (known) return known;
    const chain: Element[] = [];
    let at = styleElements.get(id ?? '');
    while (at && !chain.includes(at)) {
      chain.unshift(at);
      at = styleElements.get(attribute(child(at, 'basedOn'), 'val') ?? '');
    }
    const style: Style = {
      chain,
      paragraph: mergeParagraph(...chain.map((el) => readParagraphProps(child(el, 'pPr')))),
      run: Object.assign({}, ...chain.map((el) => readRunProps(child(el, 'rPr')))) as RunProps,
    };
    resolvedStyles.set(id ?? '', style);
    return style;
  };

  // Lists
  interface Level {
    start: number;
    format: string;
    text: string;
    suffix: string;
    align: string;
    legal: boolean;
    pStyle?: string;
    restart?: number;
    paragraph: ParagraphProps;
    run: RunProps;
  }
  const readLevel = (el: Element): Level => ({
    start: number(child(el, 'start'), 'val', 1) ?? 1,
    format: attribute(child(el, 'numFmt'), 'val') ?? 'decimal',
    text: attribute(child(el, 'lvlText'), 'val') ?? '',
    suffix: attribute(child(el, 'suff'), 'val') ?? 'tab',
    align: attribute(child(el, 'lvlJc'), 'val') ?? 'left',
    legal: children(el, 'isLgl').some(isOn),
    pStyle: attribute(child(el, 'pStyle'), 'val'),
    restart: number(child(el, 'lvlRestart'), 'val', 1),
    paragraph: readParagraphProps(child(el, 'pPr')),
    run: readRunProps(child(el, 'rPr')),
  });
  const readLevels = (el: Element | undefined) =>
    new Map(children(el, 'lvl').map((lvl) => [number(lvl, 'ilvl', 1) ?? 0, readLevel(lvl)]));
  interface List {
    counterKey: string;
    levels: Map<number, Level>;
    restarts: Map<number, number>;
  }
  const lists = new Map<string, List | null>();
  const getList = (numId: string): List | null => {
    const known = lists.get(numId);
    if (known !== undefined) return known;
    lists.set(numId, null);
    const num = children(numbering.root, 'num').find((el) => attribute(el, 'numId') === numId);
    const abstractId = attribute(child(num, 'abstractNumId'), 'val');
    const abstract = children(numbering.root, 'abstractNum').find(
      (el) => attribute(el, 'abstractNumId') === abstractId
    );
    if (!num || !abstract) return null;
    const linkedStyle = attribute(child(abstract, 'numStyleLink'), 'val');
    const linked = linkedStyle ? getStyle(linkedStyle).paragraph.numId : undefined;
    const base = linked ? getList(linked) : null;
    const levels = new Map(base?.levels ?? readLevels(abstract));
    const restarts = new Map<number, number>();
    for (const override of children(num, 'lvlOverride')) {
      const level = number(override, 'ilvl', 1) ?? 0;
      for (const lvl of children(override, 'lvl')) levels.set(level, readLevel(lvl));
      const start = number(child(override, 'startOverride'), 'val', 1);
      if (start !== undefined) restarts.set(level, start);
    }
    const list = { counterKey: base?.counterKey ?? abstractId ?? numId, levels, restarts };
    lists.set(numId, list);
    return list;
  };
  const counters = new Map<string, (number | undefined)[]>();
  const nextLabel = (list: List, at: number): string => {
    const level = list.levels.get(at)!;
    const counts = counters.get(list.counterKey) ?? [];
    counters.set(list.counterKey, counts);
    const restart = list.restarts.get(at);
    if (restart !== undefined) {
      counts[at] = restart;
      list.restarts.delete(at);
    } else {
      counts[at] = (counts[at] ?? level.start - 1) + 1;
    }
    for (let deeper = at + 1; deeper < 9; deeper++) {
      const limit = list.levels.get(deeper)?.restart;
      if (limit === undefined || (limit !== 0 && at < limit)) counts[deeper] = undefined;
    }
    if (level.format === 'bullet') return level.text;
    return level.text.replace(/%([1-9])/g, (_, digit: string) => {
      const index = Number(digit) - 1;
      const shown = list.levels.get(index);
      return formatNumber(counts[index] ?? shown?.start ?? 1, level.legal ? 'decimal' : (shown?.format ?? 'decimal'));
    });
  };

  // Text
  interface Field {
    instruction: string;
    showsResult: boolean;
    pageField?: string;
    style?: RunStyle;
    /** Settings of a tick box or drop-down list. */
    form?: Element;
  }
  const fields: Field[] = [];
  const noteNumbers = { footnote: 0, endnote: 0 };
  let currentNote = '';

  const addText = (out: Inline[], raw: string, style: RunStyle) => addTextTo(doc, out, raw, style);

  const readPicture = (blip: Element | undefined, part: Part): Picture | undefined => {
    const rel = part.rels.get(attribute(blip, 'embed', 'r') ?? attribute(blip, 'id', 'r') ?? '');
    if (!rel || rel.external) return undefined;
    doc.pictures.add(rel.target);
    return { path: rel.target, crop: [0, 0, 0, 0], rotation: 0 };
  };

  const readShapeText = (
    shape: Element, part: Part, inherited: Inherited, width: number, height: number
  ): TextBox | undefined => {
    const content = descendants(shape, 'txbxContent')[0];
    const props = child(shape, 'spPr');
    const line = child(props, 'ln');
    // What the shape does not set itself comes from its style.
    const look = (from: Element | undefined, style: string) => {
      if (child(from, 'noFill')) return undefined;
      const own = drawingColor(child(from, 'solidFill') ?? child(from, 'gradFill') ?? child(from, 'pattFill'));
      const ref = child(shape, 'style', style);
      return own ?? (attribute(ref, 'idx', '') !== '0' ? drawingColor(ref) : undefined);
    };
    const fill = look(props, 'fillRef');
    const lineColor = look(line, 'lnRef');
    const frame = child(props, 'xfrm');
    const name = attribute(child(props, 'prstGeom'), 'prst', '') ?? (child(props, 'custGeom') ? 'custom' : 'rect');
    const short = Math.min(width, height);
    const paths = shapePaths(name, [short / (width || 1), short / (height || 1)], readAdjustments(child(props, 'prstGeom')));
    if (!content && ((!fill && !lineColor) || !paths)) return undefined;
    const body = child(shape, 'bodyPr');
    const turn = ((number(frame, 'rot', 1 / 60000, '') ?? 0) * Math.PI) / 180;
    const [flipX, flipY] = ['flipH', 'flipV'].map((flip) => /^(1|true)$/.test(attribute(frame, flip, '') ?? ''));
    const isLine = isOpenShape(name);
    const ends = ['headEnd', 'tailEnd'].map((end) => !/^(none)?$/.test(attribute(child(line, end), 'type', '') ?? ''));
    return {
      blocks: content
        ? readBlocks(content, part, {
            ...inherited, paper: fill,
            run: { ...inherited.run, ...(child(shape, 'style', 'fontRef') && { color: drawingColor(child(shape, 'style', 'fontRef')) }) },
          })
        : [],
      fill: isLine ? undefined : fill,
      line: lineColor
        ? { width: number(line, 'w', EMU, '') ?? 0.75, color: lineColor, style: attribute(child(line, 'prstDash'), 'val', '') ?? 'single', space: 0 }
        : undefined,
      outline:
        paths && (name !== 'rect' || turn !== 0)
          ? {
              paths: paths.map((path) =>
                path.map(([px, py]): Point => {
                  const [x, y] = [((flipX ? 1 - px : px) - 0.5) * width, ((flipY ? 1 - py : py) - 0.5) * height];
                  return [x * Math.cos(turn) - y * Math.sin(turn) + width / 2, x * Math.sin(turn) + y * Math.cos(turn) + height / 2];
                })
              ),
              closed: !isLine,
              arrows: [ends[0], ends[1]],
            }
          : undefined,
      inset: [
        number(body, 'lIns', EMU, '') ?? 7.2, number(body, 'tIns', EMU, '') ?? 3.6,
        number(body, 'rIns', EMU, '') ?? 7.2, number(body, 'bIns', EMU, '') ?? 3.6,
      ],
      fitsText: !!content && !!child(body, 'spAutoFit'),
      align: { ctr: 0.5, b: 1 }[attribute(body, 'anchor', '') ?? ''] ?? 0,
    };
  };

  /** Collects pictures and text boxes, also those inside groups, relative to the drawing's corner. */
  const readShapes = (
    el: Element, part: Part, inherited: Inherited, parts: Drawing['parts'],
    x: number, y: number, scaleX: number, scaleY: number, whole: Point = [0, 0]
  ) => {
    for (const shape of children(el)) {
      const props = child(shape, 'spPr') ?? child(shape, 'grpSpPr');
      const frame = child(props, 'xfrm');
      const [off, ext] = [child(frame, 'off'), child(frame, 'ext')];
      const left = x + (number(off, 'x', EMU, '') ?? 0) * scaleX;
      const top = y + (number(off, 'y', EMU, '') ?? 0) * scaleY;
      const width = (number(ext, 'cx', EMU, '') ?? whole[0]) * scaleX;
      const height = (number(ext, 'cy', EMU, '') ?? whole[1]) * scaleY;
      if (shape.localName === 'grpSp' || shape.localName === 'wgp') {
        const [inner, innerSize] = [child(frame, 'chOff'), child(frame, 'chExt')];
        const sx = width / (number(innerSize, 'cx', EMU, '') || width || 1);
        const sy = height / (number(innerSize, 'cy', EMU, '') || height || 1);
        const [cx, cy] = [number(inner, 'x', EMU, '') ?? 0, number(inner, 'y', EMU, '') ?? 0];
        readShapes(shape, part, inherited, parts, left - cx * sx, top - cy * sy, sx, sy);
      } else if (shape.localName === 'pic') {
        const picture = readPicture(descendants(shape, 'blip')[0], part);
        if (!picture) continue;
        const crop = descendants(shape, 'srcRect')[0];
        picture.crop = ['l', 't', 'r', 'b'].map((side) => number(crop, side, 1 / 100000, '') ?? 0) as Picture['crop'];
        picture.rotation = number(frame, 'rot', 1 / 60000, '') ?? 0;
        parts.push({ x: left, y: top, width, height, picture });
      } else if (shape.localName === 'wsp') {
        const box = readShapeText(shape, part, inherited, width, height);
        if (box) parts.push({ x: left, y: top, width, height, box });
        else doc.leftOut.drawings += 1;
      }
    }
  };

  const readDrawing = (el: Element, part: Part, inherited: Inherited): Drawing | undefined => {
    const holder = child(el, 'inline') ?? child(el, 'anchor');
    const data = child(holder, 'graphic', 'graphicData');
    if (!holder || !data) return undefined;
    const extent = child(holder, 'extent');
    const drawing: Drawing = {
      kind: 'drawing',
      width: number(extent, 'cx', EMU, '') ?? 0,
      height: number(extent, 'cy', EMU, '') ?? 0,
      parts: [],
    };
    readShapes(data, part, inherited, drawing.parts, 0, 0, 1, 1, [drawing.width, drawing.height]);
    // A drawing of a single thing fills the whole frame; its own offset is not always written.
    if (drawing.parts.length === 1) {
      Object.assign(drawing.parts[0], { x: 0, y: 0, width: drawing.width, height: drawing.height });
    }
    if (drawing.parts.length === 0) {
      const chart = charts.get(part.rels.get(attribute(descendants(data, 'chart')[0], 'id', 'r') ?? '')?.target ?? '');
      const look = { colors: readThemeColors(theme), names: { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }, theme: themePart };
      const drawn = chart?.root ? drawChart(doc, chart.root, chart, look, drawing.width, drawing.height) : undefined;
      if (drawn) drawing.parts = drawn;
      else {
        if (/\/(chart|diagram)/.test(attribute(data, 'uri', '') ?? '')) doc.leftOut.drawings += 1;
        return undefined;
      }
    }
    if (holder.localName === 'anchor') {
      const position = (name: string) => {
        const p = child(holder, name);
        return {
          from: attribute(p, 'relativeFrom', '') ?? '',
          offset: (Number.parseFloat(child(p, 'posOffset')?.textContent ?? '') || 0) * EMU,
          align: child(p, 'align')?.textContent?.trim() || undefined,
        };
      };
      const [h, v] = [position('positionH'), position('positionV')];
      const wrap = children(holder).find((c) => c.localName.startsWith('wrap'))?.localName ?? 'wrapNone';
      drawing.anchor = {
        xFrom: h.from, x: h.offset, xAlign: h.align,
        yFrom: v.from, y: v.offset, yAlign: v.align,
        wrap: wrap === 'wrapNone' ? 'none' : wrap === 'wrapTopAndBottom' ? 'topBottom' : 'beside',
        behind: /^(1|true)$/.test(attribute(holder, 'behindDoc', '') ?? ''),
        gap: ['distL', 'distT', 'distR', 'distB'].map((name) => number(holder, name, EMU, '') ?? 0) as [
          number, number, number, number,
        ],
      };
    }
    return drawing;
  };

  /** Older drawing markup, still used for horizontal lines and embedded objects. */
  const readOldDrawing = (el: Element, part: Part, inherited: Inherited): Inline | undefined => {
    const shape = children(el).find((c) => /^(shape|rect)$/.test(c.localName));
    if (!shape) return undefined;
    const css = new Map(
      (shape.getAttribute('style') ?? '').split(';').map((rule) => rule.split(':').map((s) => s.trim()) as [string, string])
    );
    const size = (name: string) => {
      const [, value, unit] = /^([\d.]+)(\w*)/.exec(css.get(name) ?? '') ?? [];
      return Number(value ?? 0) * ({ in: 72, cm: 28.35, mm: 2.835, px: 0.75 }[unit ?? ''] ?? 1);
    };
    if (/^t/.test(attribute(shape, 'hr', 'o') ?? '')) {
      return {
        kind: 'rule',
        height: size('height') || 1.5,
        color: color((shape.getAttribute('fillcolor') ?? '').replace('#', '').slice(0, 6)) ?? 'A0A0A0',
      };
    }
    const frame = { x: 0, y: 0, width: size('width'), height: size('height') };
    const picture = readPicture(child(shape, 'imagedata'), part);
    const box = picture ? undefined : readShapeText(shape, part, inherited, frame.width, frame.height);
    if (!picture && !box) {
      doc.leftOut.drawings += 1;
      return undefined;
    }
    return { kind: 'drawing', width: frame.width, height: frame.height, parts: [{ ...frame, picture, box }] };
  };

  const readRun = (run: Element, out: Inline[], part: Part, inherited: Inherited, link?: string) => {
    const props = child(run, 'rPr');
    const characterStyle = attribute(child(props, 'rStyle'), 'val');
    const style: RunStyle = {
      ...BASE_RUN,
      ...inherited.run,
      ...(characterStyle ? getStyle(characterStyle).run : {}),
      ...readRunProps(props),
    };
    if (!style.color && isDark(style.background ?? inherited.paper)) style.color = 'FFFFFF';
    const fieldLink = fields.map((f) => /^\s*HYPERLINK\s+(\\l\s+)?"([^"]+)"/i.exec(f.instruction)).find(Boolean);
    style.link = link ?? (fieldLink ? `${fieldLink[1] ? '#' : ''}${fieldLink[2]}` : undefined);

    for (const el of children(run)) {
      if (el.localName === 'fldChar') {
        const type = attribute(el, 'fldCharType');
        const field = fields[fields.length - 1];
        if (type === 'begin') {
          fields.push({ instruction: '', showsResult: false, form: child(el, 'ffData') });
        } else if (type === 'separate' && field) {
          field.pageField = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(field.instruction)?.[1].toUpperCase();
          field.showsResult = !field.pageField || part === main;
          field.style = style;
        } else if (type === 'end' && field) {
          const pageField =
            field.pageField ?? /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(field.instruction)?.[1].toUpperCase();
          if (pageField && part !== main && !(field.style ?? style).hidden) {
            const shown = field.style ?? style;
            doc.texts.push({ text: '0', style: shown });
            out.push({ kind: 'field', name: pageField, style: shown });
          }
          const tick = child(field.form, 'checkBox');
          const choice = child(field.form, 'ddList');
          if (tick) {
            const state = child(tick, 'checked') ?? child(tick, 'default');
            addText(out, state && isOn(state) ? '☒' : '☐', style);
          } else if (choice) {
            const chosen = number(child(choice, 'result') ?? child(choice, 'default'), 'val', 1) ?? 0;
            addText(out, attribute(children(choice, 'listEntry')[chosen], 'val') ?? '', style);
          }
          fields.pop();
        }
        continue;
      }
      if (el.localName === 'instrText') {
        if (fields.length > 0) fields[fields.length - 1].instruction += el.textContent ?? '';
        continue;
      }
      if (fields.some((field) => !field.showsResult)) continue;
      switch (el.localName) {
        case 't': addText(out, el.textContent ?? '', style); break;
        case 'tab': out.push({ kind: 'tab', style }); break;
        case 'ptab':
          out.push({ kind: 'tab', style, stop: (attribute(el, 'alignment') ?? 'left') as 'center' | 'right' | 'left' });
          break;
        case 'cr': out.push({ kind: 'break', to: 'line', style }); break;
        case 'br': {
          const type = attribute(el, 'type');
          out.push({ kind: 'break', to: type === 'page' || type === 'column' ? type : 'line', style });
          break;
        }
        case 'noBreakHyphen': addText(out, '\u2011', style); break;
        case 'sym': {
          const code = Number.parseInt(attribute(el, 'char') ?? '', 16);
          if (code) addText(out, readSymbols(String.fromCharCode(code), attribute(el, 'font') ?? ''), style);
          break;
        }
        case 'footnoteReference':
        case 'endnoteReference': {
          const kind = el.localName === 'footnoteReference' ? 'footnote' : 'endnote';
          if (/^(1|true|on)$/.test(attribute(el, 'customMarkFollows') ?? '')) break;
          noteNumbers[kind] += 1;
          const text = kind === 'footnote' ? String(noteNumbers[kind]) : formatNumber(noteNumbers[kind], 'lowerRoman');
          const id = `${kind}:${attribute(el, 'id')}`;
          noteTexts.set(id, text);
          const shown: RunStyle = { ...style, vertical: 'superscript' };
          doc.texts.push({ text, style: shown });
          out.push({ kind: 'note', id, text, style: shown });
          break;
        }
        case 'footnoteRef':
        case 'endnoteRef':
          addText(out, currentNote, { ...style, vertical: 'superscript' });
          break;
        default: readInline(el, out, part, inherited, link);
      }
    }
  };
  const noteTexts = new Map<string, string>();

  const readInline = (el: Element, out: Inline[], part: Part, inherited: Inherited, link?: string) => {
    switch (el.localName) {
      case 'r': readRun(el, out, part, inherited, link); break;
      case 'hyperlink': {
        const target = part.rels.get(attribute(el, 'id', 'r') ?? '')?.target;
        const anchor = attribute(el, 'anchor');
        for (const c of children(el)) readInline(c, out, part, inherited, target ?? (anchor && `#${anchor}`));
        break;
      }
      case 'fldSimple': {
        const name = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(attribute(el, 'instr') ?? '')?.[1].toUpperCase();
        if (name && part !== main) {
          const props = readRunProps(descendants(el, 'rPr')[0]);
          const style = { ...BASE_RUN, ...inherited.run, ...props };
          doc.texts.push({ text: '0', style });
          out.push({ kind: 'field', name, style });
        } else {
          for (const c of children(el)) readInline(c, out, part, inherited, link);
        }
        break;
      }
      case 'ins': case 'moveTo': case 'smartTag': case 'sdt': case 'sdtContent': case 'customXml': case 'dir': case 'bdo':
        for (const c of children(el)) readInline(c, out, part, inherited, link);
        break;
      case 'bookmarkStart': out.push({ kind: 'bookmark', name: attribute(el, 'name') ?? '' }); break;
      case 'oMath': case 'oMathPara': doc.leftOut.equations += Math.max(1, descendants(el, 'oMath').length); break;
      case 'AlternateContent': {
        // Newer drawings come with a picture of themselves for programs that cannot draw them.
        const fallback = child(el, 'Fallback');
        const hasPicture = fallback && descendants(fallback, 'blip').length > 0;
        for (const c of children(hasPicture ? fallback : (child(el, 'Choice') ?? fallback))) {
          readInline(c, out, part, inherited, link);
        }
        break;
      }
      case 'drawing': {
        const drawing = readDrawing(el, part, inherited);
        if (drawing) out.push(drawing);
        break;
      }
      case 'pict': case 'object': {
        const drawing = readOldDrawing(el, part, inherited);
        if (drawing) out.push(drawing);
        break;
      }
    }
  };

  const readParagraph = (el: Element, part: Part, inherited: Inherited): ParagraphBlock => {
    const props = child(el, 'pPr');
    const direct = readParagraphProps(props);
    const styleId = styleElements.has(direct.styleId ?? '') ? direct.styleId! : defaultParagraphStyle;
    const named = getStyle(styleId);
    const numId = direct.numId ?? named.paragraph.numId;
    const list = numId && numId !== '0' ? getList(numId) : null;
    let at = direct.level ?? (direct.numId ? 0 : named.paragraph.level) ?? 0;
    if (!direct.numId) {
      for (const [index, level] of list?.levels ?? []) if (level.pStyle === styleId) at = index;
    }
    const level = list?.levels.get(at);
    const listIndent = level?.paragraph ?? {};
    const style: ParagraphStyle = {
      ...BASE_PARAGRAPH,
      ...(direct.numId
        ? mergeParagraph(inherited.paragraph, named.paragraph, listIndent, direct)
        : mergeParagraph(inherited.paragraph, listIndent, named.paragraph, direct)),
      styleId,
    } as ParagraphStyle;
    style.tabs = style.tabs.filter((tab) => tab.align !== 'clear' && tab.align !== 'bar');
    const run: RunProps = { ...inherited.run, ...named.run };
    // Older Word versions put page numbers in a frame at one side of the header or footer.
    const frame = child(el, 'pPr', 'framePr');
    const side = attribute(frame, 'xAlign');
    if (frame && !attribute(frame, 'w') && (side === 'right' || side === 'center') && /^(hdr|ftr)$/.test(part.root?.localName ?? '')) {
      Object.assign(style, { align: side, overlay: true });
    }
    const paper = style.background ?? inherited.paper;
    const mark: RunStyle = { ...BASE_RUN, ...run, ...readRunProps(child(props, 'rPr')) };
    if (!mark.color && isDark(paper)) mark.color = 'FFFFFF';
    const block: ParagraphBlock = { kind: 'paragraph', style, inlines: [], mark };
    if (list && level) {
      const raw = nextLabel(list, at);
      const labelStyle: RunStyle = { ...mark, underline: false, strike: false, background: undefined, ...level.run };
      labelStyle.vertical = level.run.vertical;
      const text = readSymbols(raw, labelStyle.font).normalize('NFC');
      if (/^(symbol|wingdings|webdings)/i.test(labelStyle.font)) labelStyle.font = mark.font;
      doc.texts.push({ text, style: labelStyle });
      if (text && !labelStyle.hidden) block.label = { text, style: labelStyle, suffix: level.suffix, align: level.align };
    }
    for (const c of children(el)) readInline(c, block.inlines, part, { paragraph: inherited.paragraph, run, paper });
    return block;
  };

  // Tables
  const readTable = (el: Element, part: Part, inherited: Inherited): TableBlock => {
    const props = child(el, 'tblPr');
    const { chain } = getStyle(attribute(child(props, 'tblStyle'), 'val') ?? defaultTableStyle);
    const propChain = [...chain.map((style) => child(style, 'tblPr')), props];
    const last = <T>(pick: (from: Element | undefined) => T | undefined): T | undefined =>
      propChain.map(pick).reduce((found, next) => next ?? found, undefined);
    const tableBorders: Borders = Object.assign({}, ...propChain.map((p) => readBorders(child(p, 'tblBorders'))));
    const readMargins = (from: Element | undefined): Partial<Cell['margins']> => {
      const margins: Partial<Cell['margins']> = {};
      for (const side of children(from)) {
        const name = ({ start: 'left', end: 'right' }[side.localName] ?? side.localName) as keyof Cell['margins'];
        assign(margins, name, number(side, 'w', TWIP));
      }
      return margins;
    };
    const tableMargins = Object.assign(
      { top: 0, bottom: 0, left: 5.4, right: 5.4 },
      ...propChain.map((p) => readMargins(child(p, 'tblCellMar')))
    ) as Cell['margins'];

    // Which parts of the table style apply: heading row, first column, stripes and so on.
    const look = child(props, 'tblLook');
    const lookBits = Number.parseInt(attribute(look, 'val') ?? '0', 16);
    const uses = (name: string, bit: number) =>
      attribute(look, name) ? /^(1|true|on)$/.test(attribute(look, name)!) : (lookBits & bit) !== 0;
    const bandSize = last((p) => number(child(p, 'tblStyleRowBandSize'), 'val', 1)) || 1;
    const conditional = (type: string) =>
      chain.flatMap((style) => children(style, 'tblStylePr').filter((c) => attribute(c, 'type') === type));

    const flatten = (parent: Element, name: string): Element[] =>
      children(parent).flatMap((c) =>
        c.localName === name
          ? [c]
          : /^(sdt|sdtContent|customXml|ins)$/.test(c.localName)
            ? flatten(c, name)
            : []
      );
    const rowElements = flatten(el, 'tr');
    const columns = children(child(el, 'tblGrid'), 'gridCol').map((col) => number(col, 'w', TWIP) ?? 0);
    const width = last((p) => child(p, 'tblW'));

    const rows = rowElements.map((row, r) => {
      const rowProps = child(row, 'trPr');
      const cellElements = flatten(row, 'tc');
      const cells = cellElements.map((tc, c): Cell => {
        const cellProps = child(tc, 'tcPr');
        const [isFirstRow, isLastRow] = [r === 0 && uses('firstRow', 0x20), r === rowElements.length - 1 && uses('lastRow', 0x40)];
        const [isFirstColumn, isLastColumn] = [c === 0 && uses('firstColumn', 0x80), c === cellElements.length - 1 && uses('lastColumn', 0x100)];
        const stripe = Math.floor((r - (uses('firstRow', 0x20) ? 1 : 0)) / bandSize) % 2;
        const formats = [
          ...conditional('wholeTable'),
          ...(uses('noHBand', 0x200) || isFirstRow || isLastRow ? [] : conditional(stripe === 0 ? 'band1Horz' : 'band2Horz')),
          ...(isFirstColumn ? conditional('firstCol') : []),
          ...(isLastColumn ? conditional('lastCol') : []),
          ...(isFirstRow ? conditional('firstRow') : []),
          ...(isLastRow ? conditional('lastRow') : []),
        ];
        const styled = [...chain, ...formats];
        const cellChain = [...styled.map((s) => child(s, 'tcPr')), cellProps];
        const background = cellChain
          .map((p) => child(p, 'shd'))
          .reduce<string | undefined>((found, shd) => (shd ? readShading(shd) : found), undefined);
        const cellInherited: Inherited = {
          paper: background ?? inherited.paper,
          paragraph: mergeParagraph(inherited.paragraph, ...styled.map((s) => readParagraphProps(child(s, 'pPr')))),
          run: Object.assign({}, inherited.run, ...styled.map((s) => readRunProps(child(s, 'rPr')))) as RunProps,
        };
        // Inside borders become this cell's own left/right/top/bottom where it is not on the edge.
        const place = (borders: Borders, own: boolean): Borders => {
          const placed: Borders = {};
          const isEdge = {
            top: own || r === 0, bottom: own || r === rowElements.length - 1,
            left: own || c === 0, right: own || c === cellElements.length - 1,
          };
          for (const side of ['top', 'bottom', 'left', 'right'] as const) {
            const inside = side === 'top' || side === 'bottom' ? borders.insideH : borders.insideV;
            const border = isEdge[side] ? borders[side] : inside;
            if (border !== undefined) placed[side] = border;
          }
          return placed;
        };
        const merge = child(cellProps, 'vMerge');
        const cellWidth = child(cellProps, 'tcW');
        return {
          blocks: readBlocks(tc, part, cellInherited),
          span: number(child(cellProps, 'gridSpan'), 'val', 1) || 1,
          merge: merge ? (attribute(merge, 'val') === 'restart' ? 'start' : 'continue') : undefined,
          width: attribute(cellWidth, 'type') === 'dxa' || !attribute(cellWidth, 'type') ? number(cellWidth, 'w', TWIP) : undefined,
          background,
          borders: Object.assign(
            place(tableBorders, false),
            ...formats.map((f) => place(readBorders(child(f, 'tblPr', 'tblBorders')), false)),
            ...formats.map((f) => place(readBorders(child(f, 'tcPr', 'tcBorders')), true)),
            readBorders(child(cellProps, 'tcBorders'))
          ) as Borders,
          margins: { ...tableMargins, ...readMargins(child(cellProps, 'tcMar')) },
          turned: { btLr: 'up' as const, tbRl: 'down' as const }[attribute(child(cellProps, 'textDirection'), 'val') ?? ''],
          align: attribute(cellChain.map((p) => child(p, 'vAlign')).reduce((a, b) => b ?? a, undefined), 'val') ?? 'top',
        };
      });
      const height = child(rowProps, 'trHeight');
      return {
        cells,
        skip: number(child(rowProps, 'gridBefore'), 'val', 1) ?? 0,
        height: number(height, 'val', TWIP) ?? 0,
        heightRule: attribute(height, 'hRule') ?? 'atLeast',
        cantSplit: children(rowProps, 'cantSplit').some(isOn),
        header: children(rowProps, 'tblHeader').some(isOn),
      };
    });

    return {
      kind: 'table',
      columns,
      width: width && { value: number(width, 'w', 1) ?? 0, type: attribute(width, 'type') ?? 'dxa' },
      fixed: attribute(last((p) => child(p, 'tblLayout')), 'type') === 'fixed',
      align: { start: 'left', end: 'right' }[attribute(last((p) => child(p, 'jc')), 'val') ?? ''] ?? attribute(last((p) => child(p, 'jc')), 'val') ?? 'left',
      indent: number(last((p) => child(p, 'tblInd')), 'w', TWIP) ?? 0,
      rows: rows.filter((row) => row.cells.length > 0),
    };
  };

  const edgeParts = new Map<string, Part>();
  for (const { target } of main.rels.values()) {
    if (/(header|footer)\d*\.xml$/.test(target)) edgeParts.set(target, await loadPart(target));
  }

  const readSection = (el: Element | undefined): Section => {
    const [size, margin, cols, pages] = ['pgSz', 'pgMar', 'cols', 'pgNumType'].map((name) => child(el, name));
    const readEdges = (tag: string) => {
      const edges: Record<string, Block[]> = {};
      for (const ref of children(el, tag)) {
        const part = edgeParts.get(main.rels.get(attribute(ref, 'id', 'r') ?? '')?.target ?? '');
        if (part?.root) {
          edges[attribute(ref, 'type') ?? 'default'] = readBlocks(part.root, part, rootInherited);
        }
      }
      return edges;
    };
    return {
      kind: 'section',
      type: attribute(child(el, 'type'), 'val') ?? 'nextPage',
      width: number(size, 'w', TWIP) || 612,
      height: number(size, 'h', TWIP) || 792,
      margins: {
        top: number(margin, 'top', TWIP) ?? 72,
        bottom: number(margin, 'bottom', TWIP) ?? 72,
        left: (number(margin, 'left', TWIP) ?? 72) + (number(margin, 'gutter', TWIP) ?? 0),
        right: number(margin, 'right', TWIP) ?? 72,
        header: number(margin, 'header', TWIP) ?? 36,
        footer: number(margin, 'footer', TWIP) ?? 36,
      },
      columns: Math.max(1, number(cols, 'num', 1) ?? 1),
      columnGap: number(cols, 'space', TWIP) ?? 36,
      firstPageNumber: number(pages, 'start', 1),
      numberFormat: attribute(pages, 'fmt') ?? 'decimal',
      titlePage: children(el, 'titlePg').some(isOn),
      frame: {
        borders: readBorders(child(el, 'pgBorders')),
        fromPage: attribute(child(el, 'pgBorders'), 'offsetFrom') === 'page',
        pages: attribute(child(el, 'pgBorders'), 'display') ?? 'allPages',
      },
      headers: readEdges('headerReference'),
      footers: readEdges('footerReference'),
    };
  };

  const readBlocks = (parent: Element, part: Part, inherited: Inherited): Block[] => {
    const blocks: Block[] = [];
    for (const el of children(parent)) {
      switch (el.localName) {
        case 'p': {
          blocks.push(readParagraph(el, part, inherited));
          const section = child(el, 'pPr', 'sectPr');
          if (section && part === main) blocks.push(readSection(section));
          break;
        }
        case 'tbl': blocks.push(readTable(el, part, inherited)); break;
        case 'sdt': case 'sdtContent': case 'customXml': case 'ins': case 'moveTo':
          blocks.push(...readBlocks(el, part, inherited));
          break;
        case 'oMathPara': case 'oMath': doc.leftOut.equations += Math.max(1, descendants(el, 'oMath').length); break;
        case 'sectPr': if (part === main) blocks.push(readSection(el)); break;
      }
    }
    return blocks;
  };
  const rootInherited: Inherited = { paragraph: defaultParagraph, run: defaultRun };

  const body = child(main.root, 'body');
  if (!body) throw new FileError(t('The Word file has no document text.'));
  doc.blocks = readBlocks(body, main, rootInherited);
  if (doc.blocks[doc.blocks.length - 1]?.kind !== 'section') doc.blocks.push(readSection(undefined));

  for (const [part, tag] of [[footnotes, 'footnote'], [endnotes, 'endnote']] as const) {
    for (const note of children(part.root, tag)) {
      const id = `${tag}:${attribute(note, 'id')}`;
      if (!noteTexts.has(id)) continue;
      currentNote = noteTexts.get(id)!;
      const blocks = readBlocks(note, part, rootInherited);
      if (tag === 'footnote') doc.notes.set(id, blocks);
      else doc.endnotes.push(...blocks);
    }
  }
  return doc;
}
