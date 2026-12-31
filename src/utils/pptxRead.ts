import type JSZip from 'jszip';
import {
  BASE_PARAGRAPH, BASE_RUN, type Block, type Border, type Borders, type Cell, type Drawing, type Gradient,
  type Inline, type ParagraphBlock, type ParagraphStyle, type Part, type RunStyle, type TableBlock, type TextBox,
  type WordDocument, addTextTo, attribute, child, children, descendants, formatNumber, readAdjustments, readPart, readSymbols,
} from './docxRead';
import { AppError, FileError } from './errorText';
import { t } from './i18n';
import { chartTitle, drawChart, readChartPoints, seriesName } from './officeChart';
import { type Fill, type Look, OFFICE_COLORS, PT, flag, mix, num, readColor, readFill, readThemeColors, readThemeStyle, value } from './officeLook';
import { type Point, around, curve, isOpenShape, shapePaths, textMargins } from './officeShapes';

// Reads a PowerPoint (.pptx) file into the same structure as a Word file: every slide is a page with
// one drawing on it, which holds the shapes of the slide in order. docxToPdf.ts draws the pages.

// ---------------------------------------------------------------- Places

/** Where a shape is, before it is turned around its middle. */
interface Frame {
  cx: number;
  cy: number;
  width: number;
  height: number;
  turn: number;
  flipX: boolean;
  flipY: boolean;
}

function readFrame(xfrm: Element | undefined): Frame | undefined {
  const [off, ext] = [child(xfrm, 'off'), child(xfrm, 'ext')];
  if (!off || !ext) return undefined;
  const [width, height] = [num(ext, 'cx', PT) ?? 0, num(ext, 'cy', PT) ?? 0];
  return {
    cx: (num(off, 'x', PT) ?? 0) + width / 2, cy: (num(off, 'y', PT) ?? 0) + height / 2, width, height,
    turn: num(xfrm, 'rot', 1 / 60000) ?? 0, flipX: flag(xfrm, 'flipH'), flipY: flag(xfrm, 'flipV'),
  };
}

const boxAt = (x: number, y: number, width: number, height: number): Frame => ({
  cx: x + width / 2, cy: y + height / 2, width, height, turn: 0, flipX: false, flipY: false,
});

/** A mirrored shape mirrors its colours too. */
const turnGradient = ({ stops, angle, center: [x, y] = [0.5, 0.5] }: Gradient, { flipX, flipY }: Frame): Gradient => ({
  stops, center: [flipX ? 1 - x : x, flipY ? 1 - y : y], angle: angle === undefined ? undefined : (flipX ? 180 - angle : angle) * (flipY ? -1 : 1),
});

/** Turns places inside a group into places on the slide. */
function readGroup(xfrm: Element | undefined): ((frame: Frame) => Frame) | undefined {
  const group = readFrame(xfrm);
  const [off, ext] = [child(xfrm, 'chOff'), child(xfrm, 'chExt')];
  if (!group || !off || !ext) return undefined;
  const [w, h] = [num(ext, 'cx', PT) || group.width || 1, num(ext, 'cy', PT) || group.height || 1];
  const [x, y] = [(num(off, 'x', PT) ?? 0) + w / 2, (num(off, 'y', PT) ?? 0) + h / 2];
  const [scaleX, scaleY] = [group.width / w || 1, group.height / h || 1];
  const [cos, sin] = [Math.cos((group.turn * Math.PI) / 180), Math.sin((group.turn * Math.PI) / 180)];
  return (frame) => {
    const dx = (frame.cx - x) * scaleX * (group.flipX ? -1 : 1);
    const dy = (frame.cy - y) * scaleY * (group.flipY ? -1 : 1);
    const isSideways = Math.abs(Math.sin((frame.turn * Math.PI) / 180)) > 0.71;
    return {
      cx: group.cx + dx * cos - dy * sin,
      cy: group.cy + dx * sin + dy * cos,
      width: frame.width * (isSideways ? scaleY : scaleX),
      height: frame.height * (isSideways ? scaleX : scaleY),
      turn: (group.flipX !== group.flipY ? -frame.turn : frame.turn) + group.turn,
      flipX: frame.flipX !== group.flipX,
      flipY: frame.flipY !== group.flipY,
    };
  };
}

/** A shape drawn by hand: its lines as corners in a frame of 1 by 1. */
function readCustomShape(geometry: Element, frame: Frame): { paths: Point[][]; closed: boolean; filled: boolean; hasHoles: boolean } | undefined {
  const paths: Point[][] = [];
  let closed = true;
  let filled = false;
  for (const path of children(child(geometry, 'pathLst'), 'path')) {
    const [w, h] = [num(path, 'w') || frame.width / PT || 1, num(path, 'h') || frame.height / PT || 1];
    if (value(path, 'fill') !== 'none') filled = true;
    let current: Point[] = [];
    let isOpen = false;
    const finish = () => {
      if (current.length > 1) {
        paths.push(current);
        if (isOpen) closed = false;
      }
      current = [];
    };
    for (const step of children(path)) {
      const points = children(step, 'pt').map((pt): Point => [(num(pt, 'x') ?? Number.NaN) / w, (num(pt, 'y') ?? Number.NaN) / h]);
      const last = current[current.length - 1] ?? [0, 0];
      switch (step.localName) {
        case 'moveTo': finish(); current = [...points]; isOpen = true; break;
        case 'lnTo': current.push(...points); break;
        case 'cubicBezTo': if (points.length === 3) current.push(...curve(last, points[0], points[1], points[2])); break;
        case 'quadBezTo':
          if (points.length === 2) {
            const [[x, y], end] = points;
            const pull = ([a, b]: Point): Point => [a + ((x - a) * 2) / 3, b + ((y - b) * 2) / 3];
            current.push(...curve(last, pull(last), pull(end), end));
          }
          break;
        case 'arcTo': {
          const [rx, ry] = [(num(step, 'wR') ?? Number.NaN) / w, (num(step, 'hR') ?? Number.NaN) / h];
          const [from, sweep] = [num(step, 'stAng', 1 / 60000) ?? Number.NaN, num(step, 'swAng', 1 / 60000) ?? Number.NaN];
          const angle = (from * Math.PI) / 180;
          current.push(...around(from, from + sweep, last[0] - rx * Math.cos(angle), last[1] - ry * Math.sin(angle), rx, ry));
          break;
        }
        case 'close': isOpen = false; break;
      }
    }
    finish();
  }
  // shortcut: positions given as formulas are not worked out; such shapes are drawn as a box
  const isReadable = paths.length > 0 && paths.every((path) => path.every(([x, y]) => Number.isFinite(x) && Number.isFinite(y)));
  return isReadable ? { paths, closed, filled, hasHoles: children(child(geometry, 'pathLst'), 'path').length === 1 } : undefined;
}

// ---------------------------------------------------------------- Built-in table styles

const MEDIUM_STYLES: Record<string, string> = {
  '073A0DAA-6AF3-43AB-8588-CEC1D06C72B9': 'dk1', '5C22544A-7EE6-4342-B048-85BDC9FD1C3A': 'accent1',
  '21E4AEA4-8DFA-4A89-87EB-49C32662AFE0': 'accent2', 'F5AB1C69-6EDB-4FF4-983F-18BD219EF322': 'accent3',
  '00A15C55-8517-42AA-B614-E9B94910E393': 'accent4', '7DF18680-E054-41AD-8BC1-D1AEF772440D': 'accent5',
  '93296810-A885-4BE3-A3E7-6D5BEEA58F35': 'accent6',
};
const EDGES = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'] as const;
/** PowerPoint does not write its own table styles into every file. */
function builtInTableStyle(id: string): Element | undefined {
  const accent = MEDIUM_STYLES[id];
  const line = (edge: string, width: number, color: string) =>
    `<${edge}><ln w="${width}"><solidFill><schemeClr val="${color}"/></solidFill></ln></${edge}>`;
  const fill = (color: string, tint = '') => `<fill><solidFill><schemeClr val="${color}">${tint}</schemeClr></solidFill></fill>`;
  const text = (color: string, bold = '') => `<tcTxStyle ${bold}><schemeClr val="${color}"/></tcTxStyle>`;
  const strong = (tag: string, border = '') =>
    `<${tag}>${text('lt1', 'b="on"')}<tcStyle><tcBdr>${border}</tcBdr>${fill(accent)}</tcStyle></${tag}>`;
  const xml = accent
    ? `<wholeTbl>${text('dk1')}<tcStyle><tcBdr>${EDGES.map((edge) => line(edge, 12700, 'lt1')).join('')}</tcBdr>${fill(accent, '<tint val="20000"/>')}</tcStyle></wholeTbl>` +
      ['band1H', 'band1V'].map((tag) => `<${tag}><tcStyle>${fill(accent, '<tint val="40000"/>')}</tcStyle></${tag}>`).join('') +
      strong('lastCol') + strong('firstCol') + strong('lastRow', line('top', 38100, 'lt1')) + strong('firstRow', line('bottom', 38100, 'lt1'))
    : id === '5940675A-B579-460E-94D1-54222C63F5DA'
      ? `<wholeTbl><tcStyle><tcBdr>${EDGES.map((edge) => line(edge, 12700, 'tx1')).join('')}</tcBdr></tcStyle></wholeTbl>`
      : '';
  return xml ? new DOMParser().parseFromString(`<tblStyle>${xml}</tblStyle>`, 'text/xml').documentElement : undefined;
}

// ---------------------------------------------------------------- Reading

type Parts = Drawing['parts'];
/** Everything of a slide that says how its text and shapes look. */
interface Slide {
  part: Part;
  look: Look;
  number: number;
  layout: Part;
  master: Part;
  /** The colour of the slide itself. */
  paper: string;
}
/** Settings of a text level: paragraph settings first, then those of its letters. */
type Levels = (Element | undefined)[];

export interface SlideShow {
  doc: WordDocument;
  slideCount: number;
  hidden: number;
  /** Shapes whose outline is not known here, drawn as a plain box. */
  simplified: number;
  previewText: string;
}

/** Reads all slides. A `plain` one has only the text and tables, dark on white. */
export async function readSlides(zip: JSZip, plain = false, onProgress?: (pct: number, msg: string) => void): Promise<SlideShow> {
  const main = await readPart(zip, 'ppt/presentation.xml');
  if (!main.root) throw new FileError(t('Invalid .pptx archive: missing ppt/presentation.xml.'));

  const listed = children(child(main.root, 'sldIdLst'), 'sldId').map((el) => main.rels.get(attribute(el, 'id', 'r') ?? '')?.target ?? '');
  const inFile = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => Number.parseInt(a.replace(/\D+/g, ''), 10) - Number.parseInt(b.replace(/\D+/g, ''), 10));
  const found = [...new Set(listed)].filter((path) => zip.file(path));
  const slidePaths = found.length > 0 ? found : inFile;
  if (slidePaths.length === 0) throw new AppError(t('No slides were found inside this PowerPoint (.pptx) file.'));

  const size = child(main.root, 'sldSz');
  const pageWidth = Math.max(72, num(size, 'cx', PT) || 960);
  const pageHeight = Math.max(72, num(size, 'cy', PT) || 540);
  const doc: WordDocument = {
    blocks: [], notes: new Map(), endnotes: [], texts: [], pictures: new Set(), embeddedFonts: new Map(), fontKinds: new Map(),
    tabWidth: 72, compatibility: 15, evenAndOdd: false, leftOut: { equations: 0, drawings: 0 }, isSlides: true,
  };
  const show: SlideShow = { doc, slideCount: slidePaths.length, hidden: 0, simplified: 0, previewText: '' };
  const snippets: string[] = [];

  const shared = new Map<string, Promise<Part>>();
  const readShared = (path = ''): Promise<Part> => {
    if (!shared.has(path)) shared.set(path, path ? readPart(zip, path) : Promise.resolve({ root: null, rels: new Map() }));
    return shared.get(path)!;
  };
  const related = (part: Part, folder: string) => [...part.rels.values()].find((rel) => !rel.external && rel.target.includes(`/${folder}/`))?.target;
  const mainPart = (name: RegExp) => [...main.rels.values()].find((rel) => name.test(rel.target))?.target;
  const tableStyles = (await readShared(mainPart(/tableStyles\.xml$/))).root;

  // ---- Text

  const fontName = (name: string | undefined, look: Look): string | undefined => {
    const themed = /^\+(mj|mn)-/.exec(name ?? '')?.[1];
    if (!themed) return name;
    const fonts = look.theme.root && descendants(look.theme.root, themed === 'mj' ? 'majorFont' : 'minorFont')[0];
    return value(child(fonts, 'latin'), 'typeface') ?? 'Calibri';
  };

  const applyRun = (style: RunStyle, el: Element | undefined, look: Look, part: Part): RunStyle => {
    if (!el) return style;
    const next = { ...style };
    const set = <K extends keyof RunStyle>(key: K, val: RunStyle[K] | undefined) => {
      if (val !== undefined) next[key] = val;
    };
    const has = (name: string) => el.getAttribute(name) !== null && el.getAttribute(name) !== '';
    set('size', num(el, 'sz', 1 / 100));
    if (has('b')) next.bold = flag(el, 'b');
    if (has('i')) next.italic = flag(el, 'i');
    if (has('u')) next.underline = value(el, 'u') !== 'none';
    if (has('strike')) next.strike = value(el, 'strike') !== 'noStrike';
    if (has('cap')) [next.caps, next.smallCaps] = [value(el, 'cap') === 'all', value(el, 'cap') === 'small'];
    set('spacing', num(el, 'spc', 1 / 100));
    const shift = num(el, 'baseline');
    if (shift !== undefined) next.vertical = shift > 0 ? 'superscript' : shift < 0 ? 'subscript' : undefined;
    set('font', fontName(value(child(el, 'latin'), 'typeface'), look));
    const symbols = value(child(el, 'sym'), 'typeface');
    if (symbols && !child(el, 'latin') && /^(symbol|wingdings|webdings)/i.test(symbols)) next.font = symbols;
    if (!plain) {
      const fill = readFill(el, look, part);
      if (fill) next.color = fill.color;
      set('background', readColor(child(el, 'highlight'), look)?.color);
    }
    const target = part.rels.get(attribute(child(el, 'hlinkClick'), 'id', 'r') ?? '');
    if (target?.external) {
      next.link = target.target;
      next.underline = true;
      if (!plain && !child(el, 'solidFill')) next.color = look.colors[look.names.hlink ?? 'hlink'] ?? OFFICE_COLORS.hlink;
    }
    return next;
  };

  const levelOf = (list: Element | undefined, level: number) => child(list, `lvl${level + 1}pPr`) ?? (level === 0 ? child(list, 'defPPr') : undefined);

  interface TextSetup {
    /** Lists of text levels, the most general first. */
    lists: Levels;
    slide: Slide;
    part: Part;
    look: Look;
    color?: string;
    font?: string;
    /** Settings that a table style gives its letters. */
    run?: Partial<RunStyle>;
    fontScale?: number;
    lessSpacing?: number;
  }

  const readParagraphs = (body: Element | undefined, setup: TextSetup): ParagraphBlock[] => {
    const { slide, part, look, lists, fontScale = 1, lessSpacing = 0 } = setup;
    const counters = new Map<number, { type: string; count: number }>();
    const paragraphs = children(body, 'p').map((el, index): ParagraphBlock => {
      const own = child(el, 'pPr');
      const level = Math.min(8, num(own, 'lvl') ?? 0);
      const sources = [...lists.map((list) => levelOf(list, level)), own].filter((source) => source !== undefined);
      /** The value set closest to the paragraph itself. */
      const last = <T,>(read: (el: Element) => T | undefined): T | undefined =>
        sources.reduce<T | undefined>((found, source) => read(source) ?? found, undefined);

      let base: RunStyle = { ...BASE_RUN, font: fontName('+mn-lt', look)!, size: 18 };
      if (!plain) base.color = look.colors[look.names.tx1 ?? 'dk1'] ?? '000000';
      lists.forEach((list, i) => {
        base = applyRun(base, child(levelOf(list, level), 'defRPr'), look, part);
        // The shape's own style comes after the settings of the whole presentation.
        if (i === 0) base = { ...base, ...setup.run, ...(setup.color && !plain && { color: setup.color }), ...(setup.font && { font: setup.font }) };
      });
      const finish = (style: RunStyle): RunStyle => ({ ...style, size: Math.max(1, style.size * fontScale) });

      const inlines: Inline[] = [];
      let firstStyle: RunStyle | undefined;
      const addRun = (run: Element) => {
        if (run.localName === 'AlternateContent') {
          children(child(run, 'Fallback') ?? child(run, 'Choice')).forEach(addRun);
          return;
        }
        if (run.localName === 'm' && run.namespaceURI?.includes('drawing')) {
          doc.leftOut.equations += 1;
          return;
        }
        if (!/^(r|fld|br)$/.test(run.localName)) return;
        const style = finish(applyRun(base, child(run, 'rPr'), look, part));
        if (run.localName === 'br') {
          inlines.push({ kind: 'break', to: 'line', style });
          return;
        }
        const text = value(run, 'type') === 'slidenum' ? String(slide.number) : (child(run, 't')?.textContent ?? '');
        if (text) firstStyle ??= style;
        // Some programs write a line break inside the text itself.
        text.split(/[\v\n]|_x000B_/).forEach((line, i) => {
          if (i > 0) inlines.push({ kind: 'break', to: 'line', style });
          addTextTo(doc, inlines, line, style);
        });
      };
      children(el).forEach(addRun);
      const mark = firstStyle ?? finish(applyRun(base, child(el, 'endParaRPr'), look, part));

      const spacing = (name: string): { points?: number; share?: number } | undefined =>
        last((source) => {
          const found = child(source, name);
          const [points, share] = [num(child(found, 'spcPts'), 'val', 1 / 100), num(child(found, 'spcPct'), 'val', 1 / 100000)];
          return points !== undefined || share !== undefined ? { points, share } : undefined;
        });
      const gap = (name: string) => {
        const found = spacing(name);
        return found?.points !== undefined ? found.points * fontScale : (found?.share ?? 0) * mark.size * 1.2;
      };
      const line = spacing('lnSpc');
      const left = last((source) => num(source, 'marL', PT)) ?? 0;
      const first = last((source) => num(source, 'indent', PT)) ?? 0;
      const style: ParagraphStyle = {
        ...BASE_PARAGRAPH,
        align: { ctr: 'center', r: 'right', just: 'both', dist: 'both', justLow: 'both' }[last((source) => value(source, 'algn')) ?? ''] ?? 'left',
        left, first: Math.max(-left, first), right: last((source) => num(source, 'marR', PT)) ?? 0,
        before: index === 0 ? 0 : gap('spcBef'), after: gap('spcAft'),
        // A name of its own: slides put the extra space of a line above it, not below.
        line: line?.points !== undefined ? line.points * fontScale : Math.max(0.1, (line?.share ?? 1) - lessSpacing),
        lineRule: line?.points !== undefined ? 'exact' : 'above',
        tabs: (last((source) => (child(source, 'tabLst') ? children(child(source, 'tabLst'), 'tab') : undefined)) ?? []).map((tab) => ({
          position: num(tab, 'pos', PT) ?? 0,
          align: { ctr: 'center', r: 'right', dec: 'decimal' }[value(tab, 'algn') ?? ''] ?? 'left',
        })),
      };

      const bullet = last((source) => children(source).find((c) => /^bu(None|Char|AutoNum|Blip)$/.test(c.localName)));
      const isEmpty = inlines.every((inline) => inline.kind === 'break');
      let label: ParagraphBlock['label'];
      for (const deeper of [...counters.keys()]) if (deeper > level) counters.delete(deeper);
      if (bullet?.localName !== 'buAutoNum') counters.delete(level);
      if (bullet && bullet.localName !== 'buNone' && !isEmpty) {
        const bulletFont = last((source) => {
          const found = children(source).find((c) => /^buFont(Tx)?$/.test(c.localName));
          return found && (found.localName === 'buFont' ? value(found, 'typeface') : '');
        });
        const color = last((source) => {
          const found = children(source).find((c) => /^buClr(Tx)?$/.test(c.localName));
          return found && (found.localName === 'buClr' ? readColor(found, look)?.color : '');
        });
        const share = last((source) => num(child(source, 'buSzPct'), 'val', 1 / 100000));
        const points = last((source) => num(child(source, 'buSzPts'), 'val', 1 / 100));
        const labelStyle: RunStyle = {
          ...mark, underline: false, strike: false, background: undefined, link: undefined, vertical: undefined, spacing: 0,
          font: fontName(bulletFont || undefined, look) ?? mark.font,
          color: plain ? undefined : color || mark.color,
          size: points ? points * fontScale : mark.size * (share ?? 1),
        };
        let text = '•';
        if (bullet.localName === 'buAutoNum') {
          const type = value(bullet, 'type') ?? 'arabicPeriod';
          const before = counters.get(level);
          const count = before?.type === type ? before.count + 1 : (num(bullet, 'startAt') ?? 1);
          counters.set(level, { type, count });
          const kind = { alphaLc: 'lowerLetter', alphaUc: 'upperLetter', romanLc: 'lowerRoman', romanUc: 'upperRoman' }[/^(alpha|roman)(Lc|Uc)/.exec(type)?.[0] ?? ''];
          text = formatNumber(count, kind ?? 'decimal');
          text = type.endsWith('ParenBoth') ? `(${text})` : type.endsWith('ParenR') ? `${text})` : type.endsWith('Plain') ? text : `${text}.`;
          labelStyle.font = mark.font;
        } else if (bullet.localName === 'buChar') {
          text = readSymbols(value(bullet, 'char') ?? '•', labelStyle.font);
          if (/^(symbol|wingdings|webdings)/i.test(labelStyle.font)) labelStyle.font = 'Arial';
        }
        doc.texts.push({ text, style: labelStyle });
        label = { text, style: labelStyle, suffix: style.first < 0 ? 'tab' : 'space', align: 'left' };
      }
      return { kind: 'paragraph', style, inlines, mark, label };
    });
    const end = paragraphs[paragraphs.length - 1];
    if (end) end.style.after = 0;
    return paragraphs;
  };

  const textOf = (blocks: Block[]) =>
    blocks
      .map((block) => (block.kind === 'paragraph' ? block.inlines.map((inline) => (inline.kind === 'text' ? inline.text : ' ')).join('').trim() : ''))
      .filter(Boolean)
      .join(' / ');
  const preview = (slide: Slide, text: string) => {
    if (text && slide.part !== slide.master && snippets.length < 8) snippets.push(`[Slide ${slides.indexOf(slide) + 1}] ${text.slice(0, 120)}`);
  };
  const slides: Slide[] = [];
  const presentationText = child(main.root, 'defaultTextStyle');

  // ---- Shapes

  const placeholderOf = (shape: Element | undefined): Element | undefined => {
    const holder = children(shape).find((c) => /^nv/.test(c.localName));
    return child(holder, 'nvPr', 'ph');
  };
  const isTitle = (type: string | undefined) => type === 'title' || type === 'ctrTitle';

  /** The shapes on the layout and the slide master that a placeholder goes back to, the nearest first. */
  const ancestorsOf = (ph: Element | undefined, slide: Slide): Element[] => {
    if (!ph) return [];
    const type = value(ph, 'type');
    const holders = (part: Part) =>
      part.root ? [...descendants(part.root, 'sp'), ...descendants(part.root, 'pic')].filter((shape) => placeholderOf(shape)) : [];
    const typeOf = (shape: Element) => value(placeholderOf(shape), 'type');
    const onLayout = holders(slide.layout);
    const layoutShape =
      onLayout.find(
        (shape) => (value(placeholderOf(shape), 'idx') ?? '0') === (value(ph, 'idx') ?? '0') && isTitle(typeOf(shape)) === isTitle(type)
      ) ?? onLayout.find((shape) => typeOf(shape) === type || (isTitle(type) && isTitle(typeOf(shape))));
    const wanted = isTitle(type) ? 'title' : /^(dt|ftr|sldNum)$/.test(type ?? '') ? type : 'body';
    const masterShape = holders(slide.master).find((shape) => typeOf(shape) === wanted);
    return [layoutShape, masterShape].filter((shape) => shape !== undefined);
  };

  const fallbackFrame = (type: string | undefined): Frame => {
    const at = (x: number, y: number, w: number, h: number) => boxAt(pageWidth * x, pageHeight * y, pageWidth * w, pageHeight * h);
    if (type === 'ctrTitle') return at(0.08, 0.25, 0.84, 0.26);
    if (type === 'title') return at(0.06, 0.06, 0.88, 0.15);
    if (type === 'subTitle') return at(0.12, 0.54, 0.76, 0.2);
    if (/^(dt|ftr|sldNum)$/.test(type ?? '')) return at(0.06, 0.9, 0.88, 0.07);
    return at(0.06, 0.24, 0.88, 0.66);
  };

  const readLine = (own: (Element | undefined)[], ref: Element | undefined, look: Look, part: Part) => {
    const themed = readThemeStyle(ref, 'lnStyleLst', look);
    const themedLine = child(themed?.holder, 'ln');
    const paint =
      own.map((ln) => readFill(ln, look, part)).find((fill) => fill !== undefined) ??
      (own.some((ln) => readFill(ln, look, part) === null) ? null : themedLine && readFill(themedLine, themed!.look, look.theme));
    if (!paint || paint.opacity < 0.02) return undefined;
    const lines = [...own, themedLine].filter((ln) => ln !== undefined);
    const first = <T,>(read: (ln: Element) => T | undefined) => lines.map(read).find((found) => found !== undefined);
    return {
      border: {
        width: Math.max(0.1, first((ln) => num(ln, 'w', PT)) ?? 0.75), color: paint.color, space: 0,
        style: first((ln) => value(child(ln, 'prstDash'), 'val'))?.replace(/^sys/, '').replace(/^\w/, (c) => c.toLowerCase()) ?? 'single',
      } satisfies Border,
      opacity: paint.opacity,
      ends: (['headEnd', 'tailEnd'] as const).map((end) => !/^(none)?$/.test(first((ln) => value(child(ln, end), 'type')) ?? '')) as [boolean, boolean],
    };
  };

  /** A picture in a frame, cut to `clip` if that is given. */
  const addPicture = (
    parts: Parts, { blip, holder, part }: NonNullable<Fill['picture']>, frame: Frame, opacity: number, clip?: Point[][], isTurned = true
  ) => {
    // A drawing that also has a sharper version names that one in an extension; not all browsers draw it alike.
    const rel = part.rels.get(attribute(blip, 'embed', 'r') ?? '');
    if (plain || !rel || rel.external) return;
    doc.pictures.add(rel.target);
    const sides = (el: Element | undefined) => ['l', 't', 'r', 'b'].map((side) => num(el, side, 1 / 100000) ?? 0) as [number, number, number, number];
    const [l, tp, r, b] = sides(child(holder, 'stretch', 'fillRect'));
    const [x, y] = [frame.cx - frame.width / 2, frame.cy - frame.height / 2];
    const isPart = [l, tp, r, b].some((side) => side !== 0);
    const outline = clip ?? (isPart ? [[[0, 0], [frame.width, 0], [frame.width, frame.height], [0, frame.height]] as Point[]] : undefined);
    parts.push({
      x: x + l * frame.width, y: y + tp * frame.height, width: frame.width * (1 - l - r), height: frame.height * (1 - tp - b),
      turn: isTurned && !isPart ? frame.turn : 0, opacity,
      picture: {
        path: rel.target, crop: sides(child(holder, 'srcRect')), rotation: isTurned && isPart ? frame.turn : 0,
        flip: [frame.flipX, frame.flipY],
        clip: outline?.map((path) => path.map(([px, py]): Point => [px - l * frame.width, py - tp * frame.height])),
      },
    });
  };

  const readBox = (body: Element | undefined, chain: Element[], blocks: Block[], extra: Partial<TextBox>, margins = [0, 0, 0, 0]): TextBox => {
    const bodies = [body, ...chain.map((shape) => child(shape, 'txBody', 'bodyPr'))].filter((el) => el !== undefined);
    const first = (name: string) => bodies.map((el) => value(el, name)).find((found) => found !== undefined);
    const inset = (name: string, otherwise: number) => bodies.map((el) => num(el, name, PT)).find((found) => found !== undefined) ?? otherwise;
    const vertical = { vert: 90, eaVert: 90, vert270: 270 }[first('vert') ?? ''] ?? 0;
    return {
      blocks,
      inset: [
        inset('lIns', 7.2) + margins[0], inset('tIns', 3.6) + margins[1],
        inset('rIns', 7.2) + margins[2], inset('bIns', 3.6) + margins[3],
      ],
      fitsText: false,
      align: { ctr: 0.5, b: 1 }[first('anchor') ?? ''] ?? 0,
      slide: { turn: vertical + (num(body, 'rot', 1 / 60000) ?? 0), noWrap: first('wrap') === 'none', shrink: false },
      ...extra,
    };
  };

  const addShape = (shape: Element, slide: Slide, part: Part, toSlide: (frame: Frame) => Frame, parts: Parts, group?: Fill | null) => {
    const { look } = slide;
    const ph = placeholderOf(shape);
    const type = value(ph, 'type');
    const chain = ancestorsOf(ph, slide);
    const all = [shape, ...chain];
    const props = all.map((el) => child(el, 'spPr'));
    const placed = readFrame(child(props[0], 'xfrm'));
    const inherited = props.slice(1).map((el) => readFrame(child(el, 'xfrm'))).find((found) => found !== undefined);
    const frame = placed ? toSlide(placed) : (inherited ?? (ph && fallbackFrame(type)));
    if (!frame) return;
    const { width, height } = frame;
    const ref = (name: string) => all.map((el) => child(el, 'style', name)).find((found) => found !== undefined);

    const themed = readThemeStyle(ref('fillRef'), 'fillStyleLst', look);
    const ownFill = props.map((el) => readFill(el, look, part, group)).find((fill) => fill !== undefined);
    const fill = ownFill === undefined && themed ? readFill(themed.holder, themed.look, look.theme) : ownFill;
    const line = readLine(props.map((el) => child(el, 'ln')), ref('lnRef'), look, part);

    const geometry = props.map((el) => child(el, 'prstGeom') ?? child(el, 'custGeom')).find((found) => found !== undefined);
    const name = geometry?.localName === 'custGeom' ? 'custom' : (value(geometry, 'prst') ?? 'rect');
    const short = Math.min(width, height);
    const ratio: Point = [short / (width || 1), short / (height || 1)];
    const adjust = readAdjustments(geometry);
    const custom = name === 'custom' ? readCustomShape(geometry!, frame) : undefined;
    const known = custom?.paths ?? shapePaths(name, ratio, adjust);
    const isOpen = custom ? !custom.closed : isOpenShape(name);
    const outline = (known ?? shapePaths('rect', ratio)!).map((path) =>
      path.map(([px, py]): Point => [(frame.flipX ? 1 - px : px) * width, (frame.flipY ? 1 - py : py) * height])
    );
    if (!known && !plain && (fill || line)) show.simplified += 1;

    const [x, y] = [frame.cx - width / 2, frame.cy - height / 2];
    const place = { x, y, width, height, turn: frame.turn };
    const isPicture = shape.localName === 'pic';
    const picture = isPicture ? child(shape, 'blipFill') : undefined;
    const blip = child(picture, 'blip');
    const plainBox = name === 'rect' ? undefined : outline;
    if (blip) addPicture(parts, { blip, holder: picture!, part }, frame, num(child(blip, 'alphaModFix'), 'amt', 1 / 100000) ?? 1, plainBox);
    else if (fill?.picture) addPicture(parts, fill.picture, frame, fill.opacity, plainBox);

    const paint = fill && !fill.picture && !/^line$|Connector\d$/.test(name) && custom?.filled !== false && !isPicture && fill.opacity > 0.02 ? fill : undefined;
    const empty: TextBox = { blocks: [], inset: [0, 0, 0, 0], fitsText: false, align: 0, slide: { turn: 0, noWrap: false, shrink: false } };
    const look1 = { paths: outline, closed: !isOpen, arrows: line?.ends ?? ([false, false] as [boolean, boolean]), hasHoles: custom?.hasHoles };
    if (!plain && paint) {
      parts.push({ ...place, opacity: paint.opacity, box: { ...empty, fill: paint.color, gradient: paint.gradient && turnGradient(paint.gradient, frame), outline: look1 } });
    }
    if (!plain && line) parts.push({ ...place, opacity: line.opacity, box: { ...empty, line: line.border, outline: look1 } });

    const text = child(shape, 'txBody');
    if (!text) return;
    const body = child(text, 'bodyPr');
    const fit = [body, ...chain.map((el) => child(el, 'txBody', 'bodyPr'))].map((el) => children(el).find((c) => /AutoFit$|^noAutofit$/i.test(c.localName))).find(Boolean);
    const styles = child(slide.master.root, 'txStyles');
    const general = !ph
      ? presentationText
      : child(styles, isTitle(type) ? 'titleStyle' : /^(dt|ftr|sldNum)$/.test(type ?? '') ? 'otherStyle' : 'bodyStyle');
    const fontRef = ref('fontRef');
    const fontKind = { major: '+mj-lt', minor: '+mn-lt' }[value(fontRef, 'idx') ?? ''];
    const blocks = readParagraphs(text, {
      lists: [general, ...[...chain].reverse().map((el) => child(el, 'txBody', 'lstStyle')), child(text, 'lstStyle')],
      slide, part, look, color: readColor(fontRef, look)?.color, font: fontKind && fontName(fontKind, look),
      fontScale: num(fit, 'fontScale', 1 / 100000), lessSpacing: num(fit, 'lnSpcReduction', 1 / 100000),
    });
    const words = textOf(blocks);
    if (!words) return;
    preview(slide, words);
    // SmartArt shapes keep a separate frame for their text.
    const textFrame = readFrame(child(shape, 'txXfrm'));
    const at = textFrame ? toSlide(textFrame) : frame;
    const margins = textFrame ? undefined : textMargins(name, ratio, adjust).map((share, i) => share * (i % 2 ? height : width));
    const box = readBox(body, chain, blocks, {}, margins);
    box.slide!.shrink = fit?.localName === 'normAutofit';
    // PowerPoint keeps the text of a mirrored shape readable, but turns it round with one that is upside down.
    if (frame.flipY && !textFrame) box.slide!.turn += 180;
    parts.push({ x: at.cx - at.width / 2, y: at.cy - at.height / 2, width: at.width, height: at.height, turn: at.turn, box });
  };

  // ---- Tables

  const addTable = (table: Element, slide: Slide, part: Part, frame: Frame, parts: Parts) => {
    const { look } = slide;
    const settings = child(table, 'tblPr');
    const id = (child(settings, 'tableStyleId')?.textContent ?? '').replace(/[{}\s]/g, '').toUpperCase();
    const style = children(tableStyles).find((el) => (value(el, 'styleId') ?? '').replace(/[{}]/g, '').toUpperCase() === id) ?? builtInTableStyle(id);
    const columns = children(child(table, 'tblGrid'), 'gridCol').map((el) => num(el, 'w', PT) ?? 0);
    const rows = children(table, 'tr');
    const columnCount = Math.max(columns.length, ...rows.map((row) => children(row, 'tc').length));
    const on = (name: string) => flag(settings, name);

    /** Parts of the table style that cover a cell, the most general first. */
    const stylesFor = (r: number, c: number): Element[] => {
      const [isFirstRow, isLastRow] = [on('firstRow') && r === 0, on('lastRow') && r === rows.length - 1];
      const [isFirstCol, isLastCol] = [on('firstCol') && c === 0, on('lastCol') && c === columnCount - 1];
      const names = [
        'wholeTbl',
        on('bandCol') && !isFirstCol && !isLastCol && `band${((c - (on('firstCol') ? 1 : 0)) % 2) + 1}V`,
        on('bandRow') && !isFirstRow && !isLastRow && `band${((r - (on('firstRow') ? 1 : 0)) % 2) + 1}H`,
        isLastCol && 'lastCol', isFirstCol && 'firstCol', isLastRow && 'lastRow', isFirstRow && 'firstRow',
      ];
      return names.flatMap((name) => (name ? (child(style, name) ?? []) : []));
    };
    const readBorder = (holder: Element | undefined): Border | null | undefined => {
      if (!holder) return undefined;
      const ln = /^ln/.test(holder.localName) ? holder : child(holder, 'ln');
      if (plain) return { width: 0.5, color: '808080', style: 'single', space: 0 };
      if (readFill(ln, look, part) === null || (ln && num(ln, 'w') === 0)) return null;
      return readLine([ln], child(holder, 'lnRef'), look, part)?.border;
    };

    const block: TableBlock = {
      kind: 'table', columns: Array.from({ length: columnCount }, (_, i) => columns[i] || frame.width / columnCount),
      width: { value: 5000, type: 'pct' }, fixed: true, align: 'left', indent: 0,
      rows: rows.map((row, r) => {
        const cells: Cell[] = [];
        children(row, 'tc').forEach((el, c) => {
          if (flag(el, 'hMerge')) return;
          const props = child(el, 'tcPr');
          const looks = stylesFor(r, c);
          const [span, down] = [Math.max(1, num(el, 'gridSpan') ?? 1), Math.max(1, num(el, 'rowSpan') ?? 1)];
          const run: Partial<RunStyle> = {};
          for (const part1 of looks) {
            const text = child(part1, 'tcTxStyle');
            const color = readColor(text, look) ?? readColor(child(text, 'fontRef'), look);
            if (color && !plain) run.color = color.color;
            if (value(text, 'b')) run.bold = flag(text, 'b');
            if (value(text, 'i')) run.italic = flag(text, 'i');
          }
          const borders: Borders = {};
          for (const part1 of looks) {
            const edges = child(part1, 'tcStyle', 'tcBdr');
            const whole = part1.localName === 'wholeTbl';
            const set = (edge: 'top' | 'bottom' | 'left' | 'right', name: string) => {
              const found = readBorder(child(edges, name));
              if (found !== undefined) borders[edge] = found;
            };
            set('top', whole && r > 0 ? 'insideH' : 'top');
            set('bottom', whole && r + down < rows.length ? 'insideH' : 'bottom');
            set('left', whole && c > 0 ? 'insideV' : 'left');
            set('right', whole && c + span < columnCount ? 'insideV' : 'right');
          }
          if (plain) for (const edge of ['top', 'bottom', 'left', 'right'] as const) borders[edge] = { width: 0.5, color: '808080', style: 'single', space: 0 };
          else for (const [edge, name] of [['top', 'lnT'], ['bottom', 'lnB'], ['left', 'lnL'], ['right', 'lnR']] as const) {
            const found = readBorder(child(props, name));
            if (found !== undefined) borders[edge] = found;
          }
          const styled = looks.map((part1) => {
            const holder = child(part1, 'tcStyle', 'fill');
            const themed = readThemeStyle(child(part1, 'tcStyle', 'fillRef'), 'fillStyleLst', look);
            return holder ? readFill(holder, look, part) : themed && readFill(themed.holder, themed.look, look.theme);
          });
          const fill = [...styled, readFill(props, look, part)].reduce((found, next) => (next === undefined ? found : next), undefined);
          const turned = { vert: 'down', eaVert: 'down', vert270: 'up' }[value(props, 'vert') ?? ''] as Cell['turned'];
          cells.push({
            blocks: readParagraphs(child(el, 'txBody'), { lists: [presentationText, child(el, 'txBody', 'lstStyle')], slide, part, look, run }),
            span, merge: flag(el, 'vMerge') ? 'continue' : down > 1 ? 'start' : undefined,
            background: fill && !plain && !fill.picture ? mix(fill.color, slide.paper, fill.opacity) : undefined,
            borders,
            margins: {
              top: num(props, 'marT', PT) ?? 3.6, bottom: num(props, 'marB', PT) ?? 3.6,
              left: num(props, 'marL', PT) ?? 7.2, right: num(props, 'marR', PT) ?? 7.2,
            },
            align: { ctr: 'center', b: 'bottom' }[value(props, 'anchor') ?? ''] ?? 'top',
            turned,
          });
        });
        return { cells, skip: 0, height: num(row, 'h', PT) ?? 0, heightRule: 'atLeast', cantSplit: true, header: false };
      }),
    };
    block.rows = block.rows.filter((row) => row.cells.length > 0);
    if (block.rows.length === 0) return;
    preview(slide, block.rows.flatMap((row) => row.cells.map((cell) => textOf(cell.blocks))).filter(Boolean).join(' / '));
    const total = block.columns.reduce((sum, w) => sum + w, 0);
    parts.push({
      x: frame.cx - frame.width / 2, y: frame.cy - frame.height / 2, width: total, height: frame.height,
      box: { blocks: [block], inset: [0, 0, 0, 0], fitsText: false, align: 0, slide: { turn: 0, noWrap: false, shrink: false } },
    });
  };

  // ---- Charts, SmartArt and embedded objects

  const addChartTable = (root: Element, slide: Slide, frame: Frame, parts: Parts) => {
    const { rows, headerRows } = chartToRows(root);
    if (rows.length === 0) return;
    const count = Math.max(...rows.map((row) => row.length));
    const [ink, line] = [plain ? undefined : '14191F', plain ? 'D6DEE8' : 'BFCCDB'];
    const border: Border = { width: 0.6, color: line, style: 'single', space: 0 };
    const block: TableBlock = {
      kind: 'table', columns: new Array<number>(count).fill(frame.width / count), width: { value: 5000, type: 'pct' },
      fixed: true, align: 'left', indent: 0,
      rows: rows.map((row, r) => ({
        skip: 0, height: frame.height / rows.length, heightRule: 'atLeast', cantSplit: true, header: false,
        cells: row.map((text) => {
          const style: RunStyle = { ...BASE_RUN, font: 'Arial', size: 9.5, bold: r < headerRows, color: ink };
          const inlines: Inline[] = [];
          addTextTo(doc, inlines, text, style);
          return {
            blocks: [{ kind: 'paragraph', style: { ...BASE_PARAGRAPH }, inlines, mark: style }],
            // A row with a single cell, such as a chart title, spans the table.
            span: row.length === 1 ? count : 1, background: r < headerRows && !plain ? 'EDF2FA' : plain ? undefined : 'FFFFFF',
            borders: { top: border, bottom: border, left: border, right: border },
            margins: { top: 2, bottom: 2, left: 4, right: 4 }, align: 'top',
          };
        }),
      })),
    };
    preview(slide, rows.flat().filter(Boolean).join(' / '));
    parts.push({
      x: frame.cx - frame.width / 2, y: frame.cy - frame.height / 2, width: frame.width, height: frame.height,
      box: { blocks: [block], inset: [0, 0, 0, 0], fitsText: false, align: 0, slide: { turn: 0, noWrap: false, shrink: false } },
    });
  };

  const addFrame = async (el: Element, slide: Slide, part: Part, toSlide: (frame: Frame) => Frame, parts: Parts) => {
    const ph = placeholderOf(el);
    const own = readFrame(child(el, 'xfrm'));
    const chain = ancestorsOf(ph, slide).map((shape) => readFrame(child(shape, 'spPr', 'xfrm'))).find((found) => found !== undefined);
    const frame = own ? toSlide(own) : chain;
    if (!frame) return;
    const [table] = descendants(el, 'tbl');
    if (table) return addTable(table, slide, part, frame, parts);

    const [chart] = descendants(el, 'chart');
    if (chart) {
      const source = await readPart(zip, part.rels.get(attribute(chart, 'id', 'r') ?? '')?.target ?? '');
      const { root } = source;
      const drawn = root && !plain ? drawChart(doc, root, source, slide.look, frame.width, frame.height) : undefined;
      if (drawn) {
        preview(slide, chartToRows(root!).rows.flat().filter(Boolean).join(' / '));
        for (const piece of drawn) parts.push({ ...piece, x: piece.x + frame.cx - frame.width / 2, y: piece.y + frame.cy - frame.height / 2 });
      } else if (root) addChartTable(root, slide, frame, parts);
      else doc.leftOut.drawings += 1;
      return;
    }

    const [smartArt] = descendants(el, 'relIds');
    if (smartArt) {
      const { root: data } = await readPart(zip, part.rels.get(attribute(smartArt, 'dm', 'r') ?? '')?.target ?? '');
      if (!data) return;
      const drawingId = value(descendants(data, 'dataModelExt')[0], 'relId');
      const drawing = await readPart(zip, (drawingId && part.rels.get(drawingId)?.target) || '');
      const [tree] = drawing.root ? descendants(drawing.root, 'spTree') : [];
      if (tree && descendants(tree, 'sp').length > 0) {
        const [x, y] = [frame.cx - frame.width / 2, frame.cy - frame.height / 2];
        const inside = (inner: Frame): Frame => ({ ...inner, cx: inner.cx + x, cy: inner.cy + y });
        await addShapes(children(tree), slide, drawing, inside, parts);
        return;
      }
      // Files not saved by PowerPoint can lack the drawing: list the text instead.
      const blocks = descendants(data, 'pt').flatMap((pt) =>
        ['node', 'asst'].includes(value(pt, 'type') ?? 'node')
          ? readParagraphs(child(pt, 't'), { lists: [presentationText], slide, part, look: slide.look })
          : []
      );
      if (textOf(blocks)) {
        preview(slide, textOf(blocks));
        parts.push({
          x: frame.cx - frame.width / 2, y: frame.cy - frame.height / 2, width: frame.width, height: frame.height,
          box: readBox(undefined, [], blocks, { slide: { turn: 0, noWrap: false, shrink: true } }),
        });
      }
      return;
    }

    // Embedded objects, such as an Excel sheet, carry a preview picture.
    const [picture] = descendants(el, 'pic');
    if (picture) addShape(picture, slide, part, toSlide, parts);
    else if (!plain) doc.leftOut.drawings += 1;
  };

  const addShapes = async (
    shapes: Element[], slide: Slide, part: Part, toSlide: (frame: Frame) => Frame, parts: Parts, group?: Fill | null
  ): Promise<void> => {
    for (const shape of shapes) {
      const holder = children(shape).find((c) => /^nv/.test(c.localName));
      if (flag(child(holder, 'cNvPr'), 'hidden')) continue;
      // Placeholders on layouts and masters only hold prompts such as "Click to add title".
      if ((part === slide.layout || part === slide.master) && placeholderOf(shape)) continue;
      switch (shape.localName) {
        case 'AlternateContent': {
          // The fallback of newer objects is a picture of them, which the text-only tier leaves out.
          const branches = [child(shape, 'Fallback'), child(shape, 'Choice')];
          if (plain) branches.reverse();
          await addShapes(children(branches.find((el) => children(el).length > 0)), slide, part, toSlide, parts, group);
          break;
        }
        case 'grpSp': {
          const props = child(shape, 'grpSpPr');
          const inside = readGroup(child(props, 'xfrm'));
          const fill = readFill(props, slide.look, part, group);
          await addShapes(children(shape), slide, part, inside ? (frame) => toSlide(inside(frame)) : toSlide, parts, fill);
          break;
        }
        case 'sp': case 'pic': case 'cxnSp': addShape(shape, slide, part, toSlide, parts, group); break;
        case 'graphicFrame': await addFrame(shape, slide, part, toSlide, parts); break;
      }
    }
  };

  // ---- Slides

  const readLook = (theme: Part, master: Part, layout: Part, slide: Part): Look => {
    const colors = readThemeColors(theme.root);
    const names: Record<string, string> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
    const maps = [child(master.root, 'clrMap'), child(layout.root, 'clrMapOvr', 'overrideClrMapping'), child(slide.root, 'clrMapOvr', 'overrideClrMapping')];
    for (const map of maps) for (const { name, value: to } of Array.from(map?.attributes ?? [])) names[name] = to;
    return { colors, names, theme };
  };

  const firstNumber = num(main.root, 'firstSlideNum') ?? 1;
  for (const [index, path] of slidePaths.entries()) {
    if (index % 10 === 0) {
      onProgress?.(Math.round(15 + (index / slidePaths.length) * 25), t('Rendering slide {n} of {total}...', { n: index + 1, total: slidePaths.length }));
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
    const part = await readPart(zip, path);
    const layout = await readShared(related(part, 'slideLayouts'));
    const master = await readShared(related(layout, 'slideMasters'));
    const theme = await readShared(related(master, 'theme'));
    const slide: Slide = { part, layout, master, number: firstNumber + index, look: readLook(theme, master, layout, part), paper: 'FFFFFF' };
    slides.push(slide);
    if (/^(0|false)$/.test(value(part.root, 'show') ?? '')) show.hidden += 1;
    const parts: Parts = [];
    const whole = boxAt(0, 0, pageWidth, pageHeight);

    if (!plain) {
      for (const source of [part, layout, master]) {
        const background = child(source.root, 'cSld', 'bg');
        if (!background) continue;
        const themed = readThemeStyle(child(background, 'bgRef'), 'fillStyleLst', slide.look);
        const fill: Fill | null | undefined = themed
          ? readFill(themed.holder, themed.look, theme)
          : (readFill(child(background, 'bgPr'), slide.look, source) ?? readColor(child(background, 'bgRef'), slide.look));
        if (fill?.picture) addPicture(parts, fill.picture, whole, fill.opacity);
        else if (fill) {
          slide.paper = fill.color;
          parts.push({
            x: 0, y: 0, width: pageWidth, height: pageHeight, opacity: fill.opacity,
            box: {
              blocks: [], inset: [0, 0, 0, 0], fitsText: false, align: 0, fill: fill.color, gradient: fill.gradient,
              outline: { paths: [[[0, 0], [pageWidth, 0], [pageWidth, pageHeight], [0, pageHeight]]], closed: true, arrows: [false, false] },
              slide: { turn: 0, noWrap: false, shrink: false },
            },
          });
        }
        break;
      }
    }
    // Shapes that belong to the slide master and layout sit behind the slide's own.
    const showsMaster = (source: Part) => value(source.root, 'showMasterSp') !== '0';
    const templates = showsMaster(part) ? [...(showsMaster(layout) ? [master] : []), layout] : [];
    for (const source of [...templates, part]) {
      const [tree] = source.root ? children(child(source.root, 'cSld'), 'spTree') : [];
      await addShapes(children(tree), slide, source, (frame) => frame, parts);
    }

    doc.blocks.push(
      {
        kind: 'paragraph', style: { ...BASE_PARAGRAPH }, mark: { ...BASE_RUN, size: 1 },
        inlines: [{
          kind: 'drawing', width: pageWidth, height: pageHeight, parts,
          anchor: { xFrom: 'page', x: 0, yFrom: 'page', y: 0, wrap: 'none', behind: false, gap: [0, 0, 0, 0] },
        }],
      },
      {
        kind: 'section', type: 'nextPage', width: pageWidth, height: pageHeight,
        margins: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0 }, columns: 1, columnGap: 0, numberFormat: 'decimal',
        titlePage: false, frame: { borders: {}, fromPage: true, pages: 'allPages' }, headers: {}, footers: {},
      }
    );
  }
  show.previewText = snippets.join('\n').slice(0, 600);
  return show;
}

// ---------------------------------------------------------------- Charts

/** Turns a chart into table rows: an optional title row, a header row, then one row per point. */
function chartToRows(root: Element): { rows: string[][]; headerRows: number } {
  const chart = child(root, 'chart');
  const plotArea = child(chart, 'plotArea');
  const axisTitles = children(plotArea).filter((el) => el.localName.endsWith('Ax')).map(chartTitle).filter(Boolean).join(' / ');

  // Only series on the chart itself: the file also lists ones the author filtered out.
  const serEls = children(plotArea).flatMap((el) => children(el, 'ser'));
  const series = serEls.map((ser) => ({
    name: seriesName(ser),
    labels: readChartPoints(child(ser, 'cat') ?? child(ser, 'xVal')),
    values: readChartPoints(child(ser, 'val') ?? child(ser, 'yVal')),
  }));

  const isScatter = serEls.some((ser) => child(ser, 'xVal'));
  let points: string[][];
  if (isScatter) {
    points = series.flatMap(({ name, labels, values }) => [...values].map(([idx, y]) => [name, labels.get(idx)?.text ?? '', y.text]));
  } else {
    const labels = series.find((ser) => ser.labels.size > 0)?.labels;
    const indexes = new Set(series.flatMap((ser) => [...(labels ?? []), ...ser.values].map(([i]) => i)));
    points = [...indexes].sort((a, b) => a - b).map((idx) => [labels?.get(idx)?.text ?? '', ...series.map((ser) => ser.values.get(idx)?.text ?? '')]);
  }

  const rows: string[][] = [];
  const title = chartTitle(chart);
  if (title) rows.push([title]);
  if (points.length > 0) rows.push([axisTitles, ...(isScatter ? ['X', 'Y'] : series.map((ser) => ser.name))]);
  const headerRows = rows.length;
  const step = Math.ceil(points.length / 40);
  rows.push(...points.filter((_, i) => i % step === 0));
  if (step > 1) rows.push([`Showing 1 in every ${step} of ${points.length} points`]);
  return { rows, headerRows };
}
