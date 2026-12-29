import * as XLSX from 'xlsx';
import {
  BASE_PARAGRAPH, BASE_RUN, type Drawing, type Inline, type Part, type RunStyle, type TextBox, type WordDocument,
  addTextTo, child, children, descendants,
} from './docxRead';
import { type Look, OFFICE_COLORS, flag, num, readFill, value } from './officeLook';
import { type Point, around, curve } from './officeShapes';

// Draws the charts of Word and PowerPoint files: columns, bars, lines, areas, pies and dots.

type Parts = Drawing['parts'];
interface Point1 {
  text: string;
  value: number;
}
interface Series {
  el: Element;
  index: number;
  name: string;
  points: Map<number, Point1>;
  x: Map<number, Point1>;
  color: string;
}
interface Plot {
  kind: 'bar' | 'line' | 'area' | 'pie' | 'scatter';
  el: Element;
  series: Series[];
  stacked: boolean;
  percent: boolean;
  scale: Scale;
}
interface Scale {
  axis?: Element;
  min: number;
  max: number;
  step: number;
}

const KINDS: Record<string, Plot['kind']> = {
  barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'pie', scatterChart: 'scatter',
};
const valOf = (el: Element | undefined, ...path: string[]) => value(child(el, ...path), 'val');
const joinTexts = (el: Element | undefined, name: string) =>
  el ? descendants(el, name).map((part) => part.textContent ?? '').join('').trim() : '';
const isOff = (el: Element | undefined) => !el || value(el, 'val') === '0' || value(el, 'val') === 'false';

function showNumber(amount: number, format: string | undefined): string {
  if (!format || /^general$/i.test(format)) return String(Number(amount.toPrecision(10)));
  return XLSX.utils.format_cell({ t: 'n', v: amount, z: format });
}

/** Reads the values a chart stores for one series or its categories, as the chart displays them. */
export function readChartPoints(el: Element | undefined): Map<number, Point1> {
  const points = new Map<number, Point1>();
  if (!el) return points;
  const format = descendants(el, 'formatCode')[0]?.textContent ?? undefined;
  const levels = descendants(el, 'lvl').reverse(); // outermost category first
  for (const level of levels.length > 0 ? levels : [el]) {
    for (const pt of descendants(level, 'pt')) {
      const idx = Number(value(pt, 'idx'));
      const raw = descendants(pt, 'v')[0]?.textContent ?? '';
      const amount = raw.trim() ? Number(raw) : Number.NaN;
      const text = format && Number.isFinite(amount) ? showNumber(amount, format) : raw;
      const outer = points.get(idx)?.text;
      points.set(idx, { text: outer ? `${outer} / ${text}` : text, value: amount });
    }
  }
  return points;
}

/** The name of a series, which can also be typed in directly. */
export const seriesName = (ser: Element) => joinTexts(child(ser, 'tx'), 'v');
export const chartTitle = (el: Element | undefined) => joinTexts(child(el, 'title'), 't') || joinTexts(child(el, 'title'), 'v');

/** Round numbers for an axis that holds all values. */
function makeScale(low: number, high: number, axis: Element | undefined, percent: boolean): Scale {
  const fixed = (name: string) => num(child(axis, 'scaling', name), 'val');
  let [min, max] = [fixed('min') ?? Math.min(0, low), fixed('max') ?? Math.max(0, high)];
  // Values that lie close together get an axis that starts near them, as in PowerPoint.
  if (fixed('min') === undefined && low > 0 && high - low < high / 6 && high > low) min = low - (high - low) / 2;
  if (max <= min) max = min + 1;
  let step = num(child(axis, 'majorUnit'), 'val');
  if (!step || (max - min) / step > 60) {
    const rough = (max - min) / 6;
    const power = 10 ** Math.floor(Math.log10(rough));
    step = ([1, 2, 5, 10].find((n) => n * power >= rough) ?? 10) * power;
  }
  if (percent) return { axis, min: fixed('min') ?? (low < 0 ? Math.floor(low * 5) / 5 : 0), max: fixed('max') ?? 1, step: num(child(axis, 'majorUnit'), 'val') ?? 0.2 };
  if (fixed('min') === undefined) min = Math.floor(min / step + 1e-9) * step;
  if (fixed('max') === undefined) {
    // The highest value never touches the top.
    const top = Math.ceil(max / step - 1e-9) * step;
    max = high > 0 && top - high < step * 0.25 ? top + step : top;
  }
  return { axis, min, max, step };
}

/** Draws a chart into a frame that starts at (0, 0), or gives nothing for a kind of chart that is not known here. */
export function drawChart(doc: WordDocument, root: Element, part: Part, look: Look, width: number, height: number): Parts | undefined {
  const chart = child(root, 'chart');
  const area = child(chart, 'plotArea');
  const groups = children(area).filter((el) => el.localName.endsWith('Chart'));
  if (groups.length === 0 || groups.some((el) => !KINDS[el.localName]) || width < 20 || height < 20) return undefined;
  const parts: Parts = [];

  // ---- Colours, letters and basic shapes
  const accent = (i: number) => {
    const name = `accent${(i % 6) + 1}`;
    return look.colors[name] ?? OFFICE_COLORS[name];
  };
  const ink = look.colors[look.names.tx1 ?? 'dk1'] ?? '000000';
  interface Letters {
    size: number;
    bold: boolean;
    color: string;
    font: string;
  }
  const readLetters = (el: Element | undefined, base: Letters): Letters => {
    if (!el) return base;
    const props = [...descendants(el, 'defRPr').slice(0, 1), ...descendants(el, 'rPr').slice(0, 1)];
    return props.reduce((found, prop) => {
      const font = value(child(prop, 'latin'), 'typeface');
      return {
        size: num(prop, 'sz', 1 / 100) ?? found.size,
        bold: value(prop, 'b') ? flag(prop, 'b') : found.bold,
        color: readFill(prop, look, part)?.color ?? found.color,
        font: font && !font.startsWith('+') ? font : found.font,
      };
    }, base);
  };
  const minor = look.theme.root ? value(child(descendants(look.theme.root, 'minorFont')[0], 'latin'), 'typeface') : undefined;
  const base = readLetters(child(root, 'txPr'), { size: 10, bold: false, color: ink, font: minor ?? 'Calibri' });
  const widthOf = (text: string, letters: Letters) => text.length * letters.size * 0.52;

  const slide = { turn: 0, noWrap: false, shrink: false };
  const empty: TextBox = { blocks: [], inset: [0, 0, 0, 0], fitsText: false, align: 0, slide };
  const draw = (paths: Point[][], fill: string | undefined, line?: { color: string; width: number; dash?: string }, opacity = 1, closed = true) => {
    parts.push({
      x: 0, y: 0, width, height, opacity,
      box: {
        ...empty, fill, outline: { paths, closed, arrows: [false, false] },
        line: line && { color: line.color, width: line.width, style: line.dash ?? 'single', space: 0 },
      },
    });
  };
  const rect = (x1: number, y1: number, x2: number, y2: number): Point[] => [[x1, y1], [x2, y1], [x2, y2], [x1, y2]];
  /** Writes text in a box around a point: `h` and `v` are the share of the box to its left and above it. */
  const write = (text: string, letters: Letters, x: number, y: number, h: number, v: number, room = 0, turn = 0) => {
    if (!text) return;
    const style: RunStyle = { ...BASE_RUN, font: letters.font, size: letters.size, bold: letters.bold, color: letters.color };
    const inlines: Inline[] = [];
    addTextTo(doc, inlines, text, style);
    const [w, tall] = [room || 10, letters.size * 1.25];
    const align = h === 0 ? 'left' : h === 1 ? 'right' : 'center';
    parts.push({
      x: x - w * h, y: y - tall * v, width: w, height: tall, turn,
      box: { ...empty, align: v, slide: { ...slide, noWrap: !room }, blocks: [{ kind: 'paragraph', style: { ...BASE_PARAGRAPH, align }, inlines, mark: style }] },
    });
  };
  const lineOf = (holder: Element | undefined, color: string, thick: number) => {
    const ln = child(holder, 'spPr', 'ln');
    const paint = readFill(ln, look, part);
    if (paint === null) return undefined;
    return { color: paint?.color ?? color, width: num(ln, 'w', 1 / 12700) ?? thick, dash: valOf(ln, 'prstDash')?.replace(/^sys/, '').toLowerCase() };
  };
  const backdrop = (holder: Element | undefined, paths: Point[][]) => {
    const paint = readFill(child(holder, 'spPr'), look, part);
    const line = child(holder, 'spPr', 'ln') && readFill(child(holder, 'spPr', 'ln'), look, part) ? lineOf(holder, ink, 0.75) : undefined;
    if (paint || line) draw(paths, paint?.color, line, paint?.opacity);
  };

  // ---- Reading the values
  const axes = children(area).filter((el) => el.localName.endsWith('Ax'));
  const axisOf = (group: Element, wanted: (axis: Element) => boolean) => {
    const ids = children(group, 'axId').map((el) => value(el, 'val'));
    return axes.find((axis) => (ids.length === 0 || ids.includes(valOf(axis, 'axId'))) && wanted(axis));
  };
  let count = 0;
  const plots = groups.map((el): Plot => {
    const grouping = valOf(el, 'grouping') ?? '';
    const series = children(el, 'ser').map((ser): Series => {
      const order = count++;
      const index = num(child(ser, 'idx'), 'val') ?? order;
      const props = child(ser, 'spPr');
      const own = readFill(props, look, part) ?? readFill(child(props, 'ln'), look, part) ?? readFill(child(ser, 'marker', 'spPr'), look, part);
      return {
        el: ser, index, name: seriesName(ser), color: own?.color ?? accent(index),
        points: readChartPoints(child(ser, 'val') ?? child(ser, 'yVal')), x: readChartPoints(child(ser, 'cat') ?? child(ser, 'xVal')),
      };
    });
    return {
      kind: KINDS[el.localName], el, series, stacked: /stacked/i.test(grouping), percent: grouping === 'percentStacked',
      scale: { min: 0, max: 1, step: 1 },
    };
  });
  const all = plots.flatMap((plot) => plot.series);
  const isPie = plots.every((plot) => plot.kind === 'pie');
  if (all.every((ser) => ser.points.size === 0) || (!isPie && plots.some((plot) => plot.kind === 'pie'))) return undefined;
  const labels = all.find((ser) => ser.x.size > 0)?.x ?? new Map<number, Point1>();
  const slots = Math.max(1, ...all.flatMap((ser) => [...ser.points.keys(), ...ser.x.keys()].map((i) => i + 1)));
  const format = all.map((ser) => descendants(child(ser.el, 'val') ?? child(ser.el, 'yVal') ?? ser.el, 'formatCode').map((el) => el.textContent ?? '')).flat().find((code) => code && !/^general$/i.test(code));
  const amount = (ser: Series, i: number) => ser.points.get(i)?.value ?? Number.NaN;
  /** Start and end of a value, on top of the ones below it when they are piled up. */
  const spanOf = (plot: Plot, at: number, i: number): [number, number] => {
    const own = amount(plot.series[at], i);
    if (!plot.stacked) return [0, own];
    const sum = plot.percent ? plot.series.reduce((total, ser) => total + Math.abs(amount(ser, i) || 0), 0) || 1 : 1;
    const isAlike = (n: number) => plot.kind !== 'bar' || n < 0 === own < 0;
    const below = plot.series.slice(0, at).map((ser) => amount(ser, i) || 0).filter(isAlike).reduce((total, n) => total + n, 0);
    return [below / sum, (below + (own || 0)) / sum];
  };
  const isUsed = (n: number) => Number.isFinite(n);

  // ---- Title and key
  backdrop(root, [rect(0, 0, width, height)]);
  const pad = Math.min(8, width * 0.02);
  let [left, top, right, bottom] = [pad, pad, width - pad, height - pad];
  const titleEl = child(chart, 'title');
  const title = chartTitle(chart) || (titleEl && all.length === 1 ? all[0].name : '');
  if (title) {
    const letters = readLetters(titleEl, { ...base, size: base.size * 1.2, bold: true });
    const lines = Math.ceil(widthOf(title, letters) / (width * 0.9));
    write(title, letters, width / 2, top, 0.5, 0, width * 0.9);
    if (isOff(child(titleEl, 'overlay'))) top += lines * letters.size * 1.25 + pad;
  }
  const pieLabels = Array.from({ length: slots }, (_, i) => labels.get(i)?.text ?? String(i + 1));
  const pointColor = (ser: Series, i: number, vary: boolean) => {
    const own = children(ser.el, 'dPt').find((el) => num(child(el, 'idx'), 'val') === i);
    return readFill(child(own, 'spPr'), look, part)?.color ?? (vary ? accent(i) : ser.color);
  };
  const legend = child(chart, 'legend');
  const varies = isPie || (all.length === 1 && plots[0].kind === 'bar' && valOf(plots[0].el, 'varyColors') === '1');
  if (legend) {
    const removed = children(legend, 'legendEntry').filter((el) => !isOff(child(el, 'delete'))).map((el) => num(child(el, 'idx'), 'val'));
    const entries = (varies
      ? pieLabels.map((name, i) => ({ name, color: pointColor(all[0], i, true) }))
      : all.map((ser) => ({ name: ser.name, color: ser.color }))
    ).filter((_, i) => !removed.includes(i));
    const letters = readLetters(child(legend, 'txPr'), base);
    const [mark, rowHeight] = [letters.size * 0.6, letters.size * 1.45];
    const side = valOf(legend, 'legendPos') ?? 'r';
    const widths = entries.map(({ name }) => widthOf(name, letters) + mark * 3.2);
    const overlaps = !isOff(child(legend, 'overlay'));
    const place = (x: number, y: number, { name, color }: (typeof entries)[number], room: number) => {
      draw([rect(x, y - mark / 2, x + mark, y + mark / 2)], color);
      write(name, letters, x + mark * 1.6, y, 0, 0.5, Math.max(20, room));
    };
    if (/^(l|r|tr)$/.test(side) && plots[0].stacked && !plots.some((plot) => valOf(plot.el, 'barDir') === 'bar')) entries.reverse();
    if (side === 'b' || side === 't') {
      const rows: { items: typeof entries; width: number }[] = [];
      entries.forEach((entry, i) => {
        const row = rows[rows.length - 1];
        if (row && row.width + widths[i] <= width - pad * 2) {
          row.items.push(entry);
          row.width += widths[i];
        } else rows.push({ items: [entry], width: widths[i] });
      });
      const shown = rows.slice(0, Math.max(1, Math.floor((height * 0.3) / rowHeight)));
      const start = side === 'b' ? bottom - shown.length * rowHeight : top;
      shown.forEach((row, r) => {
        let x = (width - row.width) / 2;
        for (const entry of row.items) {
          const size = widthOf(entry.name, letters) + mark * 3.2;
          place(x, start + (r + 0.5) * rowHeight, entry, size * 1.3);
          x += size;
        }
      });
      if (overlaps) { /* The key lies on top of the chart. */ }
      else if (side === 'b') bottom = start - pad / 2;
      else top = start + shown.length * rowHeight + pad / 2;
    } else {
      const room = Math.min(width * 0.35, Math.max(...widths));
      const x = side === 'l' ? left : right - room;
      const shown = entries.slice(0, Math.max(1, Math.floor((bottom - top) / rowHeight)));
      const start = side === 'tr' ? top : (top + bottom) / 2 - (shown.length * rowHeight) / 2;
      shown.forEach((entry, i) => place(x, start + (i + 0.5) * rowHeight, entry, room - mark * 1.6));
      if (overlaps) { /* The key lies on top of the chart. */ }
      else if (side === 'l') left += room + pad;
      else right -= room + pad;
    }
  }
  const layout = child(area, 'layout', 'manualLayout');
  const manual = ['x', 'y', 'w', 'h'].map((name) => num(child(layout, name), 'val'));
  const isManual = valOf(layout, 'layoutTarget') === 'inner' && manual.every((n) => n !== undefined && n >= 0 && n <= 1);

  /** The label of a point, or nothing when the chart shows none there. */
  const labelOf = (plot: Plot, ser: Series, i: number, share?: number) => {
    const list = child(ser.el, 'dLbls') ?? child(plot.el, 'dLbls');
    const own = children(list, 'dLbl').find((el) => num(child(el, 'idx'), 'val') === i) ?? list;
    if (!own || !isOff(child(own, 'delete'))) return undefined;
    const wants = (name: string) => !isOff(child(own, name) ?? child(list, name));
    const code = value(child(own, 'numFmt') ?? child(list, 'numFmt'), 'formatCode');
    const point = ser.points.get(i);
    const text =
      joinTexts(child(own, 'tx'), 't') ||
      [
        wants('showSerName') && ser.name,
        wants('showCatName') && (labels.get(i)?.text ?? ''),
        wants('showVal') && point && (code && isUsed(point.value) ? showNumber(point.value, code) : point.text),
        wants('showPercent') && share !== undefined && showNumber(share, code && code.includes('%') ? code : '0%'),
      ].filter(Boolean).join(valOf(own, 'separator') ?? '; ');
    return text ? { text, letters: readLetters(child(own, 'txPr') ?? child(list, 'txPr'), base), position: valOf(own, 'dLblPos') ?? valOf(list, 'dLblPos') } : undefined;
  };

  // ---- Pies and rings
  if (isPie) {
    const [plot] = plots;
    if (isManual) [left, top, right, bottom] = [manual[0]! * width, manual[1]! * height, (manual[0]! + manual[2]!) * width, (manual[1]! + manual[3]!) * height];
    const isRing = plot.el.localName === 'doughnutChart';
    const outside = plot.series.some((ser) => pieLabels.some((_, i) => labelOf(plot, ser, i)?.position === 'outEnd'));
    const radius = Math.max(4, (Math.min(right - left, bottom - top) / 2) * (outside ? 0.8 : 0.95));
    const [cx, cy] = [(left + right) / 2, (top + bottom) / 2];
    const hole = isRing ? (num(child(plot.el, 'holeSize'), 'val', 1 / 100) ?? 0.5) * radius : 0;
    const rings = isRing ? plot.series : plot.series.slice(0, 1);
    rings.forEach((ser, r) => {
      const [inner, outer] = [hole + ((radius - hole) * r) / rings.length, hole + ((radius - hole) * (r + 1)) / rings.length];
      const total = [...ser.points.values()].reduce((sum, point) => sum + (isUsed(point.value) ? Math.abs(point.value) : 0), 0) || 1;
      let from = (num(child(plot.el, 'firstSliceAng'), 'val') ?? 0) - 90;
      for (let i = 0; i < slots; i++) {
        const share = Math.abs(amount(ser, i) || 0) / total;
        if (share === 0) continue;
        const to = from + share * 360;
        const middle = (((from + to) / 2) * Math.PI) / 180;
        const outline = [...around(from, to, cx, cy, outer, outer), ...(inner > 0 ? around(to, from, cx, cy, inner, inner) : share < 1 ? ([[cx, cy]] as Point[]) : [])];
        const color = pointColor(ser, i, valOf(plot.el, 'varyColors') !== '0');
        draw([outline], color, lineOf(ser.el, 'FFFFFF', child(ser.el, 'spPr', 'ln') ? 0.75 : 0.5));
        const label = labelOf(plot, ser, i, share);
        if (label) {
          const at = inner > 0 ? (inner + outer) / 2 : label.position === 'outEnd' ? outer * 1.13 : label.position === 'inEnd' ? outer * 0.82 : outer * 0.65;
          write(label.text, label.letters, cx + Math.cos(middle) * at, cy + Math.sin(middle) * at, 0.5, 0.5);
        }
        from = to;
      }
    });
    return parts;
  }

  // ---- Axes
  const isFlat = plots.some((plot) => plot.kind === 'bar' && valOf(plot.el, 'barDir') === 'bar');
  const isScatter = plots.every((plot) => plot.kind === 'scatter');
  const isHorizontal = (axis: Element) => /^[bt]$/.test(valOf(axis, 'axPos') ?? '');
  const scales = new Map<Element | undefined, Scale>();
  for (const plot of plots) {
    const axis = axisOf(plot.el, (el) => el.localName === 'valAx' && (plot.kind !== 'scatter' || !isHorizontal(el)));
    if (!scales.has(axis)) {
      const sharing = plots.filter((other) => axisOf(other.el, (el) => el === axis) || other === plot);
      const values = sharing.flatMap((other) => other.series.flatMap((_, s) => Array.from({ length: slots }, (__, i) => spanOf(other, s, i)[1]))).filter(isUsed);
      const [low, high] = values.reduce(([a, b], n) => [Math.min(a, n), Math.max(b, n)], [Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY]);
      const scale = makeScale(low, high, axis, plot.percent);
      if (plot.kind !== 'scatter' && plot.kind !== 'line' && low > 0 && num(child(axis, 'scaling', 'min'), 'val') === undefined) scale.min = 0;
      scales.set(axis, scale);
    }
    plot.scale = scales.get(axis)!;
  }
  const across = isScatter ? axisOf(plots[0].el, (el) => el.localName === 'valAx' && isHorizontal(el)) : axisOf(plots[0].el, (el) => el.localName !== 'valAx');
  const xValues = isScatter ? all.flatMap((ser) => [...ser.points.keys()].map((i) => ser.x.get(i)?.value ?? i + 1)).filter(isUsed) : [];
  const xScale = isScatter
    ? makeScale(xValues.reduce((a, b) => Math.min(a, b), Number.POSITIVE_INFINITY), xValues.reduce((a, b) => Math.max(a, b), Number.NEGATIVE_INFINITY), across, false)
    : undefined;
  const isReversed = (axis: Element | undefined) => valOf(axis, 'scaling', 'orientation') === 'maxMin';
  const isShown = (axis: Element | undefined) => !!axis && isOff(child(axis, 'delete')) && valOf(axis, 'tickLblPos') !== 'none';
  const lettersOf = (axis: Element | undefined) => readLetters(child(axis, 'txPr'), base);

  const ticksOf = ({ min, max, step }: Scale) => Array.from({ length: Math.floor((max - min) / step + 1e-6) + 1 }, (_, i) => min + i * step);
  const tickText = (scale: Scale, percent: boolean, tick: number) => {
    const fmt = child(scale.axis, 'numFmt');
    const linked = !fmt || !isOff(child(scale.axis, 'none')) || value(fmt, 'sourceLinked') === '1';
    const code = linked ? (percent ? '0%' : format) : value(fmt, 'formatCode');
    return showNumber(Math.abs(tick) < scale.step / 1e6 ? 0 : tick, percent && (!code || !code.includes('%')) ? '0%' : code);
  };
  const names = Array.from({ length: slots }, (_, i) => labels.get(i)?.text ?? String(i + 1));

  // Room for the axis labels and titles around the plot.
  const mainScale = plots[0].scale;
  const valueTexts = ticksOf(mainScale).map((tick) => tickText(mainScale, plots[0].percent, tick));
  const [upright, level] = isFlat ? [across, mainScale.axis] : [mainScale.axis, across];
  const uprightTexts = isFlat ? names : valueTexts;
  const levelLetters = lettersOf(level);
  const titles = [upright, level].map((axis) => (axis && isOff(child(axis, 'delete')) ? chartTitle(axis) : ''));
  const titleLetters = [upright, level].map((axis) => readLetters(child(axis, 'title'), { ...base, bold: true }));
  const second = [...scales.values()].find((scale) => scale !== mainScale && isShown(scale.axis));
  let isSlanted = false;
  if (isManual) {
    [left, top, right, bottom] = [manual[0]! * width, manual[1]! * height, (manual[0]! + manual[2]!) * width, (manual[1]! + manual[3]!) * height];
  } else {
    const uprightLetters = lettersOf(upright);
    if (titles[0]) left += titleLetters[0].size * 1.4;
    if (titles[1]) bottom -= titleLetters[1].size * 1.4;
    if (isShown(upright)) left += Math.min(width * 0.3, Math.max(...uprightTexts.map((text) => widthOf(text, uprightLetters)))) + 5;
    if (second && !isFlat) right -= Math.max(...ticksOf(second).map((tick) => widthOf(tickText(second, false, tick), lettersOf(second.axis)))) + 5;
    top += base.size * 0.5;
    if (isShown(level)) bottom -= levelLetters.size * 1.5;
  }
  const slotWidth = (right - left) / slots;
  const longestName = Math.max(...names.map((text) => widthOf(text, levelLetters)));
  if (!isFlat && !isScatter && isShown(level) && longestName > slotWidth) {
    const word = Math.max(...names.flatMap((text) => text.split(/\s+/).map((one) => widthOf(one, levelLetters))));
    const lines = Math.ceil((longestName * 1.15) / slotWidth);
    isSlanted = word > slotWidth || lines > 3;
    if (!isManual) bottom -= isSlanted ? Math.min(height * 0.25, longestName * 0.71) : (lines - 1) * levelLetters.size * 1.25;
  }
  if (right - left < 10 || bottom - top < 10) return undefined;

  const share = (n: number, { min, max, axis }: Scale) => {
    const at = (Math.min(max, Math.max(min, n)) - min) / (max - min);
    return isReversed(axis) ? 1 - at : at;
  };
  const valueAt = (n: number, scale: Scale) => (isFlat ? left + share(n, scale) * (right - left) : bottom - share(n, scale) * (bottom - top));
  /** Where a category is, from 0 at the first to `slots` behind the last one. */
  const slotAt = (at: number) => {
    const s = isReversed(across) ? 1 - at / slots : at / slots;
    return isFlat ? bottom - s * (bottom - top) : left + s * (right - left);
  };
  const point = (at: number, n: number, scale: Scale): Point => (isFlat ? [valueAt(n, scale), slotAt(at)] : [slotAt(at), valueAt(n, scale)]);
  const spreads = plots.every((plot) => plot.kind === 'area') || plots.some((plot) => valOf(plot.scale.axis, 'crossBetween') === 'midCat' && plot.kind !== 'bar');
  const middleOf = (i: number) => (spreads && slots > 1 ? (i * slots) / (slots - 1) : i + 0.5);

  backdrop(area, [rect(left, top, right, bottom)]);
  const grid = child(mainScale.axis, 'majorGridlines');
  const gridLine = grid && lineOf(grid, 'BFBFBF', 0.75);
  if (gridLine) {
    draw(ticksOf(mainScale).map((tick): Point[] => {
      const at = valueAt(tick, mainScale);
      return isFlat ? [[at, top], [at, bottom]] : [[left, at], [right, at]];
    }), undefined, gridLine, 1, false);
  }
  const xGrid = xScale && child(across, 'majorGridlines');
  const xAt = (n: number) => left + share(n, xScale!) * (right - left);
  const xGridLine = xGrid && lineOf(xGrid, 'BFBFBF', 0.75);
  if (xGridLine) draw(ticksOf(xScale!).map((tick): Point[] => [[xAt(tick), top], [xAt(tick), bottom]]), undefined, xGridLine, 1, false);

  // ---- The values themselves
  const drawLabel = (plot: Plot, ser: Series, i: number, [x, y]: Point, h: number, v: number) => {
    const label = labelOf(plot, ser, i);
    if (label) write(label.text, label.letters, x, y, h, v);
  };
  const afterwards: (() => void)[] = [];
  const order = { area: 0, bar: 1, line: 2, scatter: 3, pie: 4 };
  for (const plot of [...plots].sort((a, b) => order[a.kind] - order[b.kind])) {
    const { series, scale } = plot;
    const zero = Math.min(scale.max, Math.max(scale.min, 0));
    if (plot.kind === 'bar') {
      const gap = num(child(plot.el, 'gapWidth'), 'val', 1 / 100) ?? 1.5;
      const overlap = plot.stacked ? 1 : (num(child(plot.el, 'overlap'), 'val', 1 / 100) ?? 0);
      const thick = 1 / (1 + (series.length - 1) * (1 - overlap) + gap);
      series.forEach((ser, s) => {
        const line = child(ser.el, 'spPr', 'ln') && lineOf(ser.el, ser.color, 0.75);
        for (let i = 0; i < slots; i++) {
          const [from, to] = spanOf(plot, s, i);
          if (!isUsed(to)) continue;
          const start = i + (gap * thick) / 2 + s * thick * (1 - overlap);
          const [a, b] = [point(start, plot.stacked ? from : zero, scale), point(start + thick, to, scale)];
          const fill = readFill(child(ser.el, 'spPr'), look, part);
          if (from !== to || !plot.stacked) draw([rect(a[0], a[1], b[0], b[1])], fill === null ? undefined : pointColor(ser, i, varies), line || undefined, fill?.opacity ?? 1);
          const position = labelOf(plot, ser, i)?.position ?? (plot.stacked ? 'ctr' : 'outEnd');
          const middle: Point = [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
          afterwards.push(() => {
            if (position === 'ctr') drawLabel(plot, ser, i, middle, 0.5, 0.5);
            else {
              const isInside = position === 'inEnd';
              const isDown = to < 0 !== isInside;
              if (isFlat) drawLabel(plot, ser, i, [(position === 'inBase' ? a : b)[0] + (isDown ? -3 : 3), middle[1]], isDown ? 1 : 0, 0.5);
              else drawLabel(plot, ser, i, [middle[0], (position === 'inBase' ? a : b)[1] + (isDown ? 1 : -1)], 0.5, isDown ? 0 : 1);
            }
          });
        }
      });
    } else if (plot.kind === 'area') {
      [...series.keys()].reverse().forEach((s) => {
        const ser = series[s];
        const used = Array.from({ length: slots }, (_, i) => i);
        const upper = used.map((i) => point(middleOf(i), spanOf(plot, s, i)[1] || 0, scale));
        const lower = used.map((i) => point(middleOf(i), plot.stacked ? spanOf(plot, s, i)[0] : zero, scale));
        draw([[...upper, ...lower.reverse()]], ser.color, undefined, readFill(child(ser.el, 'spPr'), look, part)?.opacity ?? 1);
        used.forEach((i) => afterwards.push(() => drawLabel(plot, ser, i, upper[i], 0.5, 1)));
      });
    } else {
      const isDots = plot.kind === 'scatter';
      series.forEach((ser, s) => {
        const runs: { at: Point; i: number }[][] = [[]];
        for (const i of isDots ? [...ser.points.keys()] : Array.from({ length: slots }, (_, at) => at)) {
          const to = isDots ? amount(ser, i) : spanOf(plot, s, i)[1];
          // A missing value leaves a gap in the line.
          if (!ser.points.has(i) || !isUsed(to)) runs.push([]);
          else runs[runs.length - 1].push({ at: isDots ? [xAt(ser.x.get(i)?.value || i + 1), valueAt(to, scale)] : point(middleOf(i), to, scale), i });
        }
        const line = valOf(plot.el, 'scatterStyle') === 'marker' ? undefined : lineOf(ser.el, ser.color, 2.25);
        const isSmooth = child(ser.el, 'smooth') ? !isOff(child(ser.el, 'smooth')) : false;
        const paths = runs.filter((run) => run.length > 1).map((run) => {
          const at = run.map((p) => p.at);
          if (!isSmooth) return at;
          return at.flatMap((p, i): Point[] => {
            if (i === 0) return [p];
            const [before, last, next] = [at[i - 2] ?? at[i - 1], at[i - 1], at[i + 1] ?? p];
            return curve(last, [last[0] + (p[0] - before[0]) / 6, last[1] + (p[1] - before[1]) / 6], [p[0] - (next[0] - last[0]) / 6, p[1] - (next[1] - last[1]) / 6], p);
          });
        });
        if (line && paths.length > 0) draw(paths, undefined, line, 1, false);
        const marker = child(ser.el, 'marker');
        const symbol = valOf(marker, 'symbol');
        const hasMarkers = symbol !== 'none' && (isDots || !!symbol || !isOff(child(plot.el, 'marker')));
        const size = (num(child(marker, 'size'), 'val') ?? 5) / 2 + 0.5;
        const color = readFill(child(marker, 'spPr'), look, part)?.color ?? ser.color;
        for (const { at: [x, y], i } of runs.flat()) {
          if (hasMarkers) {
            const outline: Point[] =
              symbol === 'square' ? rect(x - size, y - size, x + size, y + size)
                : symbol === 'triangle' ? [[x, y - size], [x + size, y + size], [x - size, y + size]]
                  : symbol === 'diamond' ? [[x, y - size], [x + size, y], [x, y + size], [x - size, y]]
                    : around(0, 360, x, y, size, size);
            draw([outline], color);
          }
          const position = labelOf(plot, ser, i)?.position ?? 'r';
          afterwards.push(() =>
            position === 't' ? drawLabel(plot, ser, i, [x, y - size - 1], 0.5, 1)
              : position === 'b' ? drawLabel(plot, ser, i, [x, y + size + 1], 0.5, 0)
                : position === 'ctr' ? drawLabel(plot, ser, i, [x, y], 0.5, 0.5)
                  : position === 'l' ? drawLabel(plot, ser, i, [x - size - 2, y], 1, 0.5)
                    : drawLabel(plot, ser, i, [x + size + 2, y], 0, 0.5)
          );
        }
      });
    }
  }
  afterwards.forEach((label) => label());

  // ---- Axis lines and labels
  const axisLine = (axis: Element | undefined, from: Point, to: Point) => {
    const line = axis && isOff(child(axis, 'delete')) && lineOf(axis, '868686', 0.75);
    if (line) draw([[from, to]], undefined, line, 1, false);
  };
  const base0 = valueAt(Math.min(mainScale.max, Math.max(mainScale.min, 0)), mainScale);
  if (isFlat) {
    axisLine(across, [base0, top], [base0, bottom]);
    axisLine(mainScale.axis, [left, bottom], [right, bottom]);
  } else {
    axisLine(across, [left, base0], [right, base0]);
    axisLine(mainScale.axis, [left, top], [left, bottom]);
  }
  const writeValues = (scale: Scale, percent: boolean, x: number, h: number) => {
    if (!isShown(scale.axis)) return;
    const letters = lettersOf(scale.axis);
    for (const tick of ticksOf(scale)) {
      const at = valueAt(tick, scale);
      if (isFlat) write(tickText(scale, percent, tick), letters, at, bottom + 3, 0.5, 0);
      else write(tickText(scale, percent, tick), letters, x, at, h, 0.5);
    }
  };
  writeValues(mainScale, plots[0].percent, left - 4, 1);
  if (second && !isFlat) {
    axisLine(second.axis, [right, top], [right, bottom]);
    writeValues(second, false, right + 4, 0);
  }
  if (xScale && isShown(across)) {
    for (const tick of ticksOf(xScale)) write(tickText(xScale, false, tick), levelLetters, xAt(tick), bottom + 3, 0.5, 0);
  } else if (isShown(across)) {
    const letters = lettersOf(across);
    const [length, need] = isFlat ? [bottom - top, letters.size * 1.2] : [right - left, isSlanted ? letters.size * 1.3 : 0];
    const every = num(child(across, 'tickLblSkip'), 'val') ?? Math.max(1, Math.ceil((need * slots) / length));
    names.forEach((text, i) => {
      if (i % every !== 0) return;
      const at = slotAt(middleOf(i));
      if (isFlat) write(text, letters, left - 4, at, 1, 0.5, Math.max(20, left - pad - 4));
      else if (!isSlanted) write(text, letters, at, bottom + 3, 0.5, 0, slotWidth * (spreads ? 1 : 0.98));
      else {
        const size = Math.min(widthOf(text, letters) * 1.15, height * 0.35);
        const reach = (size / 2) * Math.SQRT1_2;
        write(text, letters, at - reach + size / 2, bottom + 4 + reach + letters.size * 0.3, 1, 0.5, size, -45);
      }
    });
  }
  if (titles[0]) write(titles[0], titleLetters[0], pad + titleLetters[0].size * 0.6, (top + bottom) / 2, 0.5, 0.5, bottom - top, -90);
  if (titles[1]) write(titles[1], titleLetters[1], (left + right) / 2, (legend && valOf(legend, 'legendPos') === 'b' ? bottom + levelLetters.size * 1.7 + titleLetters[1].size * 1.3 : height - pad), 0.5, 1, right - left);
  return parts;
}
