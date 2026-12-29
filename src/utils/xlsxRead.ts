import type JSZip from 'jszip';
import type * as XLSX from 'xlsx';
import {
  type Block, type Border, type Borders, type Cell, type Drawing, type Inline, type ParagraphStyle, type Part, type RunStyle,
  type Section, type TableBlock, type WordDocument,
  BASE_PARAGRAPH, BASE_RUN, addTextTo, attribute, child, children, descendants, readAdjustments, readPart,
} from './docxRead';
import { drawChart } from './officeChart';
import { type Look, OFFICE_COLORS, PT, flag, mix, num, readColor, readFill, readThemeColors, value } from './officeLook';
import { type Point, isOpenShape, shapePaths } from './officeShapes';
import { splitColumns } from './spreadsheetCells';

// Reads the looks of an Excel (.xlsx) workbook (fonts, colours, borders, alignment, merged cells, pictures and
// charts) into the tables that docxToPdf.ts turns into pages. The text of each cell comes from spreadsheetCells.ts.

/** Larger workbooks are printed as plain tables, which is much faster. */
const MAX_CELLS = 60_000;
/** Paper sizes by Excel's number, in points. */
const PAPERS: Record<string, [number, number]> = {
  1: [612, 792], 3: [792, 1224], 5: [612, 1008], 7: [522, 756], 8: [841.9, 1190.6], 9: [595.3, 841.9], 11: [419.5, 595.3], 13: [515.9, 728.5],
};
const INDEXED = (
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF ' +
  '800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF ' +
  '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 ' +
  '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'
).split(' ');
const THEME_ORDER = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const NAMED: Record<string, string> = {
  black: '000000', blue: '0000FF', cyan: '00FFFF', green: '00FF00', magenta: 'FF00FF', red: 'FF0000', white: 'FFFFFF', yellow: 'FFFF00',
};
const LINES: Record<string, [width: number, style: string]> = {
  hair: [0.25, 'dotted'], thin: [0.5, 'single'], medium: [1.25, 'single'], thick: [2, 'single'], double: [0.5, 'double'],
  dotted: [0.5, 'dotted'], dashed: [0.5, 'dashed'], dashDot: [0.5, 'dashed'], dashDotDot: [0.5, 'dashed'],
  mediumDashed: [1.25, 'dashed'], mediumDashDot: [1.25, 'dashed'], mediumDashDotDot: [1.25, 'dashed'], slantDashDot: [1.25, 'dashed'],
};
const SHARES: Record<string, number> = { gray125: 0.125, gray0625: 0.0625, lightGray: 0.25, mediumGray: 0.5, darkGray: 0.75 };
const EDGES = ['left', 'right', 'top', 'bottom'] as const;

interface CellLook {
  font: RunStyle;
  fill?: string;
  borders: Borders;
  align?: string;
  vertical: string;
  wrap: boolean;
  shrink: boolean;
  indent: number;
  rotation: number;
}

/** Roughly how wide a text is; the real fonts are only loaded later. */
function guessWidth(text: string, { font, size, bold }: RunStyle): number {
  let units = 0;
  for (const letter of text) units += /[iljtfrI.,;:'! |()\-/]/.test(letter) ? 0.3 : /[A-ZĐ@%&]/.test(letter) ? 0.64 : /[mwMW]/.test(letter) ? 0.82 : 0.507;
  return units * size * (bold ? 1.05 : 1) * (/arial|helvetica|verdana|tahoma|segoe/i.test(font) ? 1.1 : 1);
}

/** Gives nothing when no cell has a look of its own or the workbook is too large; a plain table then reads better. */
export async function readSheetsForPdf(zip: JSZip, workbook: XLSX.WorkBook, pageNumbers: boolean): Promise<{ doc: WordDocument; hasRules: boolean } | undefined> {
  const main = await readPart(zip, 'xl/workbook.xml');
  const related = (part: Part, name: RegExp) => [...part.rels.values()].find((rel) => !rel.external && name.test(rel.target))?.target;
  const stylesPath = related(main, /\/styles\.xml$/);
  if (!main.root || !stylesPath) return undefined;
  const styles = (await readPart(zip, stylesPath)).root;
  const theme = await readPart(zip, related(main, /\/theme\/[^/]+$/) ?? '');
  const colors = { ...OFFICE_COLORS, ...readThemeColors(theme.root) };
  const look: Look = { colors, names: { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }, theme };
  const palette = styles ? descendants(styles, 'indexedColors')[0] : undefined;
  const indexed = palette ? children(palette).map((el) => (value(el, 'rgb') ?? '').slice(-6)) : INDEXED;

  const readTint = (el: Element | undefined): string | undefined => {
    const index = num(el, 'indexed');
    const base = value(el, 'rgb')?.slice(-6) ?? colors[THEME_ORDER[num(el, 'theme') ?? -1]] ?? (index === undefined ? undefined : indexed[index]);
    const tint = num(el, 'tint') ?? 0;
    return base && /^[0-9a-f]{6}$/i.test(base) ? mix(base, tint < 0 ? '000000' : 'FFFFFF', 1 - Math.min(1, Math.abs(tint))) : undefined;
  };
  const readFont = (el: Element | undefined, base: RunStyle): RunStyle => {
    const isOn = (name: string) => {
      const found = child(el, name);
      return !!found && !/^(0|false|none)$/.test(value(found, 'val') ?? '');
    };
    const vertical = value(child(el, 'vertAlign'), 'val');
    return {
      ...base,
      font: value(child(el, 'name') ?? child(el, 'rFont'), 'val') ?? base.font,
      size: num(child(el, 'sz'), 'val') ?? base.size,
      bold: isOn('b'), italic: isOn('i'), underline: isOn('u'), strike: isOn('strike'),
      color: readTint(child(el, 'color')),
      vertical: vertical === 'superscript' || vertical === 'subscript' ? vertical : undefined,
    };
  };
  const list = (name: string) => children(child(styles, name));
  const fonts = list('fonts').map((el) => readFont(el, { ...BASE_RUN, font: 'Calibri', size: 11 }));
  const plainFont = fonts[0] ?? { ...BASE_RUN, font: 'Calibri', size: 11 };
  const fills = list('fills').map((el): string | undefined => {
    const pattern = child(el, 'patternFill');
    const stops = children(child(el, 'gradientFill')).map((stop) => readTint(child(stop, 'color')));
    // shortcut: colours that run into each other show as their average.
    if (stops[0]) return mix(stops[0], stops[stops.length - 1] ?? stops[0], 0.5);
    const kind = value(pattern, 'patternType') ?? 'none';
    if (kind === 'none') return undefined;
    const front = readTint(child(pattern, 'fgColor'));
    return kind === 'solid' ? front : mix(front ?? '000000', readTint(child(pattern, 'bgColor')) ?? 'FFFFFF', SHARES[kind] ?? 0.35);
  });
  const borders = list('borders').map((el): Borders => {
    const found: Borders = {};
    for (const edge of EDGES) {
      const side = child(el, edge) ?? child(el, edge === 'left' ? 'start' : edge === 'right' ? 'end' : edge);
      const line = LINES[value(side, 'style') ?? ''];
      if (line) found[edge] = { width: line[0], style: line[1], color: readTint(child(side, 'color')) ?? '000000', space: 0 };
    }
    return found;
  });
  const looks = list('cellXfs').map((el): CellLook => {
    const align = child(el, 'alignment');
    return {
      font: fonts[num(el, 'fontId') ?? 0] ?? plainFont,
      fill: fills[num(el, 'fillId') ?? 0],
      borders: borders[num(el, 'borderId') ?? 0] ?? {},
      align: value(align, 'horizontal'),
      vertical: value(align, 'vertical') ?? 'bottom',
      wrap: flag(align, 'wrapText') || /^(justify|distributed)$/.test(value(align, 'horizontal') ?? ''),
      shrink: flag(align, 'shrinkToFit'),
      indent: num(align, 'indent') ?? 0,
      rotation: num(align, 'textRotation') ?? 0,
    };
  });
  const plain: CellLook = looks[0] ?? { font: plainFont, borders: {}, vertical: 'bottom', wrap: false, shrink: false, indent: 0, rotation: 0 };

  const doc: WordDocument = {
    blocks: [], notes: new Map(), endnotes: [], texts: [], pictures: new Set(), embeddedFonts: new Map(), fontKinds: new Map(),
    tabWidth: 36, compatibility: 15, evenAndOdd: false, leftOut: { equations: 0, drawings: 0 },
  };
  const paragraph = (inlines: Inline[], mark: RunStyle, style: Partial<ParagraphStyle> = {}): Block => ({
    kind: 'paragraph', style: { ...BASE_PARAGRAPH, widowControl: false, ...style }, inlines, mark,
  });
  let hasLook = false;
  let hasRules = false;
  let cellCount = 0;

  const visible = children(child(main.root, 'sheets')).filter((_, i) => !workbook.Workbook?.Sheets?.[i]?.Hidden);
  for (const entry of visible) {
    const name = value(entry, 'name') ?? '';
    const cells = workbook.Sheets[name];
    const path = main.rels.get(attribute(entry, 'id', 'r') ?? '')?.target ?? '';
    const xml = await zip.file(path)?.async('string');
    if (!cells || !xml) continue;

    // ---- Which look every cell has. The cells are read without a parser, as there can be very many.
    const styleOf = new Map<string, number>();
    const rowInfo = new Map<number, { height?: number; hidden: boolean; style?: number }>();
    const attr = (text: string, wanted: string) => new RegExp(`(?:^|\\s)${wanted}="([^"]*)"`).exec(text)?.[1];
    let r = -1;
    let c = -1;
    for (const [, tag, rest] of xml.matchAll(/<(?:\w+:)?(row|c)(\s[^>]*?)?\/?>/g)) {
      const at = attr(rest ?? '', 'r');
      const style = attr(rest ?? '', 's');
      if (tag === 'row') {
        r = at ? Number(at) - 1 : r + 1;
        c = -1;
        const height = attr(rest ?? '', 'ht');
        rowInfo.set(r, {
          height: height ? Number(height) : undefined, hidden: /\shidden="(1|true)"/.test(rest ?? ''),
          style: /\scustomFormat="(1|true)"/.test(rest ?? '') && style ? Number(style) : undefined,
        });
      } else {
        c = at ? [...at.replace(/\d+/, '')].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0) - 1 : c + 1;
        styleOf.set(`${r},${c}`, Number(style ?? 0));
      }
    }
    // The rest of the sheet is small.
    zip.file(path, xml.replace(/<((?:\w+:)?sheetData)\b[^>]*>[\s\S]*<\/\1>/, ''));
    const sheet = await readPart(zip, path);
    if (!sheet.root) continue;
    hasRules ||= !!child(sheet.root, 'conditionalFormatting');
    const columnInfo = children(child(sheet.root, 'cols')).map((el) => ({
      from: (num(el, 'min') ?? 1) - 1, to: (num(el, 'max') ?? 1) - 1, hidden: flag(el, 'hidden'), width: num(el, 'width'), style: num(el, 'style'),
    }));
    const format = child(sheet.root, 'sheetFormatPr');
    const toPoints = (letters: number) => Math.trunc(letters * 7 + 0.5) * 0.75;
    const infoOf = (column: number) => columnInfo.find(({ from, to }) => column >= from && column <= to);
    const widthOf = (column: number) => {
      const info = infoOf(column);
      return info?.hidden ? 0 : toPoints(info?.width ?? num(format, 'defaultColWidth') ?? (num(format, 'baseColWidth') ?? 8) + 1.14);
    };
    const defaultHeight = num(format, 'defaultRowHeight') ?? 15;
    const heightOf = (row: number) => (rowInfo.get(row)?.hidden ? 0 : (rowInfo.get(row)?.height ?? defaultHeight));
    const lookOf = (row: number, column: number): CellLook =>
      looks[styleOf.get(`${row},${column}`) ?? rowInfo.get(row)?.style ?? infoOf(column)?.style ?? 0] ?? plain;

    // ---- Excel tables, which bring their own colours
    const tables: { r1: number; c1: number; r2: number; c2: number; head: number; total: number; accent: string; filled: boolean; stripes: boolean }[] = [];
    const range = (text: string | undefined) => {
      const found = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(text ?? '');
      if (!found) return undefined;
      const column = (letters: string) => [...letters].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0) - 1;
      return { r1: Number(found[2]) - 1, c1: column(found[1]), r2: Number(found[4] ?? found[2]) - 1, c2: column(found[3] ?? found[1]) };
    };
    for (const rel of sheet.rels.values()) {
      if (rel.external || !/\/tables\/[^/]+$/.test(rel.target)) continue;
      const table = (await readPart(zip, rel.target)).root;
      const info = child(table, 'tableStyleInfo');
      const [, group, digits] = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(value(info, 'name') ?? '') ?? [];
      const area = range(value(table, 'ref'));
      if (!group || !area) continue;
      const accent = (Number(digits) - 1) % 7;
      tables.push({
        ...area, head: num(table, 'headerRowCount') ?? 1, total: num(table, 'totalsRowCount') ?? 0,
        accent: accent === 0 ? '404040' : colors[`accent${accent}`],
        filled: group !== 'Light' || (Number(digits) > 7 && Number(digits) < 15), stripes: flag(info, 'showRowStripes'),
      });
    }
    /** What the Excel table around a cell adds to it. */
    const tableLook = (row: number, column: number): { fill?: string; font?: Partial<RunStyle>; borders?: Borders } => {
      const table = tables.find((t) => row >= t.r1 && row <= t.r2 && column >= t.c1 && column <= t.c2);
      if (!table) return {};
      const line: Border = { width: 0.5, color: mix(table.accent, 'FFFFFF', 0.6), style: 'single', space: 0 };
      const edges: Borders = { top: line, bottom: line, ...(column === table.c1 && { left: line }), ...(column === table.c2 && { right: line }) };
      if (row < table.r1 + table.head)
        return { fill: table.filled ? table.accent : undefined, font: { bold: true, ...(table.filled && { color: 'FFFFFF' }) }, borders: edges };
      if (row > table.r2 - table.total) return { font: { bold: true }, borders: edges };
      const isStripe = table.stripes && (row - table.r1 - table.head) % 2 === 0;
      return { fill: isStripe ? mix(table.accent, 'FFFFFF', 0.2) : undefined, borders: edges };
    };

    // ---- How far the sheet goes
    const end = { r: -1, c: -1 };
    const reach = (row: number, column: number) => {
      end.r = Math.max(end.r, row);
      end.c = Math.max(end.c, column);
    };
    const textAt = (row: number, column: number) => {
      const cell = cells[toAddress(row, column)] as XLSX.CellObject | undefined;
      return cell ? String(cell.w ?? cell.v ?? '') : '';
    };
    for (const address of Object.keys(cells)) {
      const at = address.startsWith('!') ? undefined : range(address);
      if (at && textAt(at.r1, at.c1).trim()) reach(at.r1, at.c1);
    }
    const lastText = { ...end };
    let ownBorders = false;
    for (const [key, style] of styleOf) {
      const cellLook = looks[style] ?? plain;
      if (!cellLook.fill && EDGES.every((edge) => !cellLook.borders[edge])) continue;
      const [row, column] = key.split(',').map(Number);
      // Stray looks far away from the text are left out, or they would add empty pages.
      if (row > lastText.r + 100 || column > lastText.c + 10) continue;
      ownBorders ||= EDGES.some((edge) => cellLook.borders[edge]);
      reach(row, column);
    }
    ownBorders ||= tables.length > 0;

    // ---- Pictures, charts and text boxes
    const columnAt = (column: number) => Array.from({ length: column }, (_, i) => widthOf(i)).reduce((sum, w) => sum + w, 0);
    const drawings: { row: number; column: number; x: number; y: number; drawing: Drawing }[] = [];
    const drawingPath = related(sheet, /\/drawings\/[^/]+\.xml$/);
    const canvas = drawingPath ? await readPart(zip, drawingPath) : undefined;
    for (const frame of children(canvas?.root)) {
      const spot = (corner: Element | undefined) => ({
        row: Number(child(corner, 'row')?.textContent ?? 0), y: Number(child(corner, 'rowOff')?.textContent ?? 0) * PT,
        column: Number(child(corner, 'col')?.textContent ?? 0), x: Number(child(corner, 'colOff')?.textContent ?? 0) * PT,
      });
      const from = spot(child(frame, 'from'));
      const ext = child(frame, 'ext');
      let [width, height] = [num(ext, 'cx', PT) ?? 0, num(ext, 'cy', PT) ?? 0];
      const to = child(frame, 'to');
      if (to) {
        const stop = spot(to);
        width = columnAt(stop.column) + stop.x - columnAt(from.column) - from.x;
        height = stop.y - from.y;
        for (let row = from.row; row < stop.row && row < from.row + 5000; row++) height += heightOf(row);
      }
      if (width < 1 || height < 1 || from.row > lastText.r + 500) continue;
      const parts = await readObject(frame, canvas!, width, height);
      if (!parts) {
        if (child(frame, 'sp') || child(frame, 'grpSp') || child(frame, 'graphicFrame') || child(frame, 'pic') || child(frame, 'AlternateContent')) doc.leftOut.drawings += 1;
        continue;
      }
      drawings.push({
        ...from,
        drawing: {
          kind: 'drawing', width, height, parts,
          anchor: { xFrom: 'column', x: 0, yFrom: 'paragraph', y: from.y, wrap: 'none', behind: false, gap: [0, 0, 0, 0] },
        },
      });
      // Room for all of it, below and to the right of the cells.
      let [row, column] = [from.row, from.column];
      for (let left = height + from.y; left > 0.5 && row < from.row + 5000; row++) left -= heightOf(row);
      for (let left = width + from.x; left > 0.5 && column < from.column + 200; column++) left -= widthOf(column);
      reach(row - 1, column - 1);
    }
    if (end.r < 0) continue;

    // ---- Page
    const setup = child(sheet.root, 'pageSetup');
    const inches = (side: string, usual: number) => (num(child(sheet.root, 'pageMargins'), side) ?? usual) * 72;
    const margins = {
      left: inches('left', 0.7), right: inches('right', 0.7), top: inches('top', 0.75), bottom: inches('bottom', 0.75),
      header: inches('header', 0.3), footer: inches('footer', 0.3),
    };
    const paper = PAPERS[value(setup, 'paperSize') ?? '9'] ?? PAPERS[9];
    const columns = Array.from({ length: end.c + 1 }, (_, i) => i).filter((i) => widthOf(i) > 0);
    const rows = Array.from({ length: end.r + 1 }, (_, i) => i).filter((i) => !rowInfo.get(i)?.hidden);
    cellCount += columns.length * rows.length;
    if (cellCount > MAX_CELLS) return undefined;
    if (columns.length === 0 || rows.length === 0) continue;

    // Numbers never break over lines, so their columns have to be wide enough for them.
    const widths = new Map(columns.map((column) => [column, widthOf(column)]));
    const merges = (cells['!merges'] ?? []).filter(({ s, e }) => s.r <= end.r && s.c <= end.c && (e.r > s.r || e.c > s.c));
    const covered = new Map<string, XLSX.Range>();
    for (const merge of merges) {
      for (let row = merge.s.r; row <= Math.min(merge.e.r, end.r); row++) {
        for (let column = merge.s.c; column <= Math.min(merge.e.c, end.c); column++) covered.set(`${row},${column}`, merge);
      }
    }
    for (const row of rows) {
      for (const column of columns) {
        const cell = cells[toAddress(row, column)] as XLSX.CellObject | undefined;
        if (!cell || covered.has(`${row},${column}`)) continue;
        const { font, shrink, wrap, rotation, borders: lines } = lookOf(row, column);
        if (shrink || rotation) continue;
        const isNumber = cell.t === 'n';
        // Excel cuts off a text that the next cell leaves no room for. A little more room shows most of them.
        if (!isNumber && (wrap || (!textAt(row, column + 1).trim() && EDGES.every((side) => !lines[side])))) continue;
        const most = isNumber ? 150 : widthOf(column) * 1.4;
        widths.set(column, Math.max(widths.get(column)!, Math.min(most, guessWidth(textAt(row, column).trim(), font) * 1.03 + 4)));
      }
    }
    // A long text at the right edge goes on over the empty cells that follow, up to the edge of the paper.
    const sum = (items: number[]) => items.reduce((total, w) => total + w, 0);
    const total0 = sum([...widths.values()]);
    const isWide = value(setup, 'orientation') === 'landscape' || (!value(setup, 'orientation') && total0 * 0.8 > paper[0] - margins.left - margins.right);
    const [pageWidth, pageHeight] = isWide ? [Math.max(...paper), Math.min(...paper)] : paper;
    const available = Math.max(72, pageWidth - margins.left - margins.right);
    let beyond = 0;
    for (const row of rows) {
      let at = columns.length - 1;
      while (at >= 0 && !textAt(row, columns[at]).trim() && !covered.has(`${row},${columns[at]}`)) at -= 1;
      if (at < 0 || covered.has(`${row},${columns[at]}`)) continue;
      const cell = cells[toAddress(row, columns[at])] as XLSX.CellObject | undefined;
      const own = lookOf(row, columns[at]);
      if (cell?.t !== 's' || own.wrap || own.rotation || (own.align && !/^(left|general|center)$/.test(own.align))) continue;
      beyond = Math.max(beyond, guessWidth(textAt(row, columns[at]), own.font) + 4 - sum(columns.slice(at).map((column) => widths.get(column)!)));
    }
    beyond = Math.min(beyond, available - total0);
    if (beyond > 4) {
      columns.push(end.c + 1);
      widths.set(end.c + 1, beyond);
    }
    const total = sum([...widths.values()]);
    const fitsPages = flag(child(sheet.root, 'sheetPr', 'pageSetUpPr'), 'fitToPage');
    let scale = fitsPages ? 1 : Math.min(2, Math.max(0.1, (num(setup, 'scale') ?? 100) / 100));
    if (fitsPages && (num(setup, 'fitToWidth') ?? 1) > 0) scale = Math.min(scale, ((num(setup, 'fitToWidth') ?? 1) * available) / total);
    if (fitsPages && (num(setup, 'fitToHeight') ?? 1) > 0) {
      const room = (num(setup, 'fitToHeight') ?? 1) * (pageHeight - margins.top - margins.bottom);
      scale = Math.min(scale, room / (sum(rows.map(heightOf)) + 1));
    }
    // Slightly smaller letters if that is enough to keep all columns on one page.
    if (total * scale > available && total * 0.6 <= available) scale = Math.min(scale, available / total);
    scale = Math.max(scale, 0.25);
    columns.forEach((column) => widths.set(column, Math.min(available, widths.get(column)! * scale)));
    const wide = columns.map((column) => widths.get(column)!);
    const parts = sum(wide) > available + 0.5 ? splitColumns(wide, available).map((part) => part.map((i) => columns[i])) : [columns];

    // ---- Heading rows: those that the author repeats on every page or keeps in view while scrolling
    const titles = workbook.Workbook?.Names?.find((n) => n.Name === '_xlnm.Print_Titles' && workbook.SheetNames[n.Sheet ?? -1] === name);
    const titleRows = /\$(\d+):\$(\d+)/.exec(titles?.Ref ?? '');
    const pane = descendants(sheet.root, 'pane')[0];
    const frozen = /^frozen/.test(value(pane, 'state') ?? '') ? (num(pane, 'ySplit') ?? 0) : 0;
    // Only rows at the top can be repeated here.
    const headTo = titleRows ? Number(titleRows[2]) : frozen;
    const isHead = (row: number) => row < headTo && sum(rows.filter((other) => other < headTo).map(heightOf)) * scale < pageHeight / 4;

    const showsGrid = !ownBorders && value(descendants(sheet.root, 'sheetView')[0], 'showGridLines') !== '0';
    const grid: Border = { width: 0.4, color: 'D9D9D9', style: 'single', space: 0 };
    hasLook ||= ownBorders || merges.length > 0 || drawings.length > 0;

    const fontCache = new Map<string, RunStyle>();
    /** One style object for equal looks, so that neighbouring letters stay together. */
    const sized = (font: RunStyle, extra: Partial<RunStyle> = {}): RunStyle => {
      const style = { ...font, ...extra, size: (extra.size ?? font.size) * scale };
      const key = JSON.stringify(style);
      if (!fontCache.has(key)) fontCache.set(key, style);
      return fontCache.get(key)!;
    };

    const makeCell = (row: number, from: number, to: number, span: number, merge: XLSX.Range | undefined, shown: string, inner: number): Cell => {
      const own = merge ? lookOf(merge.s.r, merge.s.c) : lookOf(row, from);
      const extra = tableLook(row, from);
      const edge = (side: 'left' | 'right' | 'top' | 'bottom', column: number) =>
        lookOf(row, column).borders[side] ?? tableLook(row, column).borders?.[side] ?? (showsGrid && column <= end.c ? grid : undefined);
      const isTop = !merge || row === merge.s.r || !rows.includes(row - 1);
      const isEnd = !merge || row === merge.e.r || row === end.r;
      const lines: Borders = {
        left: edge('left', from), right: edge('right', to), top: isTop ? edge('top', from) : null, bottom: isEnd ? edge('bottom', to) : null,
      };
      for (const side of EDGES) if (lines[side]) lines[side] = { ...lines[side]!, width: Math.max(0.25, lines[side]!.width * Math.min(1, scale)) };
      const cell = cells[toAddress(row, from)] as XLSX.CellObject | undefined;
      const sidePad = 1.5 * scale;
      const result: Cell = {
        blocks: [], span, background: own.fill ?? extra.fill, borders: lines,
        margins: { top: 0, bottom: 0, left: sidePad, right: sidePad },
        align: own.vertical === 'center' || own.vertical === 'distributed' ? 'center' : own.vertical === 'bottom' ? 'bottom' : 'top',
      };
      if (!shown.trim()) return result;
      // Only these pages can show Chinese letters, emoji and the like.
      hasLook ||= /[\u2190-\uffff]/.test(shown) || !!own.fill || !!own.align || own.font.bold || own.font.italic || (!!own.font.color && own.font.color !== '000000');

      const kind = own.align && own.align !== 'general' ? own.align : cell?.t === 'n' ? 'right' : cell?.t === 'b' ? 'center' : 'left';
      const align = /^center/.test(kind) ? 'center' : kind === 'right' ? 'right' : kind === 'justify' || kind === 'distributed' ? 'both' : 'left';
      const indent = own.indent * 6.75 * scale;
      let font = sized(own.font, { ...extra.font, color: extra.font?.color ?? own.font.color });
      // A number format can bring its own colour, such as red for less than zero.
      if (cell?.t === 'n') {
        const sections = String(cell.z ?? '').split(';');
        const at = Number(cell.v) < 0 ? 1 : Number(cell.v) === 0 ? 2 : 0;
        const named = NAMED[/\[(black|blue|cyan|green|magenta|red|white|yellow)\]/i.exec(sections[at] ?? sections[0])?.[1].toLowerCase() ?? ''];
        if (named) font = { ...font, color: named };
      }
      const text = own.wrap ? shown.replace(/\r\n?/g, '\n') : shown.replace(/[\r\n]+/g, ' ');
      if (own.shrink && !own.wrap) font = { ...font, size: font.size * Math.min(1, Math.max(0.3, (inner - 3) / guessWidth(text.trim(), font))) };
      const target = cell?.l?.Target;
      const link = target && /^(https?|mailto):/i.test(target) ? target : undefined;
      if (link) font = { ...font, link };
      const paragraphs: Inline[][] = [[]];
      const add = (part: string, style: RunStyle) =>
        part.split('\n').forEach((line, i) => {
          if (i > 0) paragraphs.push([]);
          addTextTo(doc, paragraphs[paragraphs.length - 1], line, style);
        });
      const runs = cell?.t === 's' && !own.shrink ? readRuns(cell.r) : undefined;
      if (runs) {
        for (const run of runs) {
          const part = own.wrap ? run.text.replace(/\r\n?/g, '\n') : run.text.replace(/[\r\n]+/g, ' ');
          add(part, run.look ? { ...sized(readFont(run.look, own.font)), link } : font);
        }
      } else {
        // Numbers stay on one line.
        add(cell?.t === 'n' ? text.trim().replace(/ /g, '\u00a0') : kind === 'left' ? text.trimEnd() : text.trim(), font);
      }
      result.blocks = paragraphs.map((inlines) => paragraph(inlines, font, { align, left: align === 'right' ? 0 : indent, right: align === 'right' ? indent : 0 }));
      if (own.rotation === 255 || (own.rotation >= 45 && own.rotation <= 90)) result.turned = 'up';
      else if (own.rotation >= 135 && own.rotation <= 180) result.turned = 'down';
      return result;
    };
    const readRuns = (raw: unknown): { text: string; look?: Element }[] | undefined => {
      if (typeof raw !== 'string' || !/<(\w+:)?r>/.test(raw)) return undefined;
      const root = new DOMParser().parseFromString(`<a xmlns:x="x">${raw}</a>`, 'text/xml').documentElement;
      const runs = descendants(root, 'r').map((run) => ({ text: child(run, 't')?.textContent ?? '', look: child(run, 'rPr') }));
      return runs.some(({ text }) => text) ? runs : undefined;
    };

    const section = (first: boolean): Section => ({
      kind: 'section', type: 'nextPage', width: pageWidth, height: pageHeight, margins, columns: 1, columnGap: 0, numberFormat: 'decimal',
      titlePage: false, frame: { borders: {}, fromPage: true, pages: '' }, firstPageNumber: first && doc.blocks.length === 0 ? 1 : undefined,
      headers: { default: edgeText('oddHeader') }, footers: { default: edgeText('oddFooter') },
    });
    const edgeText = (which: 'oddHeader' | 'oddFooter'): Block[] => {
      const small: RunStyle = { ...plainFont, size: 9, color: '64748B' };
      const line = (inlines: Inline[], align = 'left') => [paragraph(inlines, small, { align })];
      const written = child(sheet.root, 'headerFooter', which)?.textContent ?? '';
      if (!written.trim()) {
        const inlines: Inline[] = [];
        if (which === 'oddHeader' && visible.length > 1) {
          addTextTo(doc, inlines, name, small);
          return line(inlines);
        }
        if (which === 'oddFooter' && pageNumbers) {
          addTextTo(doc, inlines, 'Page of 0123456789', small);
          const said = (text: string): Inline => ({ kind: 'text', text, style: small });
          return line([said('Page '), { kind: 'field', name: 'PAGE', style: small }, said(' of '), { kind: 'field', name: 'NUMPAGES', style: small }], 'center');
        }
        return [];
      }
      // "&L", "&C" and "&R" start the left, middle and right part.
      const lines: Inline[][] = [];
      let font: RunStyle = { ...plainFont };
      let stop: 'left' | 'center' | 'right' = 'center';
      let at = 0;
      const put = (inline: Inline) => (lines[at] ??= []).push(inline);
      let isNew = true;
      const say = (text: string) =>
        text.split(/\r\n?|\n/).forEach((part, i) => {
          if (i > 0) [at, isNew] = [at + 1, true];
          if (!part) return;
          if (isNew && stop !== 'left') put({ kind: 'tab', style: font, stop });
          isNew = false;
          addTextTo(doc, (lines[at] ??= []), part, font);
        });
      const now = new Date();
      for (const [code, field] of (/^&[LCR]/.test(written) ? written : `&C${written}`).matchAll(/&("[^"]*"|K[0-9A-F]{6}|K\d\d[+-]\d{3}|\d+|[A-Z&])|[^&]+/gi)) {
        if (!field) say(code);
        else if (/^[LCR]$/.test(field)) {
          stop = field === 'L' ? 'left' : field === 'C' ? 'center' : 'right';
          [font, at, isNew] = [{ ...plainFont }, 0, true];
        } else if (field === 'P' || field === 'N') {
          if (isNew && stop !== 'left') put({ kind: 'tab', style: font, stop });
          isNew = false;
          doc.texts.push({ text: '0123456789', style: font });
          put({ kind: 'field', name: field === 'P' ? 'PAGE' : 'NUMPAGES', style: font });
        } else if (field === 'A') say(name);
        else if (field === '&') say('&');
        else if (field === 'D') say(now.toLocaleDateString());
        else if (field === 'T') say(now.toLocaleTimeString());
        else if (field === 'B') font = { ...font, bold: !font.bold };
        else if (field === 'I') font = { ...font, italic: !font.italic };
        else if (field === 'U') font = { ...font, underline: !font.underline };
        else if (/^\d+$/.test(field)) font = { ...font, size: Number(field) };
        else if (/^K[0-9A-F]{6}$/i.test(field)) font = { ...font, color: field.slice(1) };
        else if (field.startsWith('"')) {
          const [family, style = ''] = field.slice(1, -1).split(',');
          font = { ...font, font: family && family !== '-' ? family : font.font, bold: /bold/i.test(style), italic: /italic/i.test(style) };
        }
      }
      return Array.from(lines, (inlines) => paragraph(inlines ?? [], small));
    };

    for (const [index, part] of parts.entries()) {
      const table: TableBlock = {
        kind: 'table', columns: [0.01, ...part.map((column) => widths.get(column)!)], fixed: true, indent: 0, rows: [],
        align: flag(child(sheet.root, 'printOptions'), 'horizontalCentered') ? 'center' : 'left',
      };
      const left = (column: number) => sum(part.filter((other) => other < column).map((other) => widths.get(other)!));
      let empty = 0;
      for (const row of rows) {
        const line: Cell[] = [];
        const spilled = new Map<number, [from: number, to: number]>();
        // A long text shows over the empty cells beside it, as long as those have no look of their own.
        part.forEach((column, i) => {
          const cell = cells[toAddress(row, column)] as XLSX.CellObject | undefined;
          const own = lookOf(row, column);
          if (cell?.t !== 's' || own.wrap || own.shrink || own.rotation || own.align === 'fill' || covered.has(`${row},${column}`)) return;
          const spreads = own.align === 'centerContinuous';
          let need = guessWidth(textAt(row, column), own.font) * scale + 3 * scale + own.indent * 6.75 * scale - widths.get(column)!;
          if (!spreads && (need <= 0 || EDGES.some((side) => own.borders[side]))) return;
          const isFree = (at: number) => {
            const [other, key] = [part[at], `${row},${part[at]}`];
            if (other === undefined || covered.has(key) || spilled.has(other) || textAt(row, other).trim()) return false;
            const beside = lookOf(row, other);
            return beside.fill === own.fill && EDGES.every((side) => !beside.borders[side]) && !tableLook(row, other).borders;
          };
          let [from, to] = [i, i];
          const toRight = own.align !== 'right';
          const toLeft = own.align === 'right' || own.align === 'center';
          if (spreads) while (isFree(to + 1) && lookOf(row, part[to + 1]).align === 'centerContinuous') to += 1;
          else {
            // Centred text stays in the middle for as long as there is room on both sides.
            while (toLeft && toRight && need > 0 && isFree(to + 1) && isFree(from - 1)) need -= widths.get(part[++to])! + widths.get(part[--from])!;
            while (need > 0 && toRight && isFree(to + 1)) need -= widths.get(part[++to])!;
            while (need > 0 && toLeft && isFree(from - 1)) need -= widths.get(part[--from])!;
          }
          for (let at = from; at <= to; at++) spilled.set(part[at], [from, to]);
        });
        let hasText = false;
        for (let i = 0; i < part.length; ) {
          const column = part[i];
          const merge = covered.get(`${row},${column}`);
          const spill = spilled.get(column);
          let stop = i;
          if (merge) while (stop + 1 < part.length && part[stop + 1] <= merge.e.c) stop += 1;
          else if (spill) stop = spill[1];
          const group = part.slice(i, stop + 1);
          const source = group.find((other) => textAt(row, other).trim()) ?? column;
          // The first column comes back on every part, but a title that starts there and runs on does not.
          const isRepeated = index > 0 && merge && merge.e.c > merge.s.c && column === columns[0];
          const shown = isRepeated ? '' : textAt(row, source);
          const inner = sum(group.map((other) => widths.get(other)!));
          let cell: Cell;
          if (spill && source !== column) {
            // The look comes from the cell that holds the text.
            cell = makeCell(row, source, source, group.length, undefined, shown, inner);
            Object.assign(cell.borders, { left: showsGrid ? cell.borders.left : lookOf(row, column).borders.left, right: showsGrid ? cell.borders.right : lookOf(row, part[stop]).borders.right });
          } else {
            cell = makeCell(row, column, part[stop], group.length, merge, shown, inner);
          }
          if (merge && merge.e.r > merge.s.r) {
            const start = rows.find((other) => other >= merge.s.r);
            if (rows.some((other) => other > row && other <= merge.e.r) || row !== start) cell.merge = row === start ? 'start' : 'continue';
          }
          hasText ||= !!shown.trim() || !!cell.background || !!merge;
          line.push(cell);
          i = stop + 1;
        }
        const here = drawings.filter((d) => d.row === row && part.includes(d.column) && parts.findIndex((other) => other.includes(d.column)) === index);
        const isBehind = drawings.some(({ row: top, y, drawing }) => {
          if (row < top) return false;
          let bottom = y + drawing.height;
          for (let other = top; other < row; other++) bottom -= heightOf(other);
          return bottom > heightOf(row) + 0.5 && drawing.height * scale < pageHeight - margins.top - margins.bottom - 40;
        });
        // Long empty stretches would only give empty pages.
        const isEmpty = !hasText && here.length === 0 && !isBehind && !drawings.some((d) => row >= d.row && row <= d.row + 200);
        empty = isEmpty ? empty + 1 : 0;
        if (empty > 40) continue;
        const pinned = here.map(({ column, x, drawing }): Inline => {
          const start = Math.min(left(column) + x * scale, Math.max(0, available - drawing.width * scale));
          return {
            ...drawing, width: drawing.width * scale, height: drawing.height * scale, scale, anchor: { ...drawing.anchor!, x: start, y: drawing.anchor!.y * scale },
          };
        });
        const tiny = { ...plainFont, size: 1 };
        table.rows.push({
          cells: [
            {
              blocks: pinned.length > 0 || isBehind ? [paragraph(pinned, tiny, { keepNext: isBehind })] : [],
              span: 1, borders: {}, margins: { top: 0, bottom: 0, left: 0, right: 0 }, align: 'top',
            },
            ...line,
          ],
          skip: 0, height: heightOf(row) * scale, heightRule: 'atLeast', cantSplit: true, header: isHead(row),
        });
      }
      if (table.rows.length > 0) doc.blocks.push(table, section(index === 0));
    }
  }
  return hasLook && doc.blocks.length > 0 ? { doc, hasRules } : undefined;

  /** What a frame on a sheet shows: a picture, a chart, or a shape with its text. */
  async function readObject(frame: Element, part: Part, width: number, height: number): Promise<Drawing['parts'] | undefined> {
    const picture = child(frame, 'pic');
    if (picture) {
      const holder = child(picture, 'blipFill');
      const path = part.rels.get(attribute(child(holder, 'blip'), 'embed', 'r') ?? '');
      if (!path || path.external) return undefined;
      doc.pictures.add(path.target);
      const crop = child(holder, 'srcRect');
      const side = (name: string) => num(crop, name, 1 / 100000) ?? 0;
      const xfrm = child(picture, 'spPr', 'xfrm');
      return [{
        x: 0, y: 0, width, height,
        picture: {
          path: path.target, crop: [side('l'), side('t'), side('r'), side('b')], rotation: num(xfrm, 'rot', 1 / 60000) ?? 0,
          flip: [flag(xfrm, 'flipH'), flag(xfrm, 'flipV')],
        },
      }];
    }
    const chartId = attribute(child(frame, 'graphicFrame') && descendants(frame, 'chart')[0], 'id', 'r');
    if (chartId) {
      const chart = await readPart(zip, part.rels.get(chartId)?.target ?? '');
      const drawn = chart.root && drawChart(doc, chart.root, chart, look, width, height);
      if (!drawn || child(chart.root, 'spPr')) return drawn ?? undefined;
      // Excel puts a chart without looks of its own on white, with a thin frame.
      const line: Border = { width: 0.75, color: 'D9D9D9', style: 'single', space: 0 };
      return [{ x: 0, y: 0, width, height, box: { blocks: [], fill: 'FFFFFF', line, inset: [0, 0, 0, 0], fitsText: false, align: 0 } }, ...drawn];
    }
    const shape = child(frame, 'sp') ?? child(frame, 'cxnSp');
    if (!shape) return undefined;
    const props = child(shape, 'spPr');
    const themed = child(shape, 'style');
    const ref = (name: string) => (num(child(themed, name), 'idx') ? readColor(child(themed, name), look)?.color : undefined);
    const fill = readFill(props, look, part);
    const ln = child(props, 'ln');
    const lineColor = child(ln, 'noFill') ? undefined : (readColor(child(ln, 'solidFill'), look)?.color ?? ref('lnRef'));
    const kind = value(child(props, 'prstGeom'), 'prst') ?? 'rect';
    if (child(props, 'custGeom')) return undefined;
    const paths = kind === 'rect' ? undefined : shapePaths(kind, [Math.min(width, height) / width, Math.min(width, height) / height], readAdjustments(child(props, 'prstGeom')))
      ?.map((path) => path.map(([x, y]): Point => [x * width, y * height]));
    if (kind !== 'rect' && !paths) return undefined;
    const body = child(shape, 'txBody');
    const setup = child(body, 'bodyPr');
    const ink = readColor(child(themed, 'fontRef'), look)?.color;
    const blocks = children(body, 'p').map((p) => {
      const inlines: Inline[] = [];
      let mark: RunStyle = { ...plainFont, color: ink };
      for (const run of children(p)) {
        const props2 = child(run, 'rPr');
        const style: RunStyle = {
          ...plainFont, size: num(props2, 'sz', 1 / 100) ?? 11, bold: flag(props2, 'b'), italic: flag(props2, 'i'),
          underline: !/^(none)?$/.test(value(props2, 'u') ?? ''), strike: false, color: readColor(child(props2, 'solidFill'), look)?.color ?? ink,
          font: /^\+/.test(value(child(props2, 'latin'), 'typeface') ?? '+') ? plainFont.font : value(child(props2, 'latin'), 'typeface')!,
        };
        if (run.localName === 'r' || run.localName === 'fld') addTextTo(doc, inlines, child(run, 't')?.textContent ?? '', style);
        if (run.localName === 'br') inlines.push({ kind: 'break', to: 'line', style });
        if (run.localName !== 'pPr') mark = style;
      }
      const align = { ctr: 'center', r: 'right', just: 'both' }[value(child(p, 'pPr'), 'algn') ?? ''] ?? 'left';
      return paragraph(inlines, mark, { align });
    });
    return [{
      x: 0, y: 0, width, height, turn: num(child(props, 'xfrm'), 'rot', 1 / 60000), opacity: fill?.opacity,
      box: {
        blocks, fill: fill === undefined ? ref('fillRef') : (fill?.color ?? undefined), gradient: fill?.gradient, fitsText: false,
        line: lineColor ? { width: num(ln, 'w', PT) ?? 0.75, color: lineColor, style: value(child(ln, 'prstDash'), 'val')?.match(/dash|dot/i) ? 'dashed' : 'single', space: 0 } : undefined,
        inset: [num(setup, 'lIns', PT) ?? 7.2, num(setup, 'tIns', PT) ?? 3.6, num(setup, 'rIns', PT) ?? 7.2, num(setup, 'bIns', PT) ?? 3.6],
        align: { ctr: 0.5, b: 1 }[value(setup, 'anchor') ?? ''] ?? 0,
        outline: paths ? { paths, closed: !isOpenShape(kind), arrows: [!!value(child(ln, 'headEnd'), 'type'), !!value(child(ln, 'tailEnd'), 'type')] } : undefined,
      },
    }];
  }
}

function toAddress(row: number, column: number): string {
  let letters = '';
  for (let rest = column + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) letters = String.fromCharCode(65 + ((rest - 1) % 26)) + letters;
  return `${letters}${row + 1}`;
}
