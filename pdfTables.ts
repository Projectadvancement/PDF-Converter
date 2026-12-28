import type { TextItemCoord } from './formatters';

/** A straight line on the page: `at` is its fixed coordinate, `from`..`to` its extent. */
interface Rule {
  at: number;
  from: number;
  to: number;
}

export interface PageRules {
  horizontal: Rule[];
  vertical: Rule[];
  /** Top and bottom edges of filled boxes, such as striped rows. */
  shading: Rule[];
}

export interface PdfTableCell {
  items: TextItemCoord[];
  /** Right edge of the cell on the page. */
  right: number;
  left: number;
  colSpan: number;
  rowSpan: number;
}

export interface PdfTable {
  rows: PdfTableCell[][];
  columnWidths: number[];
  left: number;
  right: number;
  top: number;
  bottom: number;
}

export interface TextPiece {
  x: number;
  endX: number;
  y: number;
  items: TextItemCoord[];
}

const NEAR = 3; // Points within which two edges count as the same edge.

type Matrix = [number, number, number, number, number, number];
const multiply = (m: Matrix, n: Matrix): Matrix => [
  m[0] * n[0] + m[2] * n[1],
  m[1] * n[0] + m[3] * n[1],
  m[0] * n[2] + m[2] * n[3],
  m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4],
  m[1] * n[4] + m[3] * n[5] + m[5],
];

/** Collects the lines and box edges a page draws. `ops` is pdf.js's OPS table. */
export function readPageRules(
  list: { fnArray: ArrayLike<number>; argsArray: ArrayLike<unknown> },
  ops: Record<string, number>,
  startMatrix: number[] = [1, 0, 0, 1, 0, 0]
): PageRules {
  const rules: PageRules = { horizontal: [], vertical: [], shading: [] };
  const strokes = new Set([
    ops.stroke,
    ops.closeStroke,
    ops.fillStroke,
    ops.eoFillStroke,
    ops.closeFillStroke,
    ops.closeEOFillStroke,
  ]);
  const fills = new Set([ops.fill, ops.eoFill]);
  const stack: Matrix[] = [];
  let ctm = startMatrix as Matrix;

  const addLine = (a: number[], b: number[]) => {
    const [dx, dy] = [Math.abs(a[0] - b[0]), Math.abs(a[1] - b[1])];
    if (dy <= 1 && dx > NEAR) {
      rules.horizontal.push({ at: (a[1] + b[1]) / 2, from: Math.min(a[0], b[0]), to: Math.max(a[0], b[0]) });
    } else if (dx <= 1 && dy > NEAR) {
      rules.vertical.push({ at: (a[0] + b[0]) / 2, from: Math.min(a[1], b[1]), to: Math.max(a[1], b[1]) });
    }
  };
  const addFill = (points: number[][]) => {
    const xs = points.map((p) => p[0]);
    const ys = points.map((p) => p[1]);
    const [x1, x2] = [Math.min(...xs), Math.max(...xs)];
    const [y1, y2] = [Math.min(...ys), Math.max(...ys)];
    if (y2 - y1 <= NEAR) addLine([x1, (y1 + y2) / 2], [x2, (y1 + y2) / 2]);
    else if (x2 - x1 <= NEAR) addLine([(x1 + x2) / 2, y1], [(x1 + x2) / 2, y2]);
    else for (const at of [y1, y2]) rules.shading.push({ at, from: x1, to: x2 });
  };

  for (let i = 0; i < list.fnArray.length; i++) {
    const fn = list.fnArray[i];
    const args = list.argsArray[i] as unknown[] | null;
    if (fn === ops.save) stack.push(ctm);
    else if (fn === ops.restore || fn === ops.paintFormXObjectEnd) ctm = stack.pop() ?? ctm;
    else if (fn === ops.transform) ctm = multiply(ctm, args as unknown as Matrix);
    else if (fn === ops.paintFormXObjectBegin) {
      stack.push(ctm);
      if (args?.[0]) ctm = multiply(ctm, args[0] as Matrix);
    } else if (fn === ops.constructPath && args) {
      const isStroke = strokes.has(args[0] as number);
      if (!isStroke && !fills.has(args[0] as number)) continue;
      const data = (args[1] as (ArrayLike<number> | null)[])?.[0];
      if (!data || typeof data.length !== 'number') continue;

      let shape: number[][] = [];
      let straight = true;
      const endShape = () => {
        if (!isStroke && straight && shape.length >= 4 && shape.length <= 5) addFill(shape);
        shape = [];
        straight = true;
      };
      const pointAt = (k: number) => [
        ctm[0] * data[k] + ctm[2] * data[k + 1] + ctm[4],
        ctm[1] * data[k] + ctm[3] * data[k + 1] + ctm[5],
      ];
      // Each step is a code (0 move, 1 line, 2 cubic, 3 quadratic, 4 close) and then its points.
      for (let k = 0; k < data.length; ) {
        const code = data[k++];
        if (code === 0) {
          endShape();
          shape.push(pointAt(k));
          k += 2;
        } else if (code === 1) {
          const point = pointAt(k);
          if (isStroke && shape.length > 0) addLine(shape[shape.length - 1], point);
          shape.push(point);
          k += 2;
        } else if (code === 2 || code === 3) {
          k += code === 2 ? 6 : 4;
          shape.push(pointAt(k - 2));
          straight = false;
        } else if (code === 4) {
          if (isStroke && shape.length > 1) addLine(shape[shape.length - 1], shape[0]);
        } else break;
      }
      endShape();
    }
  }
  return {
    horizontal: joinRules(rules.horizontal),
    vertical: joinRules(rules.vertical),
    shading: joinRules(rules.shading),
  };
}

/** Joins pieces of one line, such as borders drawn cell by cell. */
function joinRules(rules: Rule[]): Rule[] {
  const lanes: Rule[][] = [];
  for (const rule of [...rules].sort((a, b) => a.at - b.at)) {
    const lane = lanes[lanes.length - 1];
    if (lane && rule.at - lane[0].at <= 1.5) lane.push(rule);
    else lanes.push([rule]);
  }
  return lanes.flatMap((lane) => {
    const joined: Rule[] = [];
    for (const rule of lane.sort((a, b) => a.from - b.from)) {
      const last = joined[joined.length - 1];
      if (last && rule.from <= last.to + NEAR) last.to = Math.max(last.to, rule.to);
      else joined.push({ ...rule });
    }
    return joined;
  });
}

function mergeNear(values: number[]): number[] {
  const out: number[] = [];
  for (const value of values.sort((a, b) => a - b)) {
    if (out.length === 0 || value - out[out.length - 1] > NEAR) out.push(value);
  }
  return out;
}

const covers = (rules: Rule[], at: number, from: number, to: number) =>
  rules.reduce(
    (sum, r) =>
      Math.abs(r.at - at) <= NEAR ? sum + Math.max(0, Math.min(r.to, to) - Math.max(r.from, from)) : sum,
    0
  ) >=
  (to - from) * 0.6;

const widthOf = (item: TextItemCoord) => Math.max(0, item.width || item.str.length * 4);

/** Splits a page's text into pieces wherever there is a gap wide enough to separate two cells. */
export function itemsToPieces(items: TextItemCoord[]): TextPiece[] {
  const pieces: TextPiece[] = [];
  const lanes: TextItemCoord[][] = [];
  for (const item of [...items].sort((a, b) => b.y - a.y)) {
    const lane = lanes[lanes.length - 1];
    if (lane && lane[0].y - item.y <= Math.min(lane[0].height || 10, item.height || 10) * 0.35) lane.push(item);
    else lanes.push([item]);
  }
  for (const lane of lanes) {
    let last: TextPiece | null = null;
    for (const item of lane.sort((a, b) => a.x - b.x)) {
      const endX = item.x + widthOf(item);
      if (last && item.x - last.endX < (item.height || 10) * 0.95) {
        last.endX = Math.max(last.endX, endX);
        last.items.push(item);
      } else {
        last = { x: item.x, endX, y: item.y, items: [item] };
        pieces.push(last);
      }
    }
  }
  return pieces;
}

/**
 * Finds column extents. A piece that bridges two columns is a merged cell when some row fills both
 * of them; otherwise, as with a centred heading over left-aligned text, they are one column.
 */
export function findColumns(
  pieces: { x: number; endX: number; row: number }[]
): { x: number; endX: number }[] {
  let columns: { x: number; endX: number; rows: Set<number> }[] = [];
  for (const piece of [...pieces].sort((a, b) => a.endX - a.x - (b.endX - b.x))) {
    const hits = columns.filter((c) => piece.x < c.endX + 2 && piece.endX > c.x - 2);
    const rows = hits.flatMap((c) => [...c.rows]);
    if (new Set(rows).size < rows.length) continue;
    columns = columns.filter((c) => !hits.includes(c));
    columns.push({
      x: Math.min(piece.x, ...hits.map((c) => c.x)),
      endX: Math.max(piece.endX, ...hits.map((c) => c.endX)),
      rows: new Set([...rows, piece.row]),
    });
  }
  // Neighbours that no row fills together are one column too: a left-aligned heading over
  // right-aligned numbers.
  const joined: typeof columns = [];
  for (const column of columns.sort((a, b) => a.x - b.x)) {
    const last = joined[joined.length - 1];
    if (last && ![...column.rows].some((row) => last.rows.has(row))) {
      last.endX = column.endX;
      column.rows.forEach((row) => last.rows.add(row));
    } else {
      joined.push(column);
    }
  }
  return joined;
}

/**
 * Fills a grid with text. `xs` runs left to right and `ys` top to bottom; the two callbacks say
 * whether a border separates a cell from the one to its right or below.
 */
function buildTable(
  xs: number[],
  ys: number[],
  items: TextItemCoord[],
  splitsRight: (r: number, c: number) => boolean,
  splitsBelow: (r: number, c: number) => boolean
): PdfTable | null {
  const [rowCount, columnCount] = [ys.length - 1, xs.length - 1];
  if (rowCount < 2 || columnCount < 2) return null;

  // Join neighbours that no border separates, then keep only joins that form a rectangle.
  const parent = Array.from({ length: rowCount * columnCount }, (_, i) => i);
  const rootOf = (i: number): number => (parent[i] === i ? i : (parent[i] = rootOf(parent[i])));
  for (let r = 0; r < rowCount; r++) {
    for (let c = 0; c < columnCount; c++) {
      const i = r * columnCount + c;
      if (c + 1 < columnCount && !splitsRight(r, c)) parent[rootOf(i + 1)] = rootOf(i);
      if (r + 1 < rowCount && !splitsBelow(r, c)) parent[rootOf(i + columnCount)] = rootOf(i);
    }
  }
  const areas = new Map<number, { r1: number; r2: number; c1: number; c2: number; size: number }>();
  for (let i = 0; i < parent.length; i++) {
    const [r, c] = [Math.floor(i / columnCount), i % columnCount];
    const area = areas.get(rootOf(i)) ?? { r1: r, r2: r, c1: c, c2: c, size: 0 };
    area.r1 = Math.min(area.r1, r);
    area.r2 = Math.max(area.r2, r);
    area.c1 = Math.min(area.c1, c);
    area.c2 = Math.max(area.c2, c);
    area.size += 1;
    areas.set(rootOf(i), area);
  }

  const owner: PdfTableCell[] = [];
  const rows: PdfTableCell[][] = ys.slice(1).map(() => []);
  const cells: PdfTableCell[] = [];
  for (let i = 0; i < parent.length; i++) {
    const [r, c] = [Math.floor(i / columnCount), i % columnCount];
    const area = areas.get(rootOf(i))!;
    const merged = area.size === (area.r2 - area.r1 + 1) * (area.c2 - area.c1 + 1);
    if (merged && (r !== area.r1 || c !== area.c1)) {
      owner[i] = owner[area.r1 * columnCount + area.c1];
      continue;
    }
    const last = merged ? area : { r2: r, c2: c };
    owner[i] = {
      items: [],
      left: xs[c],
      right: xs[last.c2 + 1],
      colSpan: last.c2 - c + 1,
      rowSpan: last.r2 - r + 1,
    };
    rows[r].push(owner[i]);
    cells.push(owner[i]);
  }

  const cellAt = (x: number, y: number) => {
    const c = Math.max(0, Math.min(columnCount - 1, xs.findIndex((edge) => edge > x) - 1));
    const r = Math.max(0, Math.min(rowCount - 1, ys.findIndex((edge) => edge < y) - 1));
    return owner[r * columnCount + c];
  };
  for (const item of items) {
    const y = item.y + (item.height || 10) * 0.3;
    let rest = item;
    // pdf.js can return the text of two tight cells as one item; cut it at the space on the border.
    for (;;) {
      const cell = cellAt(rest.x + 1, y);
      const width = widthOf(rest);
      const overrun = rest.x + width - cell.right;
      const cut = Math.round(((width - overrun) / width) * rest.str.length);
      const spaces = [...rest.str.matchAll(/\s+/g)].filter((m) => m.index > 0);
      const nearest = spaces.sort((a, b) => Math.abs(a.index - cut) - Math.abs(b.index - cut))[0];
      if (overrun <= 2 || !nearest || cell.right >= xs[columnCount] || Math.abs(nearest.index - cut) > 3) {
        cellAt(rest.x + width / 2, y).items.push(rest);
        break;
      }
      const restStart = nearest.index + nearest[0].length;
      if (restStart >= rest.str.length) {
        cell.items.push(rest);
        break;
      }
      const charWidth = width / rest.str.length;
      cell.items.push({ ...rest, str: rest.str.slice(0, nearest.index), width: nearest.index * charWidth });
      rest = {
        ...rest,
        str: rest.str.slice(restStart),
        x: Math.max(cell.right, rest.x + restStart * charWidth),
        width: width - restStart * charWidth,
      };
    }
  }

  // Chart grids and decorative boxes have lines but hardly any text inside.
  const filledRows = rows.filter((row) => row.some((cell) => cell.items.length > 0)).length;
  const filledColumns = new Set(cells.filter((c) => c.items.length > 0).map((c) => c.left)).size;
  const looksFilled = filledRows >= rowCount / 2 && filledColumns >= Math.max(2, columnCount / 2);
  // A form has a label in every row and blank boxes beside it.
  if (cells.length < 3 || (!looksFilled && filledRows < rowCount)) return null;

  return {
    rows,
    columnWidths: xs.slice(1).map((x, c) => x - xs[c]),
    left: xs[0],
    right: xs[columnCount],
    top: ys[0],
    bottom: ys[rowCount],
  };
}

/**
 * Finds row boundaries inside a boxed area that has column lines but no line under each row.
 * Returns the y of each boundary, or none when the text could just as well be wrapped cells.
 */
function findUnruledRows(items: TextItemCoord[], xs: number[], top: number, bottom: number): number[] {
  const columnOf = (x: number) => xs.findIndex((edge) => edge > x + 1) - 1;
  const lines: { y: number; columns: Set<number>; mayWrap: boolean }[] = [];
  for (const piece of itemsToPieces(itemsInside(items, xs[0], xs[xs.length - 1], top, bottom))) {
    let line = lines[lines.length - 1];
    if (!line || line.y - piece.y > 2) lines.push((line = { y: piece.y, columns: new Set(), mayWrap: false }));
    const c = columnOf(piece.x);
    line.columns.add(c);
    const chars = piece.items.reduce((sum, item) => sum + item.str.length, 0);
    if (c === 0 && chars >= 12 && piece.endX - xs[c] > (xs[c + 1] - xs[c]) * 0.75) line.mayWrap = true;
  }
  if (lines.length < 3) return [];

  const gaps = lines.slice(1).map((line, i) => lines[i].y - line.y);
  const tight = Math.min(...gaps);
  const isSpaced = (i: number) => gaps[i - 1] > tight * 1.2;
  const filled = new Set(lines.flatMap((line) => [...line.columns])).size;
  const starts = lines.flatMap((line, i) => (i > 0 && isSpaced(i) && line.columns.has(0) && line.columns.size >= 2 ? [i] : []));
  // Evenly spaced lines are rows only when nearly all start with a short label and fill most columns.
  const labelled = lines.flatMap((line, i) => (line.columns.has(0) ? [i] : []));
  const areSingleLines =
    xs.length > 3 &&
    labelled[0] === 0 &&
    labelled.length >= lines.length * 0.7 &&
    labelled.every((i) => !lines[i].mayWrap && lines[i].columns.size >= filled * 0.6);
  const rows = starts.length >= 2 ? starts : areSingleLines ? labelled.slice(1) : [];
  return rows.map((i) => lines[i].y + gaps[i - 1] * 0.6);
}

/** Tables whose cells are boxed in by horizontal and vertical lines. */
function findGridTables(rules: PageRules, items: TextItemCoord[]): PdfTable[] {
  const { horizontal, vertical } = rules;
  // shortcut: skips drawings with thousands of lines, such as maps; index the lines if tables get missed.
  if (horizontal.length * vertical.length > 4_000_000) return [];
  const group = horizontal.map((_, i) => i);
  const rootOf = (i: number): number => (group[i] === i ? i : (group[i] = rootOf(group[i])));
  const verticalsOf = new Map<number, Rule[]>();
  const firstTouch: { rule: Rule; h: number }[] = [];
  for (const v of vertical) {
    let first = -1;
    horizontal.forEach((h, i) => {
      if (v.at < h.from - NEAR || v.at > h.to + NEAR || h.at < v.from - NEAR || h.at > v.to + NEAR) return;
      if (first === -1) first = i;
      else group[rootOf(i)] = rootOf(first);
    });
    if (first !== -1) firstTouch.push({ rule: v, h: first });
  }
  for (const { rule, h } of firstTouch) {
    const root = rootOf(h);
    verticalsOf.set(root, [...(verticalsOf.get(root) ?? []), rule]);
  }

  const tables: PdfTable[] = [];
  for (const [root, verticals] of verticalsOf) {
    const horizontals = horizontal.filter((_, i) => rootOf(i) === root);
    // A side without a drawn border ends where the crossing lines end.
    const xs = mergeNear([...verticals.map((v) => v.at), ...horizontals.flatMap((h) => [h.from, h.to])]);
    const ys = mergeNear([...horizontals.map((h) => h.at), ...verticals.flatMap((v) => [v.from, v.to])]).reverse();
    const inside = itemsInside(items, xs[0], xs[xs.length - 1], ys[0], ys[ys.length - 1]);
    // At most a heading, one body and a total are boxed, so the rows may be marked by spacing alone.
    const unruled =
      ys.length <= 4 && xs.length > 2
        ? ys.slice(1).flatMap((bottom, r) => findUnruledRows(inside, xs, ys[r], bottom))
        : [];
    ys.push(...unruled);
    ys.sort((a, b) => b - a);
    const table = buildTable(
      xs,
      ys,
      inside,
      (r, c) => covers(verticals, xs[c + 1], ys[r + 1], ys[r]),
      (r, c) => unruled.includes(ys[r + 1]) || covers(horizontals, ys[r + 1], xs[c], xs[c + 1])
    );
    if (table) tables.push(table);
  }
  return tables;
}

const itemsInside = (items: TextItemCoord[], left: number, right: number, top: number, bottom: number) =>
  items.filter((item) => {
    const x = item.x + widthOf(item) / 2;
    const y = item.y + (item.height || 10) * 0.3;
    return x > left && x < right && y < top && y > bottom;
  });

/** Tables whose rows are marked only by horizontal lines or striped shading. */
function findBandedTables(rules: PageRules, items: TextItemCoord[]): PdfTable[] {
  const lines = [...rules.horizontal, ...rules.shading].sort((a, b) => b.at - a.at);
  const groups: Rule[][] = [];
  for (const line of lines) {
    const group = groups.find(
      ([first]) => Math.abs(first.from - line.from) <= NEAR && Math.abs(first.to - line.to) <= NEAR
    );
    if (group) group.push(line);
    else groups.push([line]);
  }

  const tables: PdfTable[] = [];
  for (const group of groups) {
    const { from: left, to: right } = group[0];
    const drawn = mergeNear(group.map((line) => line.at)).reverse();
    if (drawn.length < 3) continue;
    const partial = lines.filter((l) => l.from >= left - NEAR && l.to <= right + NEAR);
    const ys = mergeNear(
      partial.filter((l) => l.at <= drawn[0] + NEAR && l.at >= drawn[drawn.length - 1] - NEAR).map((l) => l.at)
    ).reverse();

    // The first or last row may have no line on its outer side.
    const heights = ys.slice(1).map((y, i) => ys[i] - y).sort((a, b) => a - b);
    const rowHeight = heights[Math.floor(heights.length / 2)];
    for (const [top, bottom, add] of [
      [ys[0] + rowHeight, ys[0], () => ys.unshift(ys[0] + rowHeight)],
      [ys[ys.length - 1], ys[ys.length - 1] - rowHeight, () => ys.push(ys[ys.length - 1] - rowHeight)],
    ] as const) {
      if (itemsToPieces(itemsInside(items, left, right, top, bottom)).length >= 2) add();
    }
    if (ys.length < 4) continue;

    const inside = itemsInside(items, left, right, ys[0], ys[ys.length - 1]);
    const pieces = itemsToPieces(inside).map((piece) => ({
      ...piece,
      row: ys.findIndex((edge) => edge < piece.y) - 1,
    }));
    const columns = findColumns(pieces);
    if (columns.length < 2) continue;
    const xs = [left, ...columns.slice(1).map((c, i) => (columns[i].endX + c.x) / 2), right];
    const inBand = (r: number) => pieces.filter((p) => p.row === r);

    // Lines around a whole block of rows do not mark single rows.
    const isBlock = ys.slice(1).some((_, r) => {
      const starts = inBand(r).filter((p) => p.x < xs[1]);
      return starts.filter((s) => inBand(r).some((p) => p !== s && Math.abs(p.y - s.y) <= 2)).length > 1;
    });
    const fullRows = ys.slice(1).filter((_, r) => findColumns(inBand(r)).length >= 2).length;
    if (isBlock || fullRows < (ys.length - 1) * 0.6) continue;

    // Shading leaves out some edges, so there only an empty cell joins the one above it.
    const isShaded = group.every((line) => rules.shading.includes(line));
    const hasText = (r: number, c: number) =>
      inBand(r).some((p) => p.x < columns[c].endX && p.endX > columns[c].x);
    const table = buildTable(
      xs,
      ys,
      inside,
      (r, c) => !inBand(r).some((p) => p.x < columns[c].endX && p.endX > columns[c + 1].x),
      (r, c) => covers(partial, ys[r + 1], xs[c], xs[c + 1]) || (isShaded && hasText(r + 1, c))
    );
    if (table) tables.push(table);
  }
  return tables;
}

/** Finds tables drawn with lines or shading. A full grid wins where two readings overlap. */
export function findRuledTables(rules: PageRules, items: TextItemCoord[]): PdfTable[] {
  const found: PdfTable[] = [];
  for (const table of [...findGridTables(rules, items), ...findBandedTables(rules, items)]) {
    const overlaps = found.some(
      (t) => table.left < t.right && table.right > t.left && table.top > t.bottom && table.bottom < t.top
    );
    if (!overlaps) found.push(table);
  }
  return found;
}
