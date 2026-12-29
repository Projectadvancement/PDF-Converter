// The outlines of the ready-made shapes in Word and PowerPoint, as corners in a frame of 1 by 1.

export type Point = [x: number, y: number];

/** Shapes that are lines: they have no inside to fill. */
export const isOpenShape = (name: string) => /^line$|Connector\d$|^arc$|^(left|right)(Brace|Bracket)$/.test(name);

const DEGREE = Math.PI / 180;
const STEPS = 24;

/** Corners along part of an ellipse; angles are in degrees, clockwise from the right. */
export function around(from: number, to: number, x: number, y: number, rx: number, ry: number): Point[] {
  const steps = Math.max(2, Math.ceil((Math.abs(to - from) / 90) * STEPS));
  return Array.from({ length: steps + 1 }, (_, i): Point => {
    const angle = (from + ((to - from) * i) / steps) * DEGREE;
    return [x + rx * Math.cos(angle), y + ry * Math.sin(angle)];
  });
}

/** Corners along a curve that is pulled towards two points. */
export function curve([a, b]: Point, [c, d]: Point, [e, f]: Point, [g, h]: Point): Point[] {
  return Array.from({ length: STEPS }, (_, i): Point => {
    const s = (i + 1) / STEPS;
    const [p, q, r, u] = [(1 - s) ** 3, 3 * s * (1 - s) ** 2, 3 * s * s * (1 - s), s ** 3];
    return [p * a + q * c + r * e + u * g, p * b + q * d + r * f + u * h];
  });
}

/**
 * The outlines of a shape; a second one inside the first runs the other way round when it is a hole.
 * `sx` and `sy` are the length of its shortest side, `adjust` the positions of its yellow handles.
 */
export function shapePaths(name: string, [sx, sy]: Point, adjust: (number | undefined)[] = []): Point[][] | undefined {
  const a = (i: number, otherwise: number) => (adjust[i] ?? otherwise) / 100000;
  const turn = (i: number, otherwise: number) => (adjust[i] ?? otherwise) / 60000;
  const one = (...points: Point[]) => [points];
  const mirror = (paths: Point[][]) => paths.map((path) => path.map(([x, y]): Point => [1 - x, y]));
  const upsideDown = (paths: Point[][]) => paths.map((path) => path.map(([x, y]): Point => [x, 1 - y]));
  const box = (l: number, t: number, r: number, b: number): Point[] => [[l, t], [r, t], [r, b], [l, b]];
  const ellipse = around(0, 360, 0.5, 0.5, 0.5, 0.5);
  /** A box whose corners, from the top left clockwise, are rounded or cut off. */
  const cornered = (sizes: number[], cut = false): Point[] =>
    ([[0, 0, 180], [1, 0, 270], [1, 1, 0], [0, 1, 90]] as const).flatMap(([x, y, from], i): Point[] => {
      const [rx, ry] = [sx * Math.min(0.5, sizes[i]), sy * Math.min(0.5, sizes[i])];
      if (rx <= 0) return [[x, y]];
      const arc = around(from, from + 90, x ? 1 - rx : rx, y ? 1 - ry : ry, rx, ry);
      if (!cut) return arc;
      const flat: Point[] = [[x ? 1 : 0, y ? 1 - ry : ry], [x ? 1 - rx : rx, y ? 1 : 0]];
      return i % 2 ? [flat[1], flat[0]] : flat;
    });
  const star = (count: number, inner: number) =>
    one(
      ...Array.from({ length: count * 2 }, (_, i): Point => {
        const [angle, r] = [((i * 180) / count - 90) * DEGREE, i % 2 ? inner : 0.5];
        return [0.5 + r * Math.cos(angle), 0.5 + r * Math.sin(angle)];
      })
    );
  const bump = (count: number) =>
    Array.from({ length: count }, (_, i) => {
      const at = (i * 360) / count;
      const [x, y] = [0.5 + 0.36 * Math.cos(at * DEGREE), 0.5 + 0.36 * Math.sin(at * DEGREE)];
      return around(at - 75, at + 75, x, y, 0.15, 0.15);
    }).flat();
  /** Adds the tip of a speech bubble to an outline. */
  const withTip = (outline: Point[]) => {
    const tip: Point = [0.5 + a(0, -20833), 0.5 + a(1, 62500)];
    const angle = (p: Point) => Math.atan2(p[1] - 0.5, p[0] - 0.5);
    const gap = (p: Point) => Math.abs(((angle(p) - angle(tip) + 3 * Math.PI) % (2 * Math.PI)) - Math.PI);
    // Fine corners all along the outline, so that the tip can start anywhere.
    const fine = outline.flatMap((p, i) => {
      const next = outline[(i + 1) % outline.length];
      const count = Math.max(1, Math.ceil(Math.hypot(next[0] - p[0], next[1] - p[1]) * 40));
      return Array.from({ length: count }, (_, k): Point => [p[0] + ((next[0] - p[0]) * k) / count, p[1] + ((next[1] - p[1]) * k) / count]);
    });
    const first = fine.findIndex((p, i) => gap(p) < 0.2 && gap(fine[(i + fine.length - 1) % fine.length]) >= 0.2);
    if (first < 0 || Math.hypot(tip[0] - 0.5, tip[1] - 0.5) < 0.4) return [outline];
    const ordered = [...fine.slice(first), ...fine.slice(0, first)];
    let count = ordered.findIndex((p) => gap(p) >= 0.2);
    if (count < 1) count = 1;
    return [[ordered[0], tip, ...ordered.slice(count - 1)]];
  };
  const wavy = (top: number, bottom: number): Point[] => {
    const side = (y: number, height: number, from: number) =>
      Array.from({ length: STEPS + 1 }, (_, i): Point => [i / STEPS, y - height * Math.sin((from + (i / STEPS) * 360) * DEGREE)]);
    return [...(top ? side(top, top, 0) : ([[0, 0], [1, 0]] as Point[])), ...side(1 - bottom, bottom, 0).reverse()];
  };
  const right = () => {
    const [half, head] = [Math.min(1, a(0, 50000)) / 2, 1 - Math.min(1, a(1, 50000) * sx)];
    return one([0, 0.5 - half], [head, 0.5 - half], [head, 0], [1, 0.5], [head, 1], [head, 0.5 + half], [0, 0.5 + half]);
  };
  const down = () => {
    const [half, head] = [Math.min(1, a(0, 50000)) / 2, 1 - Math.min(1, a(1, 50000) * sy)];
    return one([0.5 - half, 0], [0.5 - half, head], [0, head], [0.5, 1], [1, head], [0.5 + half, head], [0.5 + half, 0]);
  };
  const can = () => {
    const cap = Math.min(0.25, a(0, 25000) / 2) * sy;
    return [
      [...around(180, 360, 0.5, cap, 0.5, cap), ...around(0, 180, 0.5, 1 - cap, 0.5, cap)],
      around(0, 360, 0.5, cap, 0.5, cap),
    ];
  };
  const bracket = () => {
    const ry = Math.min(0.5, a(0, 8333) * sy);
    return one(...around(270, 180, 1, ry, 1, ry), ...around(180, 90, 1, 1 - ry, 1, ry));
  };
  const brace = () => {
    const [ry, middle] = [Math.min(0.25, a(0, 8333) * sy), a(1, 50000)];
    return one(
      ...around(270, 180, 1, ry, 0.5, ry), ...around(0, 90, 0, middle - ry, 0.5, ry),
      ...around(270, 360, 0, middle + ry, 0.5, ry), ...around(180, 90, 1, 1 - ry, 0.5, ry)
    );
  };

  if (/^actionButton/.test(name)) return one(...box(0, 0, 1, 1));
  switch (name) {
    case 'rect': case 'flowChartProcess': case 'foldedCorner': return one(...box(0, 0, 1, 1));
    case 'line': case 'straightConnector1': return one([0, 0], [1, 1]);
    case 'bentConnector2': return one([0, 0], [1, 0], [1, 1]);
    case 'bentConnector3': return one([0, 0], [a(0, 50000), 0], [a(0, 50000), 1], [1, 1]);
    case 'bentConnector4': return one([0, 0], [a(0, 50000), 0], [a(0, 50000), a(1, 50000)], [1, a(1, 50000)], [1, 1]);
    case 'bentConnector5':
      return one([0, 0], [a(0, 50000), 0], [a(0, 50000), a(1, 50000)], [a(2, 50000), a(1, 50000)], [a(2, 50000), 1], [1, 1]);
    case 'curvedConnector2': return one([0, 0], ...curve([0, 0], [0.5, 0], [1, 0.5], [1, 1]));
    case 'curvedConnector3': case 'curvedConnector4': case 'curvedConnector5': {
      const x = a(0, 50000);
      return one([0, 0], ...curve([0, 0], [x / 2, 0], [x, 0.25], [x, 0.5]), ...curve([x, 0.5], [x, 0.75], [(1 + x) / 2, 1], [1, 1]));
    }
    case 'arc': {
      const [from, to] = [turn(0, 16200000), turn(1, 0)];
      return one(...around(from, to > from ? to : to + 360, 0.5, 0.5, 0.5, 0.5));
    }
    case 'pie': case 'chord': {
      const [from, to] = [turn(0, name === 'pie' ? 0 : 2700000), turn(1, 16200000)];
      return one(...around(from, to > from ? to : to + 360, 0.5, 0.5, 0.5, 0.5), ...(name === 'pie' ? ([[0.5, 0.5]] as Point[]) : []));
    }
    case 'blockArc': {
      const [from, end, thick] = [turn(0, 10800000), turn(1, 0), a(2, 25000)];
      const to = end > from ? end : end + 360;
      return one(...around(from, to, 0.5, 0.5, 0.5, 0.5), ...around(to, from, 0.5, 0.5, 0.5 - thick * sx, 0.5 - thick * sy));
    }
    case 'ellipse': case 'flowChartConnector': return [ellipse];
    case 'donut': return [ellipse, around(360, 0, 0.5, 0.5, Math.max(0, 0.5 - a(0, 25000) * sx), Math.max(0, 0.5 - a(0, 25000) * sy))];
    case 'frame': case 'bevel': {
      const [x, y] = [a(0, 12500) * sx, a(0, 12500) * sy];
      const inner = box(x, y, 1 - x, 1 - y);
      return [box(0, 0, 1, 1), name === 'frame' ? inner.reverse() : inner];
    }
    case 'roundRect': return one(...cornered(new Array<number>(4).fill(a(0, 16667))));
    case 'flowChartAlternateProcess': case 'plaque': return one(...cornered(new Array<number>(4).fill(1 / 6)));
    case 'flowChartTerminator': return one(...cornered([0.5, 0.5, 0.5, 0.5]));
    case 'round1Rect': return one(...cornered([0, a(0, 16667), 0, 0]));
    case 'round2SameRect': return one(...cornered([a(0, 16667), a(0, 16667), a(1, 0), a(1, 0)]));
    case 'round2DiagRect': return one(...cornered([a(0, 16667), a(1, 0), a(0, 16667), a(1, 0)]));
    case 'snip1Rect': return one(...cornered([0, a(0, 16667), 0, 0], true));
    case 'snip2SameRect': return one(...cornered([a(0, 16667), a(0, 16667), a(1, 0), a(1, 0)], true));
    case 'snip2DiagRect': return one(...cornered([a(0, 0), a(1, 16667), a(0, 0), a(1, 16667)], true));
    case 'octagon': return one(...cornered(new Array<number>(4).fill(a(0, 29289)), true));
    case 'teardrop': return one(...around(0, 270, 0.5, 0.5, 0.5, 0.5), [1, 0]);
    case 'triangle': return one([a(0, 50000), 0], [1, 1], [0, 1]);
    case 'flowChartExtract': return one([0.5, 0], [1, 1], [0, 1]);
    case 'flowChartMerge': return one([0, 0], [1, 0], [0.5, 1]);
    case 'rtTriangle': return one([0, 0], [1, 1], [0, 1]);
    case 'diamond': case 'flowChartDecision': return one([0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]);
    case 'parallelogram': return one([sx * a(0, 25000), 0], [1, 0], [1 - sx * a(0, 25000), 1], [0, 1]);
    case 'flowChartInputOutput': return one([0.2, 0], [1, 0], [0.8, 1], [0, 1]);
    case 'trapezoid': return one([sx * a(0, 25000), 0], [1 - sx * a(0, 25000), 0], [1, 1], [0, 1]);
    case 'flowChartManualOperation': return one([0, 0], [1, 0], [0.8, 1], [0.2, 1]);
    case 'flowChartManualInput': return one([0, 0.2], [1, 0], [1, 1], [0, 1]);
    case 'flowChartPredefinedProcess': return [box(0, 0, 1, 1), box(0.125, 0, 0.875, 1)];
    case 'flowChartDocument':
      return one([0, 0], [1, 0], [1, 0.8], ...curve([1, 0.8], [0.5, 0.8], [0.5, 1.12], [0, 0.94]));
    case 'flowChartOffpageConnector': return one([0, 0], [1, 0], [1, 0.8], [0.5, 1], [0, 0.8]);
    case 'flowChartDelay': return one([0, 0], ...around(270, 450, 0.5, 0.5, 0.5, 0.5), [0, 1]);
    case 'pentagon': return one([0.5, 0], [1, 0.382], [0.809, 1], [0.191, 1], [0, 0.382]);
    case 'hexagon': case 'flowChartPreparation': {
      const x = name === 'hexagon' ? sx * a(0, 25000) : 0.2;
      return one([x, 0], [1 - x, 0], [1, 0.5], [1 - x, 1], [x, 1], [0, 0.5]);
    }
    case 'homePlate': return one([0, 0], [1 - sx * a(0, 50000), 0], [1, 0.5], [1 - sx * a(0, 50000), 1], [0, 1]);
    case 'chevron': {
      const x = sx * a(0, 50000);
      return one([0, 0], [1 - x, 0], [1, 0.5], [1 - x, 1], [0, 1], [x, 0.5]);
    }
    case 'plus': {
      const [x, y] = [sx * a(0, 25000), sy * a(0, 25000)];
      return one([x, 0], [1 - x, 0], [1 - x, y], [1, y], [1, 1 - y], [1 - x, 1 - y], [1 - x, 1], [x, 1], [x, 1 - y], [0, 1 - y], [0, y], [x, y]);
    }
    case 'mathPlus': {
      const [x, y] = [(sx * a(0, 23520)) / 2, (sy * a(0, 23520)) / 2];
      const [l, r] = [0.1325, 0.8675];
      return one(
        [0.5 - x, l], [0.5 + x, l], [0.5 + x, 0.5 - y], [r, 0.5 - y], [r, 0.5 + y], [0.5 + x, 0.5 + y],
        [0.5 + x, r], [0.5 - x, r], [0.5 - x, 0.5 + y], [l, 0.5 + y], [l, 0.5 - y], [0.5 - x, 0.5 - y]
      );
    }
    case 'mathMinus': return one(...box(0.1325, 0.5 - a(0, 23520) / 2, 0.8675, 0.5 + a(0, 23520) / 2));
    case 'mathEqual': {
      const [thick, gap] = [a(0, 23520), a(1, 11760) / 2];
      return [box(0.1325, 0.5 - gap - thick, 0.8675, 0.5 - gap), box(0.1325, 0.5 + gap, 0.8675, 0.5 + gap + thick)];
    }
    case 'corner': {
      const [x, y] = [sx * a(1, 50000), 1 - sy * a(0, 50000)];
      return one([0, 0], [x, 0], [x, y], [1, y], [1, 1], [0, 1]);
    }
    case 'halfFrame': {
      const [x, y] = [sx * a(1, 33333), sy * a(0, 33333)];
      return one([0, 0], [1, 0], [1 - (y * sx) / sy, y], [x, y], [x, 1 - (x * sy) / sx], [0, 1]);
    }
    case 'rightArrow': return right();
    case 'notchedRightArrow': return right().map((path) => [...path, [a(0, 50000) * a(1, 50000) * sx, 0.5]]);
    case 'leftArrow': return mirror(right());
    case 'downArrow': return down();
    case 'upArrow': return upsideDown(down());
    case 'leftRightArrow': {
      const [half, x] = [Math.min(1, a(0, 50000)) / 2, Math.min(0.5, a(1, 50000) * sx)];
      return one(
        [0, 0.5], [x, 0], [x, 0.5 - half], [1 - x, 0.5 - half], [1 - x, 0], [1, 0.5],
        [1 - x, 1], [1 - x, 0.5 + half], [x, 0.5 + half], [x, 1]
      );
    }
    case 'upDownArrow': {
      const [half, y] = [Math.min(1, a(0, 50000)) / 2, Math.min(0.5, a(1, 50000) * sy)];
      return one(
        [0.5, 0], [1, y], [0.5 + half, y], [0.5 + half, 1 - y], [1, 1 - y], [0.5, 1],
        [0, 1 - y], [0.5 - half, 1 - y], [0.5 - half, y], [0, y]
      );
    }
    case 'star4': return star(4, a(0, 12500));
    case 'star5': return star(5, 0.2);
    case 'star6': return star(6, a(0, 28868));
    case 'star7': return star(7, a(0, 34601));
    case 'star8': case 'star10': case 'star12': case 'star16': case 'star24': case 'star32':
      return star(Number(name.slice(4)), a(0, name === 'star10' ? 42533 : 37500));
    case 'wedgeRectCallout': return withTip(box(0, 0, 1, 1));
    case 'wedgeRoundRectCallout': return withTip(cornered(new Array<number>(4).fill(a(2, 16667))));
    case 'wedgeEllipseCallout': return withTip(ellipse.slice(0, -1));
    case 'cloud': case 'cloudCallout': return one(...bump(9));
    case 'wave': return one(...wavy(a(0, 12500) / 2 + 0.0001, a(0, 12500) / 2 + 0.0001));
    case 'lightningBolt':
      return one(
        ...([[8472, 0], [12860, 6080], [11050, 6797], [16577, 12007], [14767, 12877], [21600, 21600], [10012, 14915], [12222, 13987],
          [5022, 9705], [7602, 8382], [0, 3890]] as Point[]).map(([x, y]): Point => [x / 21600, y / 21600])
      );
    case 'heart':
      return one(
        [0.5, 0.25], ...curve([0.5, 0.25], [0.7, -0.33], [1.52, 0.25], [0.5, 1]), ...curve([0.5, 1], [-0.52, 0.25], [0.3, -0.33], [0.5, 0.25])
      );
    case 'can': case 'flowChartMagneticDisk': return can();
    case 'cube': {
      const [x, y] = [sx * a(0, 25000), sy * a(0, 25000)];
      return [[[x, 0], [1, 0], [1, 1 - y], [1 - x, 1], [0, 1], [0, y]], box(0, y, 1 - x, 1), [[1 - x, y], [1, 0]]];
    }
    case 'leftBracket': return bracket();
    case 'rightBracket': return mirror(bracket());
    case 'leftBrace': return brace();
    case 'rightBrace': return mirror(brace());
  }
  return undefined;
}

/** How much of a shape's width and height lies outside its text, from the left, top, right and bottom. */
export function textMargins(name: string, [sx, sy]: Point, adjust: (number | undefined)[] = []): [number, number, number, number] {
  const a = (i: number, otherwise: number) => (adjust[i] ?? otherwise) / 100000;
  const even = (x: number, y = x): [number, number, number, number] => [x, y, x, y];
  switch (name) {
    case 'ellipse': case 'flowChartConnector': case 'donut': case 'teardrop': case 'wedgeEllipseCallout': case 'cloud': return even(0.1464);
    case 'roundRect': return even(sx * Math.min(0.5, a(0, 16667)) * 0.2929, sy * Math.min(0.5, a(0, 16667)) * 0.2929);
    case 'wedgeRoundRectCallout': return even(sx * a(2, 16667) * 0.2929, sy * a(2, 16667) * 0.2929);
    case 'flowChartAlternateProcess': case 'round2SameRect': return even(sx * 0.049, sy * 0.049);
    case 'flowChartTerminator': return even(0.047, 0.1464);
    case 'diamond': case 'flowChartDecision': return even(0.25);
    case 'triangle': case 'flowChartExtract': return [a(0, 50000) / 2, 0.5, (1 - a(0, 50000)) / 2, 0];
    case 'flowChartMerge': return [0.25, 0, 0.25, 0.5];
    case 'rtTriangle': return [1 / 12, 7 / 12, 5 / 12, 1 / 12];
    case 'octagon': return even((sx * a(0, 29289)) / 2, (sy * a(0, 29289)) / 2);
    case 'hexagon': case 'flowChartPreparation': return even(Math.min(0.2, sx * 0.25), 0.1);
    case 'pentagon': return [0.191, 0.2, 0.191, 0];
    case 'plus': return a(0, 25000) * sx < 0.35 ? [0, sy * a(0, 25000), 0, sy * a(0, 25000)] : even(0);
    case 'parallelogram': case 'flowChartInputOutput': return even(Math.min(0.2, sx * 0.25), 0);
    case 'trapezoid': case 'flowChartManualOperation': return even(Math.min(0.2, sx * 0.2), 0);
    case 'homePlate': return [0, 0, (sx * a(0, 50000)) / 2, 0];
    case 'chevron': return even(sx * a(0, 50000) < 0.5 ? sx * a(0, 50000) : 0, 0);
    case 'rightArrow': case 'notchedRightArrow': return [0, (1 - a(0, 50000)) / 2, 0, (1 - a(0, 50000)) / 2];
    case 'leftArrow': case 'leftRightArrow': return even(0, (1 - a(0, 50000)) / 2);
    case 'upArrow': case 'downArrow': case 'upDownArrow': return even((1 - a(0, 50000)) / 2, 0);
    case 'can': case 'flowChartMagneticDisk': return [0, a(0, 25000) * sy, 0, (a(0, 25000) * sy) / 2];
    case 'cube': return [0, sy * a(0, 25000), sx * a(0, 25000), 0];
    case 'frame': case 'bevel': return even(sx * a(0, 12500), sy * a(0, 12500));
    case 'flowChartDocument': return [0, 0, 0, 0.18];
    case 'star5': return [0.31, 0.38, 0.31, 0.24];
    case 'star4': case 'star6': case 'star7': case 'star8': case 'star10': case 'star12': case 'heart': return even(0.2);
  }
  return even(0);
}
