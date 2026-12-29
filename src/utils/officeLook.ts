import { type Gradient, type Part, child, children, descendants } from './docxRead';
import type { Point } from './officeShapes';

// Works out the colours, fills and lines of drawings in Office files, which mostly come from a theme.

export const PT = 1 / 12700;
export const value = (el: Element | null | undefined, name: string) => el?.getAttribute(name) || undefined;
export const num = (el: Element | null | undefined, name: string, scale = 1): number | undefined => {
  const text = value(el, name) ?? '';
  const parsed = Number.parseFloat(text);
  if (!Number.isFinite(parsed)) return undefined;
  // "Strict Open XML" files write "50%" where others write 50000.
  return parsed * (text.endsWith('%') ? 1000 : 1) * scale;
};
export const flag = (el: Element | null | undefined, name: string) => /^(1|true|on)$/.test(value(el, name) ?? '');

// ---------------------------------------------------------------- Colours

export const OFFICE_COLORS: Record<string, string> = {
  dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5',
  accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72',
};
const NAMED_COLORS: Record<string, string> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', orange: 'FFA500',
  purple: '800080', gray: '808080', grey: '808080', ltGray: 'D3D3D3', lightGray: 'D3D3D3', dkGray: 'A9A9A9', darkGray: 'A9A9A9',
  navy: '000080', teal: '008080', maroon: '800000', olive: '808000', silver: 'C0C0C0', cyan: '00FFFF', magenta: 'FF00FF',
  lime: '00FF00', pink: 'FFC0CB', brown: 'A52A2A', gold: 'FFD700', dkBlue: '00008B', darkBlue: '00008B', dkRed: '8B0000',
  darkRed: '8B0000', dkGreen: '006400', darkGreen: '006400', ltBlue: 'ADD8E6', lightBlue: 'ADD8E6', skyBlue: '87CEEB',
};
const toChannels = (hex: string) => [0, 2, 4].map((at) => Number.parseInt(hex.slice(at, at + 2), 16) / 255);
const toHex = (channels: number[]) =>
  channels.map((c) => Math.round(Math.min(1, Math.max(0, c)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
/** A colour laid over another one with some of that one showing through. */
export const mix = (over: string, under: string, share: number) => {
  const below = toChannels(under);
  return toHex(toChannels(over).map((c, i) => c * share + below[i] * (1 - share)));
};
const toLinear = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
const fromLinear = (c: number) => (c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055);

/** Changes the saturation and the lightness of a colour. */
function changeShade(channels: number[], change: (hsl: [number, number, number]) => void): number[] {
  const [r, g, b] = channels;
  const [max, min] = [Math.max(r, g, b), Math.min(r, g, b)];
  const [l, d] = [(max + min) / 2, max - min];
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1));
  const h = d === 0 ? 0 : max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  const hsl: [number, number, number] = [h, s, l];
  change(hsl);
  const [s2, l2] = [Math.min(1, Math.max(0, hsl[1])), Math.min(1, Math.max(0, hsl[2]))];
  const c = (1 - Math.abs(2 * l2 - 1)) * s2;
  const x = c * (1 - Math.abs((h % 2) - 1));
  const rgb = [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][Math.floor(h) % 6];
  return rgb.map((channel) => channel + l2 - c / 2);
}

/** Where the colours and fonts of a slide come from. */
export interface Look {
  colors: Record<string, string>;
  /** Which theme colour "background 1", "text 1" and so on stand for. */
  names: Record<string, string>;
  theme: Part;
  /** The colour that a style is used with. */
  own?: Paint;
}
export interface Paint {
  color: string;
  opacity: number;
}
export function readThemeColors(theme: Element | null): Record<string, string> {
  const colors: Record<string, string> = {};
  for (const entry of children(theme && descendants(theme, 'clrScheme')[0])) {
    const [sys, rgb] = [child(entry, 'sysClr'), child(entry, 'srgbClr')];
    const color = value(rgb, 'val') ?? value(sys, 'lastClr') ?? (sys && (/window$/i.test(value(sys, 'val') ?? '') ? 'FFFFFF' : '000000'));
    if (color) colors[entry.localName] = color;
  }
  return colors;
}

const COLOR_TAG = /^(srgbClr|schemeClr|sysClr|prstClr|scrgbClr|hslClr)$/;

export function readColor(holder: Element | null | undefined, look: Look): Paint | undefined {
  const el = children(holder).find((c) => COLOR_TAG.test(c.localName));
  if (!el) return undefined;
  const val = value(el, 'val') ?? '';
  let base: string | undefined;
  let opacity = 1;
  if (el.localName === 'srgbClr') base = /^[0-9a-f]{6}$/i.test(val) ? val : undefined;
  else if (el.localName === 'schemeClr' && val === 'phClr') [base, opacity] = [look.own?.color, look.own?.opacity ?? 1];
  else if (el.localName === 'schemeClr') base = look.colors[look.names[val] ?? val] ?? OFFICE_COLORS[look.names[val] ?? val];
  else if (el.localName === 'sysClr') base = value(el, 'lastClr') ?? (/window$/i.test(val) ? 'FFFFFF' : '000000');
  else if (el.localName === 'prstClr') base = NAMED_COLORS[val] ?? '808080';
  else if (el.localName === 'scrgbClr') base = toHex(['r', 'g', 'b'].map((name) => fromLinear(num(el, name, 1 / 100000) ?? 0)));
  if (!base) return undefined;
  let rgb = toChannels(base);
  for (const change of children(el)) {
    const amount = num(change, 'val', 1 / 100000) ?? 1;
    switch (change.localName) {
      case 'alpha': opacity = amount; break;
      case 'lumMod': rgb = changeShade(rgb, (hsl) => { hsl[2] *= amount; }); break;
      case 'lumOff': rgb = changeShade(rgb, (hsl) => { hsl[2] += amount; }); break;
      case 'satMod': rgb = changeShade(rgb, (hsl) => { hsl[1] *= amount; }); break;
      case 'satOff': rgb = changeShade(rgb, (hsl) => { hsl[1] += amount; }); break;
      case 'tint': rgb = rgb.map((c) => fromLinear(toLinear(c) * amount + 1 - amount)); break;
      case 'shade': rgb = rgb.map((c) => fromLinear(toLinear(c) * amount)); break;
    }
  }
  return { color: toHex(rgb), opacity };
}

export interface Fill extends Paint {
  gradient?: Gradient;
  picture?: { blip: Element; holder: Element; part: Part };
}

/** The fill set in `el`: null when it says "no fill", undefined when it says nothing. */
export function readFill(el: Element | null | undefined, look: Look, part: Part, group?: Fill | null): Fill | null | undefined {
  for (const fill of children(el)) {
    switch (fill.localName) {
      case 'noFill': return null;
      case 'grpFill': return group ?? null;
      case 'solidFill': return readColor(fill, look);
      case 'pattFill': {
        const [front, back] = [readColor(child(fill, 'fgClr'), look), readColor(child(fill, 'bgClr'), look)];
        const share = Number(/^pct(\d+)$/.exec(value(fill, 'prst') ?? '')?.[1] ?? 30) / 100;
        return { color: mix(front?.color ?? '000000', back?.color ?? 'FFFFFF', share), opacity: 1 };
      }
      case 'blipFill': {
        const blip = child(fill, 'blip');
        return blip ? { color: '808080', opacity: num(child(blip, 'alphaModFix'), 'amt', 1 / 100000) ?? 1, picture: { blip, holder: fill, part } } : null;
      }
      case 'gradFill': {
        const stops = children(child(fill, 'gsLst'), 'gs')
          .flatMap((stop) => {
            const paint = readColor(stop, look);
            return paint ? [{ at: Math.min(1, Math.max(0, num(stop, 'pos', 1 / 100000) ?? 0)), ...paint }] : [];
          })
          .sort((a, b) => a.at - b.at);
        if (stops.length === 0) return undefined;
        const average = stops.reduce((sum, stop) => sum + stop.opacity, 0) / stops.length;
        const fades = stops.some((stop) => Math.abs(stop.opacity - average) > 0.01);
        const middle = stops.reduce((mixed, { color }, i) => mix(color, mixed, 1 / (i + 1)), stops[0].color);
        const list: Gradient['stops'] = stops.map(({ at, color, opacity }) => ({ at, color, ...(fades && { opacity }) }));
        if (list[0].at > 0) list.unshift({ ...list[0], at: 0 });
        if (list[list.length - 1].at < 1) list.push({ ...list[list.length - 1], at: 1 });
        const angle = child(fill, 'path') ? undefined : (num(child(fill, 'lin'), 'ang', 1 / 60000) ?? 0);
        const inner = child(fill, 'path', 'fillToRect');
        const [l, tp, r, b] = ['l', 't', 'r', 'b'].map((side) => num(inner, side, 1 / 100000) ?? 0);
        const center: Point = [(l + 1 - r) / 2, (tp + 1 - b) / 2];
        return { color: middle, opacity: fades ? 1 : average, gradient: list.length > 1 ? { stops: list, angle, center } : undefined };
      }
    }
  }
  return undefined;
}

/** The fill or line that a shape takes from the theme, by its number there. */
export function readThemeStyle(ref: Element | undefined, list: 'fillStyleLst' | 'lnStyleLst', look: Look): { holder: Element; look: Look } | undefined {
  const index = num(ref, 'idx') ?? 0;
  if (index <= 0 || index === 1000) return undefined;
  const [name, at] = index > 1000 ? ['bgFillStyleLst', index - 1001] : [list, index - 1];
  const entry = children(descendants(look.theme.root!, name)[0])[at];
  if (!entry) return undefined;
  const holder = entry.ownerDocument.createElementNS('', 'holder');
  holder.appendChild(entry.cloneNode(true));
  return { holder, look: { ...look, own: readColor(ref, look) } };
}
