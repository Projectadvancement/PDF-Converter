import {
  PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, type PDFObject, PDFObjectCopier, PDFRawStream, PDFRef, PDFStream, decodePDFRawStream,
} from 'pdf-lib';
import pako from 'pako';
import type { PDFPageProxy, PDFWorker } from 'pdfjs-dist';
import { limitRenderScale } from './formatters';
import { toJpeg } from './jpeg';
import { type CompressionPreset, isExtreme, StepRace } from './compressionPresets';
import { isSigned, loadPdfForEditing, savePdf } from './loadPdf';
import { createPdfWorker, openPdf } from './openPdf';

const name = PDFName.of;

/** The largest size, in inches, at which pictures of so many pixels ("800x600") are shown. */
export type ShownSizes = Map<string, [number, number]>;

/** More numbers than this in the lines and shapes of a page make it a drawing. A logo needs about 350, a frame around a scan 13. */
const DRAWING_SIZE = 200;

/**
 * Adds how large the pictures of a page are shown. pdf.js gives no other link to the picture than its pixel size.
 * Also tells whether the page has a drawing made of lines and shapes, which stays sharp however far one zooms in.
 */
export async function measurePictures(page: PDFPageProxy, ops: Record<string, number>, sizes: ShownSizes): Promise<boolean> {
  const list = await page.getOperatorList();
  type Matrix = number[];
  const multiply = (m: Matrix, n: Matrix): Matrix => [
    m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
  ];
  const base = [page.userUnit, 0, 0, page.userUnit, 0, 0];
  let ctm = base;
  const stack: Matrix[] = [];
  let drawn = 0;
  const add = (matrix: Matrix, width: number, height: number) => {
    const key = `${width}x${height}`;
    const [w, h] = sizes.get(key) ?? [0, 0];
    sizes.set(key, [Math.max(w, Math.hypot(matrix[0], matrix[1]) / 72), Math.max(h, Math.hypot(matrix[2], matrix[3]) / 72)]);
  };
  list.fnArray.forEach((fn, i) => {
    const args = list.argsArray[i];
    if (fn === ops.save) stack.push(ctm);
    else if (fn === ops.restore || fn === ops.paintFormXObjectEnd || fn === ops.endAnnotation) ctm = stack.pop() ?? ctm;
    else if (fn === ops.transform) ctm = multiply(ctm, args);
    else if (fn === ops.paintFormXObjectBegin) {
      stack.push(ctm);
      if (args?.[0]) ctm = multiply(ctm, args[0]);
    } else if (fn === ops.beginAnnotation) {
      stack.push(ctm);
      ctm = multiply(multiply(base, args[2]), args[3]);
    } else if (fn === ops.constructPath && args[0] !== ops.endPath) drawn += args[1][0]?.length ?? 0;
    else if (fn === ops.paintImageXObject) add(ctm, args[1], args[2]);
    else if (fn === ops.paintImageXObjectRepeat) {
      // Its pixel size is not told, so these pictures keep all their pixels.
    }
  });
  return drawn > DRAWING_SIZE;
}

/** Whether a colour space is plain grey or red-green-blue. Print colours (CMYK) would change, so they are left alone. */
function isScreenColor(doc: PDFDocument, space: PDFObject | undefined): boolean {
  const found = doc.context.lookup(space);
  if (found instanceof PDFName) return ['/DeviceRGB', '/DeviceGray'].includes(found.toString());
  if (!(found instanceof PDFArray)) return false;
  const kind = String(found.lookup(0));
  if (kind === '/CalRGB' || kind === '/CalGray') return true;
  const profile = found.lookup(1);
  return kind === '/ICCBased' && profile instanceof PDFStream && ['1', '3'].includes(String(profile.dict.lookup(name('N'))));
}

const sizeOf = (picture: PDFRawStream) =>
  ['Width', 'Height'].map((key) => (picture.dict.lookup(name(key)) as PDFNumber).asNumber()) as [number, number];

/** Draws one picture at the wanted size. pdf.js reads every kind of picture data that PDFs use. */
async function drawPicture(source: PDFDocument, picture: PDFRawStream, scale: number, worker?: PDFWorker) {
  const [width, height] = sizeOf(picture);
  const doc = await PDFDocument.create();
  const alone = PDFRawStream.of(picture.dict.clone(source.context), picture.contents);
  for (const key of ['SMask', 'Mask', 'Metadata', 'OC', 'Alternates']) alone.dict.delete(name(key));
  const ref = doc.context.register(PDFObjectCopier.for(source.context, doc.context).copy(alone));
  const sheet = doc.addPage([width, height]);
  sheet.node.set(name('Resources'), doc.context.obj({ XObject: { P: ref } }));
  sheet.node.set(name('Contents'), doc.context.register(doc.context.stream(`${width} 0 0 ${height} 0 0 cm /P Do`)));
  const task = openPdf(await doc.save(), false, worker);
  const canvas = document.createElement('canvas');
  try {
    const page = await (await task.promise).getPage(1);
    const viewport = page.getViewport({ scale: limitRenderScale(width, height, scale) });
    canvas.width = Math.max(1, Math.round(viewport.width));
    canvas.height = Math.max(1, Math.round(viewport.height));
    const list = await page.getOperatorList();
    if (list.fnArray.length === 0) return null;
    await page.render({ canvas, viewport }).promise;
    return canvas;
  } catch (error) {
    canvas.width = canvas.height = 0;
    throw error;
  } finally {
    await task.destroy().catch(() => {});
  }
}

/** The same picture with fewer pixels; the very same canvas if it has that size already. */
export function shrinkCanvas(canvas: HTMLCanvasElement, width: number, height: number): HTMLCanvasElement {
  const [w, h] = [Math.max(1, Math.round(width)), Math.max(1, Math.round(height))];
  if (w === canvas.width && h === canvas.height) return canvas;
  const small = document.createElement('canvas');
  small.width = w;
  small.height = h;
  const ctx = small.getContext('2d', { alpha: false, willReadFrequently: true })!;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(canvas, 0, 0, w, h);
  return small;
}

/** How see-through each pixel is, without loss. A JPEG from the browser always has colours, which is not allowed here. */
function packMask(canvas: HTMLCanvasElement): Blob {
  const { data } = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height);
  return new Blob([pako.deflate(new Uint8Array(data.length / 4).map((_, at) => data[at * 4]))]);
}

/** Lets the page answer clicks now and then during long work. */
function makeRest() {
  let rested = performance.now();
  return async () => {
    if (performance.now() - rested < 50) return;
    await new Promise((resolve) => setTimeout(resolve, 0));
    rested = performance.now();
  };
}

/** Big pictures take seconds to pack this tightly, so it goes piece by piece. */
async function packTightly(plain: Uint8Array, rest: () => Promise<void>): Promise<Uint8Array> {
  const packer = new pako.Deflate({ level: 9 });
  const piece = 256 * 1024;
  for (let at = 0; at < plain.length; at += piece) {
    packer.push(plain.subarray(at, at + piece), at + piece >= plain.length);
    await rest();
  }
  return packer.result as Uint8Array;
}

/** Packs the data of a stream tighter without changing what it holds. */
async function repack(stream: PDFRawStream, rest: () => Promise<void>): Promise<PDFRawStream> {
  const { contents } = stream;
  const dict = stream.dict.clone(stream.dict.context); // The stream itself may be needed again.
  const filter = dict.lookup(name('Filter'));
  const filters = (filter instanceof PDFArray ? filter.asArray().map((_, i) => filter.lookup(i)) : filter ? [filter] : []).map(String);
  const parms = dict.lookup(name('DecodeParms')) ?? dict.lookup(name('DP'));
  // The XMP description stays readable for programs that look for it in the file.
  if (String(dict.lookup(name('Type'))) === '/Metadata' || dict.has(name('F'))) return stream;
  try {
    let plain: Uint8Array;
    if (filters.length === 1 && filters[0] === '/FlateDecode') plain = pako.inflate(contents);
    else if (!parms && filters.every((f) => ['/FlateDecode', '/LZWDecode', '/ASCII85Decode', '/ASCIIHexDecode', '/RunLengthDecode'].includes(f))) {
      plain = filters.length ? decodePDFRawStream(stream).decode() : contents;
    } else return stream;
    if (!plain.length) return stream;
    const packed = await packTightly(plain, rest);
    if (packed.length >= contents.length) return stream;
    dict.set(name('Filter'), name('FlateDecode'));
    return PDFRawStream.of(dict, packed);
  } catch {
    return stream; // Damaged data stays exactly as it is.
  }
}

/** Every reference inside an object; `swap` may put another one in its place. */
function eachRef(object: PDFObject, swap: (ref: PDFRef) => PDFRef | void): void {
  if (object instanceof PDFStream) eachRef(object.dict, swap);
  else if (object instanceof PDFArray) {
    object.asArray().forEach((value, at) => {
      const other = value instanceof PDFRef ? swap(value) : eachRef(value, swap);
      if (other) object.set(at, other);
    });
  } else if (object instanceof PDFDict) {
    for (const [key, value] of object.entries()) {
      const other = value instanceof PDFRef ? swap(value) : eachRef(value, swap);
      if (other) object.set(key, other);
    }
  }
}

const sameBytes = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, at) => byte === b[at]);

/** Keeps one of each font, picture or other data that a file holds several times. */
function mergeCopies({ context }: PDFDocument, alsoIn: PDFObject[] = []): void {
  for (let changed = true, round = 0; changed && round < 4; round++) {
    const seen = new Map<string, [PDFRef, PDFRawStream][]>();
    const swaps = new Map<PDFRef, PDFRef>();
    for (const [ref, object] of context.enumerateIndirectObjects()) {
      if (!(object instanceof PDFRawStream) || object.contents.length < 200) continue;
      const key = `${object.contents.length} ${object.contents.subarray(0, 64).join()} ${object.dict}`;
      const twins = seen.get(key) ?? [];
      const twin = twins.find(([, other]) => sameBytes(other.contents, object.contents));
      if (twin) swaps.set(ref, twin[0]);
      else seen.set(key, [...twins, [ref, object]]);
    }
    changed = swaps.size > 0;
    if (changed) {
      for (const [, object] of context.enumerateIndirectObjects()) eachRef(object, (ref) => swaps.get(ref));
      for (const object of alsoIn) eachRef(object, (ref) => swaps.get(ref));
    }
    for (const ref of swaps.keys()) context.delete(ref);
  }
}

/** Removes everything that nothing in the file points to, such as earlier versions of changed pages. */
function dropUnused({ context }: PDFDocument): void {
  const { Root, Info } = context.trailerInfo;
  const used = new Set<PDFRef>();
  const queue: PDFObject[] = [Root, Info].filter((part) => part !== undefined);
  while (queue.length) {
    const next = queue.pop()!;
    const visit = (ref: PDFRef) => {
      if (used.has(ref)) return;
      used.add(ref);
      const target = context.lookup(ref);
      if (target) queue.push(target);
    };
    if (next instanceof PDFRef) visit(next);
    else eachRef(next, visit);
  }
  for (const [ref] of context.enumerateIndirectObjects()) if (!used.has(ref)) context.delete(ref);
}

interface Picture {
  ref: PDFRef;
  stream: PDFRawStream;
  /** The picture this is the see-through part of, which tells how large it is shown. */
  owner?: PDFRawStream;
  /** Small ones, and those whose colours would change, are only touched at an extreme step. */
  onlyExtreme: boolean;
}

interface SmallPicture {
  blob: Blob;
  width: number;
  height: number;
}

/** What an object needs in the file besides its data, and what plain objects shrink to when packed. */
const STREAM_OVERHEAD = 130;
const PACKED_SHARE = 0.3;

/**
 * Makes a PDF smaller and leaves its text, links, forms and bookmarks as they are: pictures get no more
 * pixels than a step needs, and all other data is packed tighter without loss.
 */
export class PdfShrinker {
  private readonly small = new Map<PDFRef, (SmallPicture | null)[]>();

  private constructor(
    private readonly doc: PDFDocument,
    private readonly pictures: Picture[],
    /** What the file needs without its pictures. */
    readonly fixedSize: number,
    readonly isSigned: boolean
  ) {
    this.fixedSize += pictures.length * STREAM_OVERHEAD;
    this.gentleSize = this.fixedSize + pictures.reduce((total, { stream, onlyExtreme }) => total + (onlyExtreme ? stream.contents.length : 0), 0);
  }

  /** What no step but an extreme one gets below. */
  readonly gentleSize: number;

  static async open(file: File): Promise<PdfShrinker> {
    const doc = await loadPdfForEditing(file, { updateMetadata: false });
    const { context } = doc;
    const owners = new Map<PDFRef, PDFRawStream>();
    const stencils = new Set<PDFObject | undefined>();
    for (const [, object] of context.enumerateIndirectObjects()) {
      const dict = object instanceof PDFStream ? object.dict : object;
      if (!(dict instanceof PDFDict)) continue;
      // Small page previews, and the private working copy that drawing programs hide in a PDF.
      dict.delete(name('Thumb'));
      dict.delete(name('PieceInfo'));
    }
    dropUnused(doc);
    mergeCopies(doc); // So that a logo stored once per page is not counted, or redrawn, each time.
    for (const [, object] of context.enumerateIndirectObjects()) {
      if (!(object instanceof PDFRawStream)) continue;
      const softMask = object.dict.get(name('SMask'));
      if (softMask instanceof PDFRef) owners.set(softMask, object);
      stencils.add(object.dict.get(name('Mask')));
    }

    const isNumber = (stream: PDFRawStream, key: string) => stream.dict.lookup(name(key)) instanceof PDFNumber;
    const hasMatte = (mask: PDFObject | undefined) => mask instanceof PDFStream && mask.dict.has(name('Matte'));
    const pictures: Picture[] = [];
    const rest = makeRest();
    let fixedSize = 0;
    for (const [ref, object] of context.enumerateIndirectObjects()) {
      if (!(object instanceof PDFRawStream)) {
        fixedSize += object.sizeInBytes() * PACKED_SHARE;
        continue;
      }
      const get = (key: string) => object.dict.lookup(name(key));
      if (
        String(get('Subtype')) === '/Image' &&
        object.contents.length >= 1_500 &&
        !stencils.has(ref) &&
        String(get('ImageMask')) !== 'true' &&
        isNumber(object, 'Width') &&
        isNumber(object, 'Height') &&
        !(get('Mask') instanceof PDFArray) &&
        !hasMatte(get('SMask')) &&
        !hasMatte(object) &&
        !Number(String(get('SMaskInData') ?? 0))
      ) {
        const onlyExtreme =
          owners.has(ref) || object.contents.length < 10_000 || String(get('BitsPerComponent') ?? 8) !== '8' || !isScreenColor(doc, get('ColorSpace'));
        pictures.push({ ref, stream: object, owner: owners.get(ref), onlyExtreme });
        continue;
      }
      let stream = object;
      if (String(get('Subtype')) !== '/Image') {
        object.dict.delete(name('Length')); // Written anew when saving.
        stream = await repack(object, rest);
        context.assign(ref, stream);
      }
      fixedSize += stream.contents.length + STREAM_OVERHEAD;
    }
    return new PdfShrinker(doc, pictures, fixedSize, isSigned(doc));
  }

  /**
   * Makes every picture small enough for each of the `steps`, in one round. Returns the steps that
   * stay under the `limit`. `mayGoOn` is asked once, as soon as only extreme steps are left. It is told how large
   * the last step before those would probably make the file, if that can be told.
   */
  async shrinkPictures(
    sizes: ShownSizes,
    presets: Record<number, CompressionPreset>,
    limit: number,
    onPicture?: (done: number, total: number) => void,
    mayGoOn: (gentleSize?: number) => Promise<boolean> = async () => true
  ): Promise<StepRace> {
    const steps = Object.keys(presets).map(Number);
    const race = new StepRace(steps, limit, (step) => (isExtreme(step) ? this.fixedSize : this.gentleSize));
    const bytesOf = (list: Picture[]) => list.reduce((total, { stream }) => total + stream.contents.length, 0);
    const plain = this.pictures.filter(({ onlyExtreme }) => !onlyExtreme);
    const lastGentle = steps.filter((step) => !isExtreme(step)).at(-1)!;
    let plainDone = 0;
    let asking: Promise<void> | undefined;
    const askOnce = () => {
      if (race.alive.length > 0 && race.alive.every(isExtreme)) {
        const guess = plainDone > 0 ? this.gentleSize + ((race.totals[lastGentle] - this.gentleSize) * bytesOf(plain)) / plainDone : undefined;
        asking ??= mayGoOn(guess).then((goOn) => {
          if (!goOn) race.alive = [];
        });
      }
      return asking;
    };
    const queue = this.pictures.entries();
    const workThrough = async () => {
      let worker: PDFWorker | undefined;
      try {
        for (const [at, picture] of queue) {
          await askOnce();
          if (race.alive.length === 0) break;
          onPicture?.(at + 1, this.pictures.length);
          const wanted = race.alive.filter((step) => !picture.onlyExtreme || isExtreme(step));
          if (wanted.length === 0) continue;
          worker ??= createPdfWorker();
          const results = await this.shrinkPicture(picture, wanted, presets, sizes, worker);
          for (const step of wanted) race.add(step, results[step]?.blob.size ?? picture.stream.contents.length);
          if (wanted.includes(lastGentle)) plainDone += picture.stream.contents.length;
          this.small.set(picture.ref, results);
          race.giveUp();
        }
      } finally {
        worker?.destroy();
      }
    };
    await Promise.all(Array.from({ length: picturesAtOnce() }, workThrough));
    await askOnce();
    return race;
  }

  /** One picture for each of the `wanted` steps, or nothing where the one in the file is small enough. */
  private async shrinkPicture(
    { stream, owner }: Picture,
    wanted: number[],
    presets: Record<number, CompressionPreset>,
    sizes: ShownSizes,
    worker: PDFWorker
  ): Promise<(SmallPicture | null)[]> {
    const [width, height] = sizeOf(stream);
    const shown = sizes.get(sizeOf(owner ?? stream).join('x'));
    const scaleAt = (step: number) => {
      const { dpi } = presets[step];
      // Pictures of an unknown size are taken to be as wide as a page, once it gets extreme.
      const scale = shown ? Math.max((shown[0] * dpi) / width, (shown[1] * dpi) / height) : isExtreme(step) ? (8 * dpi) / Math.max(width, height) : 1;
      return scale < 0.8 ? scale : 1;
    };
    const results: (SmallPicture | null)[] = [];
    const largest = scaleAt(wanted[0]);
    const drawn = await drawPicture(this.doc, stream, largest, worker).catch(() => null);
    if (!drawn) return results;
    for (const step of wanted) {
      const canvas = shrinkCanvas(drawn, (drawn.width * scaleAt(step)) / largest, (drawn.height * scaleAt(step)) / largest);
      const blob = owner ? packMask(canvas) : await toJpeg(canvas, presets[step].jpegQuality);
      // Saving a JPEG again costs a little quality, so it has to be worth it.
      if (blob && blob.size <= stream.contents.length * 0.85) results[step] = { blob, width: canvas.width, height: canvas.height };
      if (canvas !== drawn) canvas.width = canvas.height = 0;
    }
    drawn.width = drawn.height = 0;
    return results;
  }

  /**
   * The same PDF with a single dot for every picture. It tells how large each picture is shown, and whether there
   * is text, without reading the pictures, which takes most of the time in a big file.
   */
  async withoutPictures(): Promise<Uint8Array> {
    const { context } = this.doc;
    let jpeg = new Uint8Array();
    if (this.pictures.length > 0) {
      const dot = document.createElement('canvas');
      dot.width = dot.height = 1;
      jpeg = new Uint8Array(await (await toJpeg(dot, 0.5))!.arrayBuffer());
    }
    for (const { ref, stream } of this.pictures) {
      const dict = stream.dict.clone(context);
      for (const key of ['Length', 'DecodeParms', 'DP', 'Decode', 'SMask', 'Mask']) dict.delete(name(key));
      dict.set(name('Filter'), name('DCTDecode'));
      dict.set(name('ColorSpace'), name('DeviceRGB'));
      dict.set(name('BitsPerComponent'), PDFNumber.of(8));
      context.assign(ref, PDFRawStream.of(dict, jpeg));
    }
    try {
      return new Uint8Array(await (await savePdf(this.doc)).arrayBuffer());
    } finally {
      for (const { ref, stream } of this.pictures) context.assign(ref, stream);
    }
  }

  /** Writes the file with the pictures of one step. */
  async save(step: number, onPacking?: (done: number, total: number) => void): Promise<{ blob: Blob; changedPictures: number }> {
    const { context } = this.doc;
    let changedPictures = 0;
    for (const { ref, stream, owner } of this.pictures) {
      const small = this.small.get(ref)?.[step];
      if (!small) {
        context.assign(ref, stream);
        continue;
      }
      const dict = stream.dict.clone(context);
      for (const key of ['Length', 'DecodeParms', 'DP', 'Decode', 'Metadata', 'Alternates', 'Intent']) dict.delete(name(key));
      dict.set(name('Filter'), name(owner ? 'FlateDecode' : 'DCTDecode'));
      dict.set(name('ColorSpace'), name(owner ? 'DeviceGray' : 'DeviceRGB'));
      dict.set(name('BitsPerComponent'), PDFNumber.of(8));
      dict.set(name('Width'), PDFNumber.of(small.width));
      dict.set(name('Height'), PDFNumber.of(small.height));
      context.assign(ref, PDFRawStream.of(dict, new Uint8Array(await small.blob.arrayBuffer())));
      changedPictures++;
    }
    const rest = makeRest();
    const images = context
      .enumerateIndirectObjects()
      .filter((entry): entry is [PDFRef, PDFRawStream] => entry[1] instanceof PDFRawStream && String(entry[1].dict.lookup(name('Subtype'))) === '/Image');
    for (const [at, [ref, image]] of images.entries()) {
      onPacking?.(at + 1, images.length);
      image.dict.delete(name('Length')); // Written anew when saving.
      context.assign(ref, await repack(image, rest));
      await rest();
    }
    mergeCopies(this.doc, this.pictures.map(({ stream }) => stream));
    dropUnused(this.doc);
    return { blob: await savePdf(this.doc), changedPictures };
  }
}

/** Weak devices do one picture after the other, because each needs memory. */
const picturesAtOnce = () =>
  ((navigator as { deviceMemory?: number }).deviceMemory ?? 8) > 4 ? Math.max(1, Math.min(3, Math.floor(navigator.hardwareConcurrency / 2))) : 1;
