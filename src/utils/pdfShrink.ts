import {
  PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, type PDFObject, PDFObjectCopier, PDFRawStream, PDFRef, PDFStream, decodePDFRawStream,
} from 'pdf-lib';
import pako from 'pako';
import type { PDFPageProxy, PDFWorker } from 'pdfjs-dist';
import { limitRenderScale } from './formatters';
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

/** Draws one picture at the wanted size and saves it as JPEG. pdf.js reads every kind of picture data that PDFs use. */
async function redrawAsJpeg(source: PDFDocument, picture: PDFRawStream, scale: number, quality: number, worker?: PDFWorker) {
  const numberOf = (key: string) => (picture.dict.lookup(name(key)) as PDFNumber).asNumber();
  const [width, height] = [numberOf('Width'), numberOf('Height')];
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
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/jpeg', quality));
    return blob && { bytes: new Uint8Array(await blob.arrayBuffer()), width: canvas.width, height: canvas.height };
  } finally {
    canvas.width = canvas.height = 0;
    await task.destroy().catch(() => {});
  }
}

/** Packs the data of a stream tighter without changing what it holds. */
function repack(stream: PDFRawStream): PDFRawStream {
  const { dict, contents } = stream;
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
    const packed = pako.deflate(plain, { level: 9 });
    if (!plain.length || packed.length >= contents.length) return stream;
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
function mergeCopies({ context }: PDFDocument): void {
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
    if (changed) for (const [, object] of context.enumerateIndirectObjects()) eachRef(object, (ref) => swaps.get(ref));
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

/**
 * Makes a PDF smaller and leaves its text, links, forms and bookmarks as they are: pictures get no more
 * pixels than `dpi` needs, and all other data is packed tighter without loss.
 */
export async function shrinkPdf(
  file: File,
  sizes: ShownSizes,
  { dpi, jpegQuality }: { dpi: number; jpegQuality: number },
  onPicture?: (done: number, total: number) => void
): Promise<{ blob: Blob; changedPictures: number; isSigned: boolean }> {
  const doc = await loadPdfForEditing(file, { updateMetadata: false });
  const { context } = doc;
  const objects = context.enumerateIndirectObjects();
  const masks = new Set<PDFObject | undefined>();
  for (const [, object] of objects) {
    const dict = object instanceof PDFStream ? object.dict : object;
    if (!(dict instanceof PDFDict)) continue;
    // Small page previews, and the private working copy that drawing programs hide in a PDF.
    dict.delete(name('Thumb'));
    dict.delete(name('PieceInfo'));
    if (object instanceof PDFStream) for (const key of ['SMask', 'Mask']) masks.add(dict.get(name(key)));
  }
  dropUnused(doc);
  const wasSigned = isSigned(doc);

  const pictures = context.enumerateIndirectObjects().filter((entry): entry is [PDFRef, PDFRawStream] => {
    const [ref, object] = entry;
    if (!(object instanceof PDFRawStream) || object.contents.length < 10_000 || masks.has(ref)) return false;
    const get = (key: string) => object.dict.lookup(name(key));
    const softMask = get('SMask');
    return (
      String(get('Subtype')) === '/Image' &&
      String(get('ImageMask')) !== 'true' &&
      get('Width') instanceof PDFNumber &&
      get('Height') instanceof PDFNumber &&
      String(get('BitsPerComponent') ?? 8) === '8' &&
      !(get('Mask') instanceof PDFArray) &&
      !(softMask instanceof PDFStream && softMask.dict.has(name('Matte'))) &&
      !Number(String(get('SMaskInData') ?? 0)) &&
      isScreenColor(doc, get('ColorSpace'))
    );
  });
  let changedPictures = 0;
  let worker: PDFWorker | undefined;
  try {
    for (const [at, [ref, picture]] of pictures.entries()) {
      onPicture?.(at + 1, pictures.length);
      worker ??= createPdfWorker();
      const [width, height] = ['Width', 'Height'].map((key) => (picture.dict.lookup(name(key)) as PDFNumber).asNumber());
      const shown = sizes.get(`${width}x${height}`);
      const wanted = shown ? Math.max((shown[0] * dpi) / width, (shown[1] * dpi) / height) : 1;
      const drawn = await redrawAsJpeg(doc, picture, wanted < 0.8 ? wanted : 1, jpegQuality, worker).catch(() => null);
      // Saving a JPEG again costs a little quality, so it has to be worth it.
      if (!drawn || drawn.bytes.length > picture.contents.length * 0.85) continue;
      const dict = picture.dict.clone(context);
      for (const key of ['DecodeParms', 'Decode', 'Metadata', 'Alternates', 'Intent']) dict.delete(name(key));
      dict.set(name('Filter'), name('DCTDecode'));
      dict.set(name('ColorSpace'), name('DeviceRGB'));
      dict.set(name('BitsPerComponent'), PDFNumber.of(8));
      dict.set(name('Width'), PDFNumber.of(drawn.width));
      dict.set(name('Height'), PDFNumber.of(drawn.height));
      context.assign(ref, PDFRawStream.of(dict, drawn.bytes));
      changedPictures++;
    }
  } finally {
    worker?.destroy();
  }

  for (const [ref, object] of context.enumerateIndirectObjects()) {
    if (!(object instanceof PDFRawStream)) continue;
    object.dict.delete(name('Length')); // Written anew when saving.
    context.assign(ref, repack(object));
  }
  mergeCopies(doc);
  dropUnused(doc);
  return { blob: await savePdf(doc), changedPictures, isSigned: wasSigned };
}
