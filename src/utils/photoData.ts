import { PDFArray, PDFDict, PDFName, PDFRawStream, decodePDFRawStream } from 'pdf-lib';

const startsWith = (bytes: Uint8Array, at: number, text: string) =>
  [...text].every((letter, i) => bytes[at + i] === letter.charCodeAt(0));

/** Notes a JPEG carries for itself. The three kinds kept here decide its size and colours. */
function isHiddenNote(jpeg: Uint8Array, marker: number, at: number): boolean {
  if (marker === 0xe0) return !startsWith(jpeg, at, 'JFIF');
  if (marker === 0xe2) return !startsWith(jpeg, at, 'ICC_PROFILE');
  if (marker === 0xee) return !startsWith(jpeg, at, 'Adobe');
  return (marker > 0xe0 && marker < 0xf0) || marker === 0xfe;
}

/** Leaves out camera, place and editing notes, and anything stuck on after the picture. Null when there are none. */
function cleanJpeg(jpeg: Uint8Array): Uint8Array | null {
  const kept: Uint8Array[] = [];
  let keptUntil = 0;
  let end = jpeg.length;
  let pictureStarted = false;
  let i = 0;
  while (i + 1 < jpeg.length) {
    const marker = jpeg[i + 1];
    if (jpeg[i] !== 0xff || marker === 0xff) {
      i++;
    } else if (marker < 2 || (marker >= 0xd0 && marker <= 0xd8)) {
      i += 2;
    } else if (marker === 0xd9) {
      i += 2;
      if (!pictureStarted) continue;
      // A few bytes of padding are normal; phones add whole videos here, with their own place data.
      if (jpeg.length - i > 64) end = i;
      break;
    } else {
      let next = i + 2 + ((jpeg[i + 2] << 8) | jpeg[i + 3]);
      if (marker === 0xda) pictureStarted = true;
      if (isHiddenNote(jpeg, marker, i + 4)) {
        kept.push(jpeg.subarray(keptUntil, i));
        // Some programs give a note's length wrong; its loose end goes too, or the picture could not be opened.
        while (!pictureStarted && next < jpeg.length && jpeg[next] !== 0xff) next++;
        keptUntil = next;
      }
      i = next;
    }
  }
  if (kept.length === 0 && end === jpeg.length) return null;
  kept.push(jpeg.subarray(keptUntil, end));
  const result = new Uint8Array(kept.reduce((sum, part) => sum + part.length, 0));
  let at = 0;
  for (const part of kept) {
    result.set(part, at);
    at += part.length;
  }
  return result;
}

/** Same for JPEG 2000. Its notes are blanked in place, because other parts can be found by position. */
function cleanJpeg2000(picture: Uint8Array): Uint8Array | null {
  if (!startsWith(picture, 4, 'jP  ')) return null;
  const result = picture.slice();
  const view = new DataView(result.buffer);
  let found = false;
  for (let at = 0; at + 8 <= result.length; ) {
    const length = view.getUint32(at);
    const size = length === 1 && at + 16 <= result.length ? view.getUint32(at + 12) : length || result.length - at;
    if (size < 8) break;
    if (['uuid', 'xml ', 'uinf'].some((kind) => startsWith(result, at + 4, kind))) {
      result.set([...'free'].map((letter) => letter.charCodeAt(0)), at + 4);
      result.fill(0, at + (length === 1 ? 16 : 8), at + size);
      found = true;
    }
    at += size;
  }
  return found ? result : null;
}

/**
 * The same photo without its hidden camera and place data, or null when it has none. The picture
 * itself is copied as it is, never saved again, so it keeps its quality.
 * shortcut: photos written inside a page's own drawing commands are skipped, those are tiny icons.
 */
export function withoutPhotoData(stream: PDFRawStream): PDFRawStream | null {
  const { context } = stream.dict;
  const [filterKey, parmsKey] = [PDFName.of('Filter'), PDFName.of('DecodeParms')];
  const filter = stream.dict.lookup(filterKey);
  const filters = filter instanceof PDFArray ? filter.asArray().map((entry) => context.lookup(entry)) : [filter];
  const format = filters.pop();
  const clean =
    format === PDFName.of('DCTDecode') ? cleanJpeg : format === PDFName.of('JPXDecode') ? cleanJpeg2000 : null;
  if (!clean) return null;

  const parms = stream.dict.lookup(parmsKey);
  let bytes = stream.contents;
  if (filters.length > 0) {
    // The photo was packed once more. Unpack that first; odd packings are left alone.
    const outer = context.obj({ Filter: filters as PDFName[] });
    if (parms instanceof PDFArray && parms.asArray().slice(0, -1).some((entry) => context.lookup(entry) instanceof PDFDict)) {
      return null;
    }
    try {
      bytes = decodePDFRawStream(PDFRawStream.of(outer, bytes)).decode();
    } catch {
      return null;
    }
  }
  if (clean === cleanJpeg && (bytes[0] !== 0xff || bytes[1] !== 0xd8)) return null;
  const cleaned = clean(bytes);
  if (!cleaned) return null;

  const dict = stream.dict.clone();
  dict.set(filterKey, format as PDFName);
  if (parms instanceof PDFArray) {
    const own = context.lookup(parms.asArray().at(-1));
    if (own instanceof PDFDict) dict.set(parmsKey, own);
    else dict.delete(parmsKey);
  }
  return PDFRawStream.of(dict, cleaned);
}
