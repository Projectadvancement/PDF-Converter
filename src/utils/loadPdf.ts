import { PDFDict, PDFDocument, PDFName, PDFStreamWriter, type LoadOptions, type PDFObject, type PDFRef } from 'pdf-lib';
import { describeBrowserError, FileError } from './errorText';
import { t } from './i18n';

/** Whether a library stopped at a password or at editing restrictions. */
export const isLockedError = (err: unknown): boolean =>
  err instanceof Error && /password|encrypted/i.test(`${err.name} ${err.message}`);

export const pdfError = (err: unknown, fileName: string): FileError =>
  new FileError(describePdfError(err, fileName), isLockedError(err) ? 'locked' : undefined);

/** Turns a library error about an unreadable PDF into something a person can act on. */
export function describePdfError(err: unknown, fileName: string): string {
  if (isLockedError(err)) {
    return t(
      '"{name}" is locked with a password or editing restrictions, so it can\'t be used here. Save an unlocked copy first, then try again.',
      { name: fileName }
    );
  }
  const browserError = describeBrowserError(err);
  if (browserError) return `"${fileName}": ${browserError}`;
  return t('"{name}" could not be read. It may be damaged, or not really a PDF.', { name: fileName });
}

/** File data that is never copied: pdf-lib would copy every picture when reading a file and again when copying pages. */
class SharedBytes extends Uint8Array<ArrayBuffer> {
  override slice(start?: number, end?: number) {
    return this.subarray(start, end);
  }
}

/**
 * Opens a PDF whose pages will be copied or changed. pdf-lib cannot decrypt, and its
 * `ignoreEncryption` option saves locked files as blank or broken pages, so they are refused.
 */
export async function loadPdfForEditing(file: File, options?: LoadOptions): Promise<PDFDocument> {
  try {
    const doc = await PDFDocument.load(new SharedBytes(await file.arrayBuffer()), options);
    // Viewers can still find pages in some damaged files. Here the result would be a file without any.
    if (doc.getPageCount() === 0) throw new Error('No pages found.');
    // Some files forget the page size. Viewers then use US Letter; pdf-lib would stop with an error.
    for (const { node } of doc.getPages()) {
      if (!node.getInheritableAttribute(PDFName.MediaBox)) {
        node.set(PDFName.MediaBox, doc.context.obj([0, 0, 612, 792]));
      }
    }
    return doc;
  } catch (err) {
    throw pdfError(err, file.name);
  }
}

/** Whether someone signed this file digitally. Any change to a file makes such a signature invalid. */
export const isSigned = (doc: PDFDocument): boolean =>
  doc.context.enumerateIndirectObjects().some(([, obj]) => obj instanceof PDFDict && obj.has(PDFName.of('ByteRange')));

export const brokenSignatureNote = (signedNames: string[]): string | undefined =>
  signedNames.length > 0
    ? t('Signed digitally: {names}. That signature is not valid in the new file, so keep the original too.', { names: signedNames.join(', ') })
    : undefined;

const PIECE_SIZE = 8_000_000;

/**
 * Saves a changed PDF in small pieces, which the browser can keep on disk. pdf-lib's own `save` needs
 * the whole file in memory once more, which is too much for a big scan on a phone.
 */
export async function savePdf(doc: PDFDocument): Promise<Blob> {
  await doc.flush();
  const writer = PDFStreamWriter.forContext(doc.context, 50) as unknown as {
    computeBufferSize(): Promise<{ header: Part; indirectObjects: [PDFRef, PDFObject][]; trailer: Part }>;
    shouldWaitForTick(count: number): boolean;
  };
  // pdf-lib misses nearly all its own rests, which froze the page, and Cancel with it, for seconds in a big file.
  let rested = performance.now();
  writer.shouldWaitForTick = () => {
    if (performance.now() - rested < 50) return false;
    rested = performance.now();
    return true;
  };
  type Part = Pick<PDFObject, 'sizeInBytes' | 'copyBytesInto'>;
  const { header, indirectObjects, trailer } = await writer.computeBufferSize();
  const pieces: Blob[] = [];
  let waiting: BlobPart[] = [];
  let size = 0;
  const add = (before: string, part: Part, after: string) => {
    const bytes = new Uint8Array(part.sizeInBytes());
    part.copyBytesInto(bytes, 0);
    waiting.push(before, bytes, after);
    size += bytes.length;
    if (size < PIECE_SIZE) return;
    pieces.push(new Blob(waiting));
    waiting = [];
    size = 0;
  };
  add('', header, '\n\n');
  for (const [{ objectNumber, generationNumber }, object] of indirectObjects) {
    add(`${objectNumber} ${generationNumber} obj\n`, object, '\nendobj\n\n');
  }
  add('', trailer, '');
  return new Blob([...pieces, ...waiting], { type: 'application/pdf' });
}
