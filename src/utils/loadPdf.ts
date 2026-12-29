import { PDFDocument, PDFName, type LoadOptions } from 'pdf-lib';
import { t } from './i18n';

/** Turns a library error about an unreadable PDF into something a person can act on. */
export function describePdfError(err: unknown, fileName: string): string {
  if (err instanceof Error && /password|encrypted/i.test(`${err.name} ${err.message}`)) {
    return t(
      '"{name}" is locked with a password or editing restrictions, so it can\'t be used here. Save an unlocked copy first, then try again.',
      { name: fileName }
    );
  }
  return t('"{name}" could not be read. It may be damaged, or not really a PDF.', { name: fileName });
}

/**
 * Opens a PDF whose pages will be copied or changed. pdf-lib cannot decrypt, and its
 * `ignoreEncryption` option saves locked files as blank or broken pages, so they are refused.
 */
export async function loadPdfForEditing(
  bytes: ArrayBuffer | Uint8Array,
  fileName: string,
  options?: LoadOptions
): Promise<PDFDocument> {
  try {
    const doc = await PDFDocument.load(bytes, options);
    // Some files forget the page size. Viewers then use US Letter; pdf-lib would stop with an error.
    for (const { node } of doc.getPages()) {
      if (!node.getInheritableAttribute(PDFName.MediaBox)) {
        node.set(PDFName.MediaBox, doc.context.obj([0, 0, 612, 792]));
      }
    }
    return doc;
  } catch (err) {
    throw new Error(describePdfError(err, fileName));
  }
}
