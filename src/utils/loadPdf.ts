import { PDFDocument, type LoadOptions } from 'pdf-lib';

/** Turns a library error about an unreadable PDF into something a person can act on. */
export function describePdfError(err: unknown, fileName: string): string {
  if (err instanceof Error && /password|encrypted/i.test(`${err.name} ${err.message}`)) {
    return `"${fileName}" is locked with a password or editing restrictions, so it can't be used here. Save an unlocked copy first, then try again.`;
  }
  return `"${fileName}" could not be read. It may be damaged, or not really a PDF.`;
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
    return await PDFDocument.load(bytes, options);
  } catch (err) {
    throw new Error(describePdfError(err, fileName));
  }
}
