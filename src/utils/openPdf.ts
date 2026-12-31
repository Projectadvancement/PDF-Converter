// The "legacy" build also runs in browsers that are a year or two old; the normal one does not.
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import pdfWorkerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

/**
 * Data files pdf.js asks for by name: decoders for many scanned pages (openjpeg, jbig2), character
 * maps for Chinese/Japanese/Korean text, and symbol fonts. Without them that content draws blank.
 */
class BundledPdfData {
  async fetch({ filename }: { filename: string }): Promise<Uint8Array> {
    const urls = import.meta.glob<string>(
      [
        '/node_modules/pdfjs-dist/cmaps/*.bcmap',
        '/node_modules/pdfjs-dist/standard_fonts/Foxit{Symbol,Dingbats}.pfb',
        '/node_modules/pdfjs-dist/wasm/{openjpeg,jbig2}.wasm',
      ],
      { query: '?url', import: 'default', eager: true }
    );
    const path = Object.keys(urls).find((key) => key.endsWith(`/${filename}`));
    const response = path ? await fetch(urls[path]) : null;
    if (!response?.ok) throw new Error(`PDF data file not available: ${filename}`);
    return new Uint8Array(await response.arrayBuffer());
  }
}

/**
 * Opens a PDF for viewing, drawing or reading text. Takes ownership of `data`. Whoever opens many small
 * PDFs in a row should bring one `worker` for all, as starting one takes longer than reading such a PDF.
 */
export function openPdf(
  data: Uint8Array,
  withFontNames = false,
  worker?: pdfjsLib.PDFWorker
): pdfjsLib.PDFDocumentLoadingTask {
  const task = pdfjsLib.getDocument({
    data,
    worker,
    useSystemFonts: true,
    fontExtraProperties: withFontNames,
    BinaryDataFactory: BundledPdfData,
    useWorkerFetch: false,
    // The browser's own photo reader is faster, but holds on to hundreds of megabytes, too much for a weak
    // phone. Browsers that do not tell how much memory there is keep the fast way.
    isImageDecoderSupported: ((navigator as { deviceMemory?: number }).deviceMemory ?? 8) > 2,
    // Only checked for being set: BundledPdfData finds each file by its name.
    cMapUrl: '/',
    standardFontDataUrl: '/',
    wasmUrl: '/',
  });
  // Otherwise every locked or damaged file would leave its worker, and the memory of that, until the tab closes.
  task.promise.catch(() => task.destroy()).catch(() => {});
  return task;
}

export const createPdfWorker = () => new pdfjsLib.PDFWorker();

/** Opens a PDF that will be changed later, so that a locked one is refused before any work goes into it. */
export async function openPdfForEditing(data: Uint8Array): Promise<pdfjsLib.PDFDocumentProxy> {
  const doc = await openPdf(data).promise;
  // Permissions are only listed for encrypted files.
  if (await doc.getPermissions()) {
    await doc.loadingTask.destroy();
    throw new Error('This PDF is encrypted.');
  }
  return doc;
}
