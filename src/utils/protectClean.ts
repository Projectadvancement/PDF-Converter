import {
  EncryptedPDFError,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  type PDFObject,
  PDFRef,
  PDFStream,
} from 'pdf-lib';
import type { ProtectOutputResult } from './protectExtras';

export interface CleanOptions {
  removeDetails: boolean; // author, title, software, dates, comment authors
  removeHiddenContent: boolean; // attached files, scripts, thumbnails
}

export interface CleanResult extends ProtectOutputResult {
  /** Plain-language lines describing what was actually found and removed. */
  report: string[];
}

const DETAIL_KEYS = ['Metadata', 'PieceInfo'];
const HIDDEN_CONTENT_KEYS = ['OpenAction', 'AA', 'JS', 'XFA', 'AF', 'Thumb', 'EmbeddedFiles', 'JavaScript'];
const ATTACHMENT_ANNOTATIONS = new Set(['/FileAttachment', '/Sound', '/Movie', '/Screen', '/RichMedia', '/3D']);
const SAFE_ACTIONS = new Set(['/GoTo', '/URI']);

const name = PDFName.of;

function dictOf(obj: PDFObject | undefined): PDFDict | undefined {
  if (obj instanceof PDFStream) return obj.dict;
  return obj instanceof PDFDict ? obj : undefined;
}

/** Deletes the keys from this object and from any dicts written inline inside it (such as /Names in the catalog). */
function stripKeys(node: PDFObject, keys: string[], onRemoved: (key: string) => void): void {
  const dict = dictOf(node);
  if (dict) {
    for (const key of keys) {
      if (!dict.has(name(key))) continue;
      dict.delete(name(key));
      onRemoved(key);
    }
    for (const value of dict.values()) if (!(value instanceof PDFRef)) stripKeys(value, keys, onRemoved);
  } else if (node instanceof PDFArray) {
    for (const item of node.asArray()) if (!(item instanceof PDFRef)) stripKeys(item, keys, onRemoved);
  }
}

/** Tags of every object that can still be reached from the document's root. */
function findReachable(pdfDoc: PDFDocument): Set<string> {
  const { context } = pdfDoc;
  const seen = new Set<string>();
  const stack: Array<PDFObject | undefined> = [context.trailerInfo.Root, context.trailerInfo.Info];
  while (stack.length) {
    const obj = stack.pop();
    if (obj instanceof PDFRef) {
      if (seen.has(obj.tag)) continue;
      seen.add(obj.tag);
      stack.push(context.lookup(obj));
    } else if (obj instanceof PDFArray) {
      for (const item of obj.asArray()) stack.push(item);
    } else {
      const dict = dictOf(obj);
      if (dict) for (const value of dict.values()) stack.push(value);
    }
  }
  return seen;
}

/**
 * Cleans the document in place. pdf-lib saves every object it loaded, reachable or not, so after
 * unlinking things the unreachable leftovers are deleted too; otherwise they would stay in the file.
 */
export function cleanPdfDocument(pdfDoc: PDFDocument, options: CleanOptions): string[] {
  const { context } = pdfDoc;
  let details = 0;
  let scripts = 0;
  let thumbnails = 0;
  let attachedFiles = 0;
  let hiddenPages = 0;

  if (options.removeDetails) {
    if (context.trailerInfo.Info) details++;
    context.trailerInfo.Info = undefined;
    context.trailerInfo.ID = undefined;
  }

  const keys = [
    ...(options.removeDetails ? DETAIL_KEYS : []),
    ...(options.removeHiddenContent ? HIDDEN_CONTENT_KEYS : []),
  ];
  const countRemoved = (key: string) => {
    if (DETAIL_KEYS.includes(key)) details++;
    else if (key === 'Thumb') thumbnails++;
    else if (key !== 'AF' && key !== 'EmbeddedFiles') scripts++;
  };
  for (const [, obj] of context.enumerateIndirectObjects()) stripKeys(obj, keys, countRemoved);

  for (const page of pdfDoc.getPages()) {
    const annots = page.node.lookupMaybe(name('Annots'), PDFArray);
    if (!annots) continue;
    for (let i = annots.size() - 1; i >= 0; i--) {
      const annot = annots.lookupMaybe(i, PDFDict);
      if (!annot) continue;
      const subtype = String(annot.get(name('Subtype')));
      if (options.removeHiddenContent) {
        if (ATTACHMENT_ANNOTATIONS.has(subtype)) {
          annots.remove(i);
          attachedFiles++;
          continue;
        }
        const action = annot.lookupMaybe(name('A'), PDFDict);
        if (action && !SAFE_ACTIONS.has(String(action.get(name('S'))))) {
          annot.delete(name('A'));
          scripts++;
        }
      }
      // On a form field, /T is the field's name, so only other annotations lose it.
      if (options.removeDetails && subtype !== '/Widget' && annot.has(name('T'))) {
        annot.delete(name('T'));
        details++;
      }
    }
  }

  const reachable = findReachable(pdfDoc);
  for (const [ref, obj] of context.enumerateIndirectObjects()) {
    if (reachable.has(ref.tag)) continue;
    const type = String(dictOf(obj)?.get(name('Type')));
    if (type === '/Page') hiddenPages++;
    else if (type === '/Filespec') attachedFiles++;
    context.delete(ref);
  }

  const plural = (n: number, one: string, many: string) => `${n} ${n === 1 ? one : many}`;
  const report: string[] = [];
  if (details) report.push('Hidden details removed (author, title, software, dates)');
  if (attachedFiles) report.push(`${plural(attachedFiles, 'attached file', 'attached files')} removed`);
  if (scripts) report.push('Scripts and auto-run actions removed');
  if (thumbnails) report.push(`${plural(thumbnails, 'page thumbnail', 'page thumbnails')} removed`);
  if (hiddenPages) report.push(`${plural(hiddenPages, 'hidden old page', 'hidden old pages')} removed`);
  return report;
}

export async function cleanPdf(
  sourceFile: File,
  options: CleanOptions,
  onProgress?: (pct: number, msg: string) => void
): Promise<CleanResult> {
  if (!options.removeDetails && !options.removeHiddenContent) {
    throw new Error('Choose at least one thing to remove.');
  }

  onProgress?.(10, 'Loading PDF in memory...');
  const srcBytes = await sourceFile.arrayBuffer();
  let pdfDoc: PDFDocument;
  try {
    // updateMetadata: false stops pdf-lib from stamping its own producer and date on the file.
    pdfDoc = await PDFDocument.load(srcBytes, { updateMetadata: false });
  } catch (err) {
    if (err instanceof EncryptedPDFError) {
      throw new Error('This PDF is password-protected, so it cannot be cleaned. Remove its password first.');
    }
    throw err;
  }

  onProgress?.(45, 'Removing hidden data...');
  const report = cleanPdfDocument(pdfDoc, options);

  onProgress?.(85, 'Finalizing clean PDF...');
  const outBytes = await pdfDoc.save({ useObjectStreams: true });
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, 'Done');

  const pageCount = pdfDoc.getPageCount();
  return {
    blob: new Blob([new Uint8Array(outBytes)], { type: 'application/pdf' }),
    fileName: `${baseName}-clean.pdf`,
    pageCount,
    stampedPages: pageCount,
    report,
  };
}
