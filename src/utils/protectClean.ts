import {
  PDFArray,
  PDFDict,
  type PDFDocument,
  PDFName,
  type PDFObject,
  PDFPageLeaf,
  PDFRef,
  PDFStream,
} from 'pdf-lib';
import { loadPdfForEditing } from './loadPdf';
import type { ProtectOutputResult } from './protectExtras';
import { type Phrase, t } from './i18n';

export interface CleanOptions {
  removeDetails: boolean; // author, title, software, dates, comment authors
  removeHiddenContent: boolean; // attached files, scripts, thumbnails
}

export interface CleanResult extends ProtectOutputResult {
  /** Plain-language lines describing what was actually found and removed. */
  report: string[];
}

// The PTEX ones are kept by LaTeX for every figure: its author, dates and file name.
const DETAIL_KEYS = ['Metadata', 'PieceInfo', 'LastModified', 'PTEX.InfoDict', 'PTEX.FileName', 'Author'];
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

/**
 * Pages taken out of the document can hang on through a link or form field. Deletes them, with the
 * fields (and typed answers) shown only on them. Returns how many pages went.
 */
function deleteRemovedPages(pdfDoc: PDFDocument): number {
  const { context } = pdfDoc;
  const shown = new Set<PDFObject>(pdfDoc.getPages().map((page) => page.node));
  const removed = context
    .enumerateIndirectObjects()
    .filter(([, obj]) => obj instanceof PDFPageLeaf && !shown.has(obj))
    .map(([ref]) => ref);
  if (removed.length === 0) return 0;

  const isOnlyOnRemoved = (field: PDFObject): boolean => {
    const dict = dictOf(context.lookup(field));
    if (!dict) return false;
    const kids = context.lookup(dict.get(name('Kids')));
    if (!(kids instanceof PDFArray) || kids.size() === 0) {
      return removed.includes(dict.get(name('P')) as PDFRef);
    }
    dropFields(kids);
    return kids.size() === 0;
  };
  const dropFields = (list: PDFArray) => {
    for (let i = list.size() - 1; i >= 0; i--) if (isOnlyOnRemoved(list.get(i))) list.remove(i);
  };
  const form = dictOf(context.lookup(pdfDoc.catalog.get(name('AcroForm'))));
  const fields = context.lookup(form?.get(name('Fields')));
  if (fields instanceof PDFArray) dropFields(fields);

  for (const ref of removed) context.delete(ref);
  return removed.length;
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

  if (options.removeHiddenContent) hiddenPages += deleteRemovedPages(pdfDoc);
  const reachable = findReachable(pdfDoc);
  for (const [ref, obj] of context.enumerateIndirectObjects()) {
    if (reachable.has(ref.tag)) continue;
    const type = String(dictOf(obj)?.get(name('Type')));
    if (type === '/Page') hiddenPages++;
    else if (type === '/Filespec') attachedFiles++;
    context.delete(ref);
  }

  const report: string[] = [];
  const count = (n: number, one: Phrase, many: Phrase) => report.push(t(n === 1 ? one : many, { n }));
  if (details) report.push(t('Hidden details removed (author, title, software, dates)'));
  if (attachedFiles) count(attachedFiles, '{n} attached file removed', '{n} attached files removed');
  if (scripts) report.push(t('Scripts and auto-run actions removed'));
  if (thumbnails) count(thumbnails, '{n} page thumbnail removed', '{n} page thumbnails removed');
  if (hiddenPages) count(hiddenPages, '{n} hidden old page removed', '{n} hidden old pages removed');
  return report;
}

export async function cleanPdf(
  sourceFile: File,
  options: CleanOptions,
  onProgress?: (pct: number, msg: string) => void
): Promise<CleanResult> {
  if (!options.removeDetails && !options.removeHiddenContent) {
    throw new Error(t('Choose at least one thing to remove.'));
  }

  onProgress?.(10, t('Loading PDF in memory...'));
  const srcBytes = await sourceFile.arrayBuffer();
  // updateMetadata: false stops pdf-lib from stamping its own producer and date on the file.
  const pdfDoc = await loadPdfForEditing(srcBytes, sourceFile.name, { updateMetadata: false });

  onProgress?.(45, t('Removing hidden data...'));
  const report = cleanPdfDocument(pdfDoc, options);

  onProgress?.(85, t('Finalizing clean PDF...'));
  const outBytes = await pdfDoc.save({ useObjectStreams: true });
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, t('Done'));

  const pageCount = pdfDoc.getPageCount();
  return {
    blob: new Blob([new Uint8Array(outBytes)], { type: 'application/pdf' }),
    fileName: `${baseName}-clean.pdf`,
    pageCount,
    stampedPages: pageCount,
    report,
  };
}
