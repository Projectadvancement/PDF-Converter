import {
  PDFArray,
  PDFDict,
  type PDFDocument,
  PDFName,
  type PDFObject,
  PDFPageLeaf,
  PDFPageTree,
  PDFRawStream,
  PDFRef,
  PDFStream,
} from 'pdf-lib';
import { AppError } from './errorText';
import { withoutUnusedPictures } from './copyPages';
import { brokenSignatureNote, isSigned, loadPdfForEditing, savePdf } from './loadPdf';
import { withoutPhotoData } from './photoData';
import type { ProtectOutputResult } from './protectExtras';
import { type Phrase, t } from './i18n';

export interface CleanOptions {
  removeDetails: boolean; // author, title, software, dates, comment authors, photo camera and place
  removeHiddenContent: boolean; // attached files, scripts, thumbnails
}

export interface CleanResult extends ProtectOutputResult {
  /** Plain-language lines describing what was actually found and removed. */
  report: string[];
}

// The PTEX ones are kept by LaTeX for every figure: its author, dates and file name.
const DETAIL_KEYS = [
  'Metadata',
  'PieceInfo',
  'LastModified',
  'PTEX.InfoDict',
  'PTEX.FileName',
  'Author',
  // The program that made the layers.
  'Creator',
  'CreatorInfo',
];
const FILE_KEYS = ['AF', 'EF', 'EmbeddedFiles', 'Collection'];
const HIDDEN_CONTENT_KEYS = [
  ...FILE_KEYS,
  'OpenAction',
  'AA',
  'CO',
  'JS',
  'JavaScript',
  'XFA',
  'Renditions',
  'AlternatePresentations',
  'Templates',
  'Thumb',
];
// The file inside these is counted when it is deleted; the other kinds are counted as they are found.
const FILE_ANNOTATIONS = ['/FileAttachment', '/Screen', '/RichMedia'];
const ATTACHMENT_ANNOTATIONS = new Set([...FILE_ANNOTATIONS, '/Sound', '/Movie', '/3D']);
// Lists whose keys are names somebody made up, so a font called "AA" is not an auto-run action.
const NAME_LISTS = [
  'Font',
  'XObject',
  'ExtGState',
  'ColorSpace',
  'Pattern',
  'Shading',
  'Properties',
  'CharProcs',
  'Colorants',
  'Dests',
  'RoleMap',
  'ClassMap',
];
const SAFE_ACTIONS = new Set(['/GoTo', '/URI']);

const name = PDFName.of;

function dictOf(obj: PDFObject | undefined): PDFDict | undefined {
  if (obj instanceof PDFStream) return obj.dict;
  return obj instanceof PDFDict ? obj : undefined;
}

/** Visits this dict and every dict written inline inside it (such as /Names in the catalog). */
function eachDict(node: PDFObject, visit: (dict: PDFDict) => void): void {
  const dict = dictOf(node);
  if (dict) visit(dict);
  const inside = dict ? dict.values() : node instanceof PDFArray ? node.asArray() : [];
  for (const value of inside) if (!(value instanceof PDFRef)) eachDict(value, visit);
}

/** Pages taken out of the document can hang on through a link or form field. Returns how many were deleted. */
function deleteRemovedPages({ context }: PDFDocument, shownPages: Set<PDFObject>): number {
  const removed = context
    .enumerateIndirectObjects()
    .filter(([, obj]) => obj instanceof PDFPageLeaf && !shownPages.has(obj));
  for (const [ref] of removed) context.delete(ref);
  return removed.length;
}

/** Deletes form fields (with their typed answers) that are not on any page. Returns true if there were any. */
function deleteUnseenFields({ context, catalog }: PDFDocument, shownAnnots: Set<PDFObject>): boolean {
  let deleted = false;
  const seen = new Set<PDFObject>();
  const isUnseen = (field: PDFObject): boolean => {
    const dict = dictOf(context.lookup(field));
    if (!dict || seen.has(dict)) return false;
    // A damaged form can list the pages themselves as its fields.
    if (dict instanceof PDFPageTree || dict instanceof PDFPageLeaf) return false;
    seen.add(dict);
    const kids = context.lookup(dict.get(name('Kids')));
    if (!(kids instanceof PDFArray) || kids.size() === 0) return !shownAnnots.has(dict);
    dropUnseen(kids);
    return kids.size() === 0;
  };
  const dropUnseen = (list: PDFArray) => {
    for (let i = list.size() - 1; i >= 0; i--) {
      const field = list.get(i);
      if (!isUnseen(field)) continue;
      list.remove(i);
      if (field instanceof PDFRef) context.delete(field);
      deleted = true;
    }
  };
  const fields = context.lookup(dictOf(context.lookup(catalog.get(name('AcroForm'))))?.get(name('Fields')));
  if (fields instanceof PDFArray) dropUnseen(fields);
  return deleted;
}

/**
 * The reading order for screen readers holds picture descriptions and text of its own. Deletes the
 * parts that belong to pages no longer there. Returns true if there were any.
 */
function deleteUnseenTags({ context, catalog }: PDFDocument, shownPages: Set<PDFObject>): boolean {
  let deleted = false;
  const seen = new Set<PDFObject>();
  const isGone = (page: PDFObject | undefined) =>
    page !== undefined && !shownPages.has(context.lookup(page) as PDFObject);
  const isUnseen = (node: PDFObject, parentPage: PDFObject | undefined): boolean => {
    const found = context.lookup(node);
    if (found instanceof PDFArray) {
      if (found.size() === 0) return isGone(parentPage);
      for (let i = found.size() - 1; i >= 0; i--) if (isUnseen(found.get(i), parentPage)) found.remove(i);
      return found.size() === 0;
    }
    const tag = dictOf(found);
    if (!tag) return isGone(parentPage);
    if (seen.has(tag)) return false;
    seen.add(tag);
    const page = tag.get(name('Pg')) ?? parentPage;
    const kids = tag.get(name('K'));
    if (!(kids ? isUnseen(kids, page) : isGone(page))) return false;
    if (node instanceof PDFRef) context.delete(node);
    deleted = true;
    return true;
  };
  const root = dictOf(context.lookup(catalog.get(name('StructTreeRoot'))));
  const top = root?.get(name('K'));
  if (top && isUnseen(top, undefined)) root?.delete(name('K'));
  return deleted;
}

/** Pages can share one list of pictures, which then still holds the pictures of a deleted page. */
function unlistUnusedPictures(pdfDoc: PDFDocument): void {
  const resources = name('Resources');
  for (const { node } of pdfDoc.getPages()) {
    const list = withoutUnusedPictures(node).getInheritableAttribute(resources);
    if (list) node.set(resources, list);
  }
  for (const [, obj] of pdfDoc.context.enumerateIndirectObjects()) {
    if (obj instanceof PDFPageTree) obj.delete(resources);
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
  let leftovers = false;
  let photos = 0;

  if (options.removeDetails) {
    if (context.trailerInfo.Info) details++;
    context.trailerInfo.Info = undefined;
    context.trailerInfo.ID = undefined;
  }

  const keys = [
    ...(options.removeDetails ? DETAIL_KEYS : []),
    ...(options.removeHiddenContent ? HIDDEN_CONTENT_KEYS : []),
  ];
  const objects = context.enumerateIndirectObjects().map(([, obj]) => obj);
  const nameLists = new Set<PDFObject | undefined>();
  const embeddedFiles = new Set<PDFObject>();
  for (const obj of objects) {
    eachDict(obj, (dict) => {
      for (const key of NAME_LISTS) nameLists.add(context.lookup(dict.get(name(key))));
      // The looks of a button are listed by state, and states have made-up names too.
      const looks = dictOf(context.lookup(dict.get(name('AP'))));
      for (const look of looks?.values() ?? []) nameLists.add(context.lookup(look));
      for (const file of dictOf(context.lookup(dict.get(name('EF'))))?.values() ?? []) embeddedFiles.add(file);
    });
  }
  nameLists.delete(undefined);

  for (const obj of objects) {
    eachDict(obj, (dict) => {
      if (nameLists.has(dict)) return;
      for (const key of keys) {
        if (!dict.delete(name(key))) continue;
        if (DETAIL_KEYS.includes(key)) details++;
        else if (key === 'Thumb') thumbnails++;
        else if (key === 'Templates') hiddenPages++;
        else if (!FILE_KEYS.includes(key)) scripts++;
      }
      // Links, bookmarks and form fields keep plain jumps and web addresses, and nothing that runs after them.
      const action = options.removeHiddenContent && context.lookup(dict.get(name('A')));
      if (!(action instanceof PDFDict) || !action.has(name('S'))) return;
      const isSafe = SAFE_ACTIONS.has(String(action.get(name('S'))));
      if (isSafe ? action.delete(name('Next')) : dict.delete(name('A'))) scripts++;
    });
  }

  const pages = pdfDoc.getPages().map((page) => page.node);
  const annotLists = pages.flatMap((page) => page.lookupMaybe(name('Annots'), PDFArray) ?? []);
  const subtypeOf = (annot: PDFDict) => String(annot.get(name('Subtype')));
  if (options.removeHiddenContent) {
    // Deleted as objects, because a reply, a pop-up or the reading order can point at them as well.
    for (const entry of annotLists.flatMap((list) => list.asArray())) {
      const annot = context.lookup(entry);
      if (!(annot instanceof PDFDict) || !ATTACHMENT_ANNOTATIONS.has(subtypeOf(annot))) continue;
      if (!FILE_ANNOTATIONS.includes(subtypeOf(annot))) attachedFiles++;
      for (const ref of [entry, annot.get(name('Popup'))]) if (ref instanceof PDFRef) context.delete(ref);
    }
  }
  const shownAnnots = new Set<PDFObject>();
  for (const annots of annotLists) {
    for (let i = annots.size() - 1; i >= 0; i--) {
      const annot = context.lookup(annots.get(i));
      if (
        !(annot instanceof PDFDict) ||
        (options.removeHiddenContent && ATTACHMENT_ANNOTATIONS.has(subtypeOf(annot)))
      ) {
        annots.remove(i);
        continue;
      }
      shownAnnots.add(annot);
      if (!options.removeDetails) continue;
      // On a form field, /T is the field's name, so only other annotations lose it.
      for (const key of subtypeOf(annot) === '/Widget' ? ['M'] : ['T', 'M', 'CreationDate']) {
        if (annot.delete(name(key))) details++;
      }
    }
  }

  const shownPages = new Set<PDFObject>(pages);
  hiddenPages += deleteRemovedPages(pdfDoc, shownPages);
  if (deleteUnseenFields(pdfDoc, shownAnnots)) leftovers = true;
  if (deleteUnseenTags(pdfDoc, shownPages)) leftovers = true;
  const listed = findReachable(pdfDoc);
  unlistUnusedPictures(pdfDoc);
  const reachable = findReachable(pdfDoc);
  for (const [ref, obj] of context.enumerateIndirectObjects()) {
    if (reachable.has(ref.tag)) continue;
    if (String(dictOf(obj)?.get(name('Type'))) === '/Page') hiddenPages++;
    else if (embeddedFiles.has(ref)) attachedFiles++;
    else if (listed.has(ref.tag) && obj instanceof PDFStream) leftovers = true;
    context.delete(ref);
  }

  if (options.removeDetails) {
    for (const [ref, obj] of context.enumerateIndirectObjects()) {
      const cleaned = obj instanceof PDFRawStream && withoutPhotoData(obj);
      if (!cleaned) continue;
      context.assign(ref, cleaned);
      photos++;
    }
  }

  const report: string[] = [];
  const count = (n: number, one: Phrase, many: Phrase) => report.push(t(n === 1 ? one : many, { n }));
  if (details) report.push(t('Hidden details removed (author, title, software, dates)'));
  if (photos) count(photos, 'Hidden photo data removed from {n} picture', 'Hidden photo data removed from {n} pictures');
  if (attachedFiles) count(attachedFiles, '{n} attached file removed', '{n} attached files removed');
  if (scripts) report.push(t('Scripts and auto-run actions removed'));
  if (thumbnails) count(thumbnails, '{n} page thumbnail removed', '{n} page thumbnails removed');
  if (hiddenPages) count(hiddenPages, '{n} hidden old page removed', '{n} hidden old pages removed');
  if (leftovers) report.push(t('Leftover data from earlier edits removed'));
  return report;
}

export async function cleanPdf(
  sourceFile: File,
  options: CleanOptions,
  onProgress?: (pct: number, msg: string) => void
): Promise<CleanResult> {
  if (!options.removeDetails && !options.removeHiddenContent) {
    throw new AppError(t('Choose at least one thing to remove.'));
  }

  onProgress?.(10, t('Loading PDF in memory...'));
  // updateMetadata: false stops pdf-lib from stamping its own producer and date on the file.
  const pdfDoc = await loadPdfForEditing(sourceFile, { updateMetadata: false });
  const note = brokenSignatureNote(isSigned(pdfDoc) ? [sourceFile.name] : []);

  onProgress?.(45, t('Removing hidden data...'));
  const report = cleanPdfDocument(pdfDoc, options);

  onProgress?.(85, t('Finalizing clean PDF...'));
  const blob = await savePdf(pdfDoc);
  const baseName = sourceFile.name.replace(/\.pdf$/i, '') || 'document';
  onProgress?.(100, t('Done'));

  const pageCount = pdfDoc.getPageCount();
  return {
    blob,
    note,
    fileName: `${baseName}-clean.pdf`,
    pageCount,
    stampedPages: pageCount,
    report,
  };
}
