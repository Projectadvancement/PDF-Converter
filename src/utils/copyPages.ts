import {
  PDFArray,
  PDFContentStream,
  PDFDict,
  type PDFDocument,
  PDFHexString,
  PDFName,
  PDFNull,
  type PDFObject,
  PDFObjectCopier,
  PDFPage,
  PDFPageLeaf,
  PDFRawStream,
  PDFRef,
  PDFStream,
  PDFString,
  decodePDFRawStream,
} from 'pdf-lib';

const name = PDFName.of;

function isFormPart(obj: PDFObject): boolean {
  if (!(obj instanceof PDFDict)) return false;
  return (
    obj.get(name('Subtype')) === name('Widget') ||
    obj.has(name('FT')) ||
    (obj.has(name('Kids')) && obj.has(name('T')))
  );
}

const linkedPartsCache = new WeakMap<PDFDocument, PDFRef[]>();

/** Every page and form field: the objects through which one page can drag others along. */
function findLinkedParts(doc: PDFDocument): PDFRef[] {
  let refs = linkedPartsCache.get(doc);
  if (!refs) {
    spellOutNamedLinks(doc);
    refs = doc.context
      .enumerateIndirectObjects()
      .filter(([, obj]) => obj instanceof PDFPageLeaf || isFormPart(obj))
      .map(([ref]) => ref);
    linkedPartsCache.set(doc, refs);
  }
  return refs;
}

/** Links can name a place that only the document's own index knows. This writes the place into the link. */
function spellOutNamedLinks(doc: PDFDocument): void {
  const { context, catalog } = doc;
  const places = new Map<string, PDFArray>();
  const addPlace = (key: PDFObject | undefined, value: PDFObject | undefined) => {
    const found = context.lookup(value);
    const place = found instanceof PDFDict ? context.lookup(found.get(name('D'))) : found;
    const label = nameOf(key);
    if (label !== undefined && place instanceof PDFArray) places.set(label, place);
  };
  const nameOf = (obj: PDFObject | undefined) => {
    const found = context.lookup(obj);
    return found instanceof PDFString || found instanceof PDFHexString || found instanceof PDFName
      ? found.decodeText()
      : undefined;
  };

  const oldIndex = context.lookup(catalog.get(name('Dests')));
  if (oldIndex instanceof PDFDict) for (const [key, value] of oldIndex.entries()) addPlace(key, value);
  const indexes = context.lookup(catalog.get(name('Names')));
  const queue = indexes instanceof PDFDict ? [indexes.get(name('Dests'))] : [];
  const seen = new Set<PDFObject>();
  while (queue.length > 0) {
    const node = context.lookup(queue.pop());
    if (!(node instanceof PDFDict) || seen.has(node)) continue;
    seen.add(node);
    const entries = context.lookup(node.get(name('Names')));
    if (entries instanceof PDFArray) {
      for (let i = 0; i + 1 < entries.size(); i += 2) addPlace(entries.get(i), entries.get(i + 1));
    }
    const kids = context.lookup(node.get(name('Kids')));
    if (kids instanceof PDFArray) queue.push(...kids.asArray());
  }
  if (places.size === 0) return;

  for (const page of doc.getPages()) {
    const annots = context.lookup(page.node.get(name('Annots')));
    if (!(annots instanceof PDFArray)) continue;
    for (const entry of annots.asArray()) {
      const annot = context.lookup(entry);
      if (!(annot instanceof PDFDict) || annot.get(name('Subtype')) !== name('Link')) continue;
      const action = context.lookup(annot.get(name('A')));
      const goTo =
        action instanceof PDFDict && action.get(name('S')) === name('GoTo') ? action : undefined;
      const place = places.get(nameOf(annot.get(name('Dest')) ?? goTo?.get(name('D'))) ?? '');
      if (!place) continue;
      if (goTo) annot.delete(name('A'));
      annot.set(name('Dest'), place);
    }
  }
}

function readContents(page: PDFPageLeaf): string | null {
  const contents = page.Contents();
  const streams = contents instanceof PDFArray ? contents.asArray() : [contents];
  const parts: string[] = [];
  for (const entry of streams) {
    const stream = entry instanceof PDFRef ? page.context.lookup(entry) : entry;
    try {
      if (stream instanceof PDFContentStream) {
        parts.push(new TextDecoder('latin1').decode(stream.getUnencodedContents()));
      } else if (stream instanceof PDFRawStream) {
        parts.push(new TextDecoder('latin1').decode(decodePDFRawStream(stream).decode()));
      } else if (stream) {
        return null;
      }
    } catch {
      return null;
    }
  }
  return parts.join('\n');
}

/**
 * Some programs give all pages one shared list of pictures. This drops the ones the page never
 * draws, which would otherwise travel along unseen. When in doubt, everything is kept.
 */
export function withoutUnusedPictures(original: PDFPageLeaf): PDFPageLeaf {
  const page = original.clone();
  const { context } = page;
  const resources = page.Resources();
  const pictures = resources && context.lookup(resources.get(name('XObject')));
  if (!resources || !(pictures instanceof PDFDict)) return page;
  const contents = readContents(page);
  if (contents === null || /#[0-9a-f]{2}/i.test(contents)) return page;

  const isUsed = (key: PDFName) => {
    const text = key.toString();
    if (text.includes('#')) return true;
    const literal = text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp(`${literal}(?=[\\s/\\[\\]()<>{}%]|$)`).test(contents);
  };
  const unused = pictures.keys().filter((key) => !isUsed(key));
  if (unused.length === 0) return page;

  // Drawings and fonts without a list of their own fall back on the page's list.
  const fonts = context.lookup(resources.get(name('Font')));
  const borrowsList = [
    ...pictures.keys().filter((key) => !unused.includes(key)).map((key) => pictures.get(key)),
    ...(fonts instanceof PDFDict ? fonts.values() : []),
  ].some((entry) => {
    const obj = entry instanceof PDFRef ? context.lookup(entry) : entry;
    const dict = obj instanceof PDFStream ? obj.dict : obj;
    if (!(dict instanceof PDFDict) || dict.has(name('Resources'))) return false;
    const subtype = dict.get(name('Subtype'));
    return subtype === name('Form') || subtype === name('Type3');
  });
  if (borrowsList) return page;

  const keptPictures = pictures.clone();
  for (const key of unused) keptPictures.delete(key);
  const keptResources = resources.clone();
  keptResources.set(name('XObject'), keptPictures);
  page.set(name('Resources'), keptResources);
  return page;
}

/**
 * Copies pages into another document. pdf-lib's own copyPages follows links and form fields, so
 * pages left out on purpose stay hidden in the new file; it also breaks links between pages, and
 * fields can no longer be filled in. Here nothing but the chosen pages is copied, and links and
 * fields among them keep working.
 */
export async function copyPagesInto(
  target: PDFDocument,
  source: PDFDocument,
  indices: number[] = source.getPageIndices()
): Promise<PDFPage[]> {
  await source.flush();
  const src = source.context;
  const sourcePages = source.getPages();
  const lookupDict = (obj: PDFObject | undefined) => {
    const found = obj instanceof PDFRef ? src.lookup(obj) : obj;
    return found instanceof PDFDict ? found : undefined;
  };

  // The fields shown on the chosen pages, with the groups they belong to.
  const keptFields = new Set<PDFObject>();
  const topFields = new Set<PDFRef>();
  for (const index of indices) {
    const annots = src.lookup(sourcePages[index].node.get(name('Annots')));
    if (!(annots instanceof PDFArray)) continue;
    for (const annot of annots.asArray()) {
      if (lookupDict(annot)?.get(name('Subtype')) !== name('Widget')) continue;
      let node: PDFObject | undefined = annot;
      while (node && !keptFields.has(node)) {
        keptFields.add(node);
        const parent: PDFObject | undefined = lookupDict(node)?.get(name('Parent'));
        if (!parent && node instanceof PDFRef && lookupDict(node)?.has(name('T'))) topFields.add(node);
        node = parent;
      }
    }
  }

  const copier = PDFObjectCopier.for(src, target.context);
  // The copier's record of what it already copied. Filled in ahead, it sends links to the new pages
  // and turns links to anything left out into nothing.
  const copied = (copier as unknown as { traversedObjects: Map<PDFObject, PDFObject> })
    .traversedObjects;
  for (const ref of findLinkedParts(source)) if (!keptFields.has(ref)) copied.set(ref, PDFNull);
  for (const page of sourcePages) copied.set(page.ref, PDFNull);
  const newRefs = indices.map(() => target.context.nextRef());
  indices.forEach((index, i) => copied.set(sourcePages[index].ref, newRefs[i]));

  const pages = indices.map((index, i) => {
    const node = copier.copy(withoutUnusedPictures(sourcePages[index].node));
    target.context.assign(newRefs[i], node);
    return PDFPage.of(node, newRefs[i], target);
  });

  for (const field of keptFields) {
    const kids = target.context.lookup(
      (target.context.lookup(copied.get(field)) as PDFDict | undefined)?.get(name('Kids'))
    );
    if (!(kids instanceof PDFArray)) continue;
    for (let i = kids.size() - 1; i >= 0; i--) if (kids.get(i) === PDFNull) kids.remove(i);
  }

  copyLayerSettings(target, source, copied);

  const sourceForm = lookupDict(source.catalog.get(name('AcroForm')));
  if (sourceForm && topFields.size > 0) {
    addFieldsToForm(
      target,
      sourceForm,
      copier,
      [...topFields].map((ref) => copied.get(ref) as PDFRef)
    );
  }
  return pages;
}

/** Which layers are switched off is stored outside the pages; without it, hidden layers would show. */
function copyLayerSettings(
  target: PDFDocument,
  source: PDFDocument,
  copied: Map<PDFObject, PDFObject>
): void {
  const src = source.context;
  const settings = src.lookup(source.catalog.get(name('OCProperties')));
  if (!(settings instanceof PDFDict)) return;
  const listOf = (dict: PDFObject | undefined, key: string) => {
    const list = dict instanceof PDFDict ? src.lookup(dict.get(name(key))) : undefined;
    return list instanceof PDFArray ? list.asArray() : [];
  };
  const defaults = src.lookup(settings.get(name('D')));
  const startsOff =
    defaults instanceof PDFDict && defaults.get(name('BaseState')) === name('OFF');
  const switched = new Set(listOf(defaults, startsOff ? 'ON' : 'OFF'));

  for (const layer of new Set(listOf(settings, 'OCGs'))) {
    const copy = copied.get(layer);
    if (!copy) continue;
    if (!target.catalog.has(name('OCProperties'))) {
      target.catalog.set(
        name('OCProperties'),
        target.context.obj({ OCGs: [], D: { OFF: [], Order: [] } })
      );
    }
    const merged = target.catalog.lookup(name('OCProperties'), PDFDict);
    const mergedDefaults = merged.lookup(name('D'), PDFDict);
    merged.lookup(name('OCGs'), PDFArray).push(copy);
    mergedDefaults.lookup(name('Order'), PDFArray).push(copy);
    if (switched.has(layer) !== startsOff) mergedDefaults.lookup(name('OFF'), PDFArray).push(copy);
  }
}

function addFieldsToForm(
  target: PDFDocument,
  sourceForm: PDFDict,
  copier: PDFObjectCopier,
  fields: PDFRef[]
): void {
  const { context } = target;
  const form = target.catalog.getOrCreateAcroForm();
  const titleOf = (field: PDFDict) => {
    const title = context.lookup(field.get(name('T')));
    return title instanceof PDFString || title instanceof PDFHexString ? title.decodeText() : '';
  };
  const taken = new Set(form.getFields().map(([field]) => titleOf(field.dict)));

  for (const ref of fields) {
    const field = context.lookup(ref, PDFDict);
    // A signature is only valid in the file it was made in, so just its picture stays.
    if (field.get(name('FT')) === name('Sig')) continue;
    // Settings the field took from the whole form it came from.
    for (const key of ['DA', 'Q']) {
      const value = sourceForm.get(name(key));
      if (value && !field.has(name(key))) field.set(name(key), copier.copy(value));
    }
    // Two fields with one name count as a single field and would show the same answer.
    const title = titleOf(field);
    let unique = title;
    for (let i = 2; taken.has(unique); i++) unique = `${title}-${i}`;
    if (unique !== title) field.set(name('T'), PDFHexString.fromText(unique));
    taken.add(unique);
    form.addField(ref);
  }

  if (sourceForm.has(name('NeedAppearances'))) {
    form.dict.set(name('NeedAppearances'), copier.copy(sourceForm.get(name('NeedAppearances'))!));
  }
  // shortcut: when two files use one name for different form fonts, the first file's font is used.
  const extra = sourceForm.get(name('DR'));
  const extraFonts = extra && context.lookup(copier.copy(extra));
  if (!(extraFonts instanceof PDFDict)) return;
  let shared = context.lookup(form.dict.get(name('DR')));
  if (!(shared instanceof PDFDict)) {
    shared = context.obj({});
    form.dict.set(name('DR'), shared);
  }
  for (const [kind, value] of extraFonts.entries()) {
    const added = context.lookup(value);
    const existing = context.lookup((shared as PDFDict).get(kind));
    if (!existing) {
      (shared as PDFDict).set(kind, value);
    } else if (existing instanceof PDFDict && added instanceof PDFDict) {
      for (const [key, item] of added.entries()) if (!existing.has(key)) existing.set(key, item);
    }
  }
}
