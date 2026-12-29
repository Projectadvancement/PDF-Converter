import {
  PDFArray,
  PDFContentStream,
  PDFDict,
  type PDFDocument,
  PDFHexString,
  PDFName,
  PDFNull,
  PDFNumber,
  type PDFObject,
  PDFObjectCopier,
  PDFPage,
  PDFPageLeaf,
  PDFRawStream,
  PDFRef,
  PDFStream,
  PDFString,
  decodePDFRawStream,
  hasUtf16BOM,
  pdfDocEncodingDecode,
  utf16Decode,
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

const readText = (doc: PDFDocument, obj: PDFObject | undefined) => {
  const found = doc.context.lookup(obj);
  return found instanceof PDFString || found instanceof PDFHexString || found instanceof PDFName
    ? found.decodeText()
    : undefined;
};

/** The entries of one of the document's own lists: places that links go to, or attached files. */
function readNameList(doc: PDFDocument, kind: 'Dests' | 'EmbeddedFiles'): [PDFObject, PDFObject][] {
  const { context, catalog } = doc;
  const found: [PDFObject, PDFObject][] = [];
  const lists = context.lookup(catalog.get(name('Names')));
  const queue = lists instanceof PDFDict ? [lists.get(name(kind))] : [];
  const seen = new Set<PDFObject>();
  while (queue.length > 0) {
    const node = context.lookup(queue.pop());
    if (!(node instanceof PDFDict) || seen.has(node)) continue;
    seen.add(node);
    const entries = context.lookup(node.get(name('Names')));
    if (entries instanceof PDFArray) {
      for (let i = 0; i + 1 < entries.size(); i += 2) found.push([entries.get(i), entries.get(i + 1)]);
    }
    const kids = context.lookup(node.get(name('Kids')));
    if (kids instanceof PDFArray) queue.push(...kids.asArray());
  }
  return found;
}

function readNamedPlaces(doc: PDFDocument): Map<string, PDFArray> {
  const { context, catalog } = doc;
  const places = new Map<string, PDFArray>();
  const oldIndex = context.lookup(catalog.get(name('Dests')));
  const all = [...(oldIndex instanceof PDFDict ? oldIndex.entries() : []), ...readNameList(doc, 'Dests')];
  for (const [key, value] of all) {
    const found = context.lookup(value);
    const place = found instanceof PDFDict ? context.lookup(found.get(name('D'))) : found;
    const label = readText(doc, key);
    if (label !== undefined && place instanceof PDFArray) places.set(label, place);
  }
  return places;
}

/** Links can name a place that only the document's own index knows. This writes the place into the link. */
function spellOutNamedLinks(doc: PDFDocument): void {
  const { context } = doc;
  const places = readNamedPlaces(doc);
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
      const place = places.get(readText(doc, annot.get(name('Dest')) ?? goTo?.get(name('D'))) ?? '');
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
    const renamed = addFieldsToForm(
      target,
      sourceForm,
      copier,
      [...topFields].map((ref) => copied.get(ref) as PDFRef)
    );
    if (renamed.size > 0) renameInScripts(target, copied.values(), renamed);
    // The fields that add up others, in the order they are worked out. Without it totals stand still.
    const order = src.lookup(sourceForm.get(name('CO')));
    const newOrder = (order instanceof PDFArray ? order.asArray() : [])
      .filter((ref) => keptFields.has(ref))
      .map((ref) => copied.get(ref)!);
    if (newOrder.length > 0) {
      const form = target.catalog.getOrCreateAcroForm().dict;
      if (!form.has(name('CO'))) form.set(name('CO'), target.context.obj([]));
      newOrder.forEach((ref) => form.lookup(name('CO'), PDFArray).push(ref));
    }
  }
  return pages;
}

/**
 * Adds the bookmarks that lead to the copied pages, with the headings above them, after those the
 * target already has. Separate from copying pages, because a bookmark can repeat redacted words.
 * shortcut: bookmarks that open a website or another file are left out, add them if anyone misses them.
 */
export function copyBookmarks(
  target: PDFDocument,
  source: PDFDocument,
  pages: PDFPage[],
  indices: number[] = source.getPageIndices()
): void {
  const src = source.context;
  const { context } = target;
  const sourcePages = source.getPages();
  const newPages = new Map<PDFObject, PDFRef>(
    indices.map((index, i) => [sourcePages[index].ref, pages[i].ref])
  );
  const places = readNamedPlaces(source);
  const copier = PDFObjectCopier.for(src, context);
  const dictAt = (obj: PDFObject | undefined) => {
    const found = src.lookup(obj);
    return found instanceof PDFDict ? found : undefined;
  };

  type Bookmark = { ref: PDFRef; dict: PDFDict; place?: PDFArray; shown: number };
  const putInto = (parentRef: PDFRef, parent: PDFDict, items: Bookmark[]) => {
    let last = parent.get(name('Last'));
    for (const { ref, dict } of items) {
      dict.set(name('Parent'), parentRef);
      if (last instanceof PDFRef) {
        dict.set(name('Prev'), last);
        context.lookup(last, PDFDict).set(name('Next'), ref);
      } else parent.set(name('First'), ref);
      parent.set(name('Last'), ref);
      last = ref;
    }
    return items.reduce((sum, { shown }) => sum + 1 + shown, 0);
  };
  const placeOf = (item: PDFDict): PDFArray | undefined => {
    const action = dictAt(item.get(name('A')));
    const goal =
      item.get(name('Dest')) ??
      (action?.get(name('S')) === name('GoTo') ? action.get(name('D')) : undefined);
    const found = src.lookup(goal);
    const place = found instanceof PDFArray ? found : places.get(readText(source, found) ?? '');
    if (!place || place.size() === 0) return undefined;
    const [at, ...view] = place.asArray();
    const page = newPages.get(at instanceof PDFNumber ? sourcePages[at.asNumber()]?.ref : at);
    return page && context.obj([page, ...view.map((value) => src.lookup(value) ?? PDFNull)]);
  };
  const seen = new Set<PDFObject>();
  const copyList = (first: PDFObject | undefined): Bookmark[] => {
    const kept: Bookmark[] = [];
    let item = dictAt(first);
    for (; item && !seen.has(item); item = dictAt(item.get(name('Next')))) {
      seen.add(item);
      const inner = copyList(item.get(name('First')));
      const place = placeOf(item) ?? inner[0]?.place;
      if (!place) continue;
      const dict = context.obj({ Dest: place });
      for (const key of ['Title', 'C', 'F']) {
        const value = item.get(name(key));
        if (value) dict.set(name(key), copier.copy(value));
      }
      const ref = context.register(dict);
      const count = src.lookup(item.get(name('Count')));
      const isOpen = count instanceof PDFNumber && count.asNumber() > 0;
      const shown = putInto(ref, dict, inner);
      if (shown > 0) dict.set(name('Count'), PDFNumber.of(isOpen ? shown : -shown));
      kept.push({ ref, dict, place, shown: isOpen ? shown : 0 });
    }
    return kept;
  };

  const items = copyList(dictAt(source.catalog.get(name('Outlines')))?.get(name('First')));
  if (items.length === 0) return;
  if (!target.catalog.has(name('Outlines'))) {
    target.catalog.set(name('Outlines'), context.register(context.obj({ Type: 'Outlines', Count: 0 })));
  }
  const root = target.catalog.lookup(name('Outlines'), PDFDict);
  const before = root.lookup(name('Count'), PDFNumber).asNumber();
  const shown = putInto(target.catalog.get(name('Outlines')) as PDFRef, root, items);
  root.set(name('Count'), PDFNumber.of(before + shown));
}

/** Whether files are attached to the document as a whole. Those pinned to a page travel with that page. */
export const hasAttachments = (doc: PDFDocument): boolean => readNameList(doc, 'EmbeddedFiles').length > 0;

/** Adds the files attached to the whole source document to those the target already has. */
export function copyAttachments(target: PDFDocument, source: PDFDocument): void {
  const files = readNameList(source, 'EmbeddedFiles');
  if (files.length === 0) return;
  const { context, catalog } = target;
  if (!catalog.has(name('Names'))) {
    catalog.set(name('Names'), context.obj({ EmbeddedFiles: { Names: [] } }));
  }
  const list = catalog
    .lookup(name('Names'), PDFDict)
    .lookup(name('EmbeddedFiles'), PDFDict)
    .lookup(name('Names'), PDFArray);
  const copier = PDFObjectCopier.for(source.context, context);
  for (const [key, file] of files) {
    // This list has to be in alphabetical order, and two files can bring the same name.
    const label = `${String(list.size() / 2 + 1).padStart(4, '0')} ${readText(source, key) ?? ''}`;
    list.push(PDFHexString.fromText(label));
    list.push(copier.copy(file));
  }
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

/** Adds the fields and gives back the new names of those whose name was already taken. */
function addFieldsToForm(
  target: PDFDocument,
  sourceForm: PDFDict,
  copier: PDFObjectCopier,
  fields: PDFRef[]
): Map<string, string> {
  const { context } = target;
  const form = target.catalog.getOrCreateAcroForm();
  const renamed = new Map<string, string>();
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
    if (unique !== title) {
      field.set(name('T'), PDFHexString.fromText(unique));
      renamed.set(title, unique);
    }
    taken.add(unique);
    form.addField(ref);
  }

  if (sourceForm.has(name('NeedAppearances'))) {
    form.dict.set(name('NeedAppearances'), copier.copy(sourceForm.get(name('NeedAppearances'))!));
  }
  // shortcut: when two files use one name for different form fonts, the first file's font is used.
  const extra = sourceForm.get(name('DR'));
  const extraFonts = extra && context.lookup(copier.copy(extra));
  if (!(extraFonts instanceof PDFDict)) return renamed;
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
  return renamed;
}

const TEXT = String.raw`"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'`;
const FIELD_CALL = new RegExp(
  String.raw`\b(getField|AFSimple_Calculate)(\s*\(\s*)((?:[^()"']|${TEXT}|\((?:[^()"']|${TEXT})*\))+)\)`,
  'g'
);

/**
 * Fields find each other by name, so totals must ask for the new names, or they add up the first file.
 * shortcut: a list of names kept in a variable for AFSimple_Calculate is not followed, add it if a form does that.
 */
export function renameFieldsInScript(script: string, renamed: Map<string, string>): string {
  const newName = (full: string) => {
    for (const [from, to] of renamed) {
      if (full === from || full.startsWith(`${from}.`)) return to + full.slice(from.length);
    }
    return full;
  };
  const renameText = (text: string, isList: boolean) => {
    const plain = text
      .slice(1, -1)
      .replace(/\\(?:u([\da-f]{4})|x([\da-f]{2})|(.))/gi, (_, u, x, char) => char ?? String.fromCharCode(parseInt(u ?? x, 16)));
    const names = isList && newName(plain) === plain ? plain.split(/,\s*/) : [plain];
    return names.some((part) => newName(part) !== part) ? JSON.stringify(names.map(newName).join(',')) : text;
  };
  return script.replace(FIELD_CALL, (whole, call: string, open: string, inside: string) => {
    if (call === 'AFSimple_Calculate') {
      // The first text is the kind of sum, such as "SUM", even if a field has that name too.
      let isKind = true;
      return `${call}${open}${inside.replace(new RegExp(TEXT, 'g'), (text) => {
        if (!isKind) return renameText(text, true);
        isKind = false;
        return text;
      })})`;
    }
    if (new RegExp(`^(?:${TEXT})\\s*$`).test(inside)) {
      return `${call}${open}${inside.replace(new RegExp(TEXT), (text) => renameText(text, false))})`;
    }
    // A name put together while the script runs, such as "price" + i, can only be changed at that moment.
    const names = JSON.stringify(Object.fromEntries(renamed));
    return `${call}${open}(function(n){var m=${names};for(var k in m)if(n===k||n.indexOf(k+".")===0)return m[k]+n.slice(k.length);return n})(String(${inside})))`;
  });
}

function renameInScripts(target: PDFDocument, copies: Iterable<PDFObject>, renamed: Map<string, string>): void {
  for (const copy of copies) {
    if (!(copy instanceof PDFDict) || !copy.has(name('JS'))) continue;
    const found = target.context.lookup(copy.get(name('JS')));
    let script: string | undefined;
    if (found instanceof PDFRawStream) {
      const bytes = decodePDFRawStream(found).decode();
      script = hasUtf16BOM(bytes) ? utf16Decode(bytes) : pdfDocEncodingDecode(bytes);
    } else script = readText(target, found);
    if (script === undefined) continue;
    const changed = renameFieldsInScript(script, renamed);
    if (changed !== script) copy.set(name('JS'), PDFHexString.fromText(changed));
  }
}
