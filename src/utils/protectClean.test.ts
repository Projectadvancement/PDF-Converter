import test from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import {
  PDFDict,
  PDFDocument,
  PDFName,
  PDFRawStream,
  PDFRef,
  PDFString,
  StandardFonts,
  decodePDFRawStream,
} from 'pdf-lib';
import { cleanPdfDocument } from './protectClean';

// Page 1 has a safe link, a "launch a program" link and a form field. Page 2 holds TOPSECRET and is
// then removed with removePage(), which leaves the page and its text hidden inside the file.
async function makeMessyPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  doc.setAuthor('Alice Example');
  doc.setTitle('Internal plan');
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const first = doc.addPage([300, 300]);
  const second = doc.addPage([300, 300]);
  second.drawText('TOPSECRET', { x: 20, y: 150, size: 18, font });
  first.drawText('Visible text', { x: 20, y: 250, size: 14, font });
  const goTo = doc.context.register(
    doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [0, 0, 50, 50], A: { S: 'GoTo', D: [first.ref, 'Fit'] } })
  );
  const launch = doc.context.register(
    doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [60, 0, 110, 50], A: { S: 'Launch', F: 'evil.exe' } })
  );
  first.node.set(PDFName.of('Annots'), doc.context.obj([goTo, launch]));
  doc.getForm().createTextField('customer_name').addToPage(first, { x: 20, y: 100, width: 120, height: 20 });
  await doc.attach(Buffer.from('payroll data'), 'payroll.txt', { mimeType: 'text/plain' });
  doc.catalog.set(PDFName.of('OpenAction'), doc.context.obj({ S: 'JavaScript', JS: 'app.alert(1)' }));
  doc.removePage(1);
  return doc.save();
}

// pdf-lib writes text as hex strings, so look for both spellings of a word.
function hasWord(body: string, word: string): boolean {
  return body.includes(word) || body.toUpperCase().includes(Buffer.from(word).toString('hex').toUpperCase());
}

function scan(doc: PDFDocument) {
  const found = { secret: false, visible: false, pageObjects: 0, filespecs: 0 };
  for (const [, obj] of doc.context.enumerateIndirectObjects()) {
    const text = obj.toString();
    if (obj instanceof PDFRawStream) {
      const body = Buffer.from(decodePDFRawStream(obj).decode()).toString('latin1');
      if (hasWord(body, 'TOPSECRET')) found.secret = true;
      if (hasWord(body, 'Visible text')) found.visible = true;
    }
    if (text.includes('/Type /Page') && !text.includes('/Type /Pages')) found.pageObjects++;
    if (text.includes('/Type /Filespec')) found.filespecs++;
  }
  return found;
}

test('cleaning removes hidden details and content but keeps links, form fields and visible text', async () => {
  const messy = await PDFDocument.load(await makeMessyPdf(), { updateMetadata: false });
  const control = scan(messy);
  // Control: the messy file really contains the hidden things, so the checks below can see them.
  assert.equal(control.secret, true);
  assert.equal(control.filespecs, 1);
  assert.equal(messy.getAuthor(), 'Alice Example');

  const report = cleanPdfDocument(messy, { removeDetails: true, removeHiddenContent: true });
  const clean = await PDFDocument.load(await messy.save(), { updateMetadata: false });
  const after = scan(clean);

  assert.equal(after.secret, false);
  assert.equal(after.filespecs, 0);
  assert.equal(after.pageObjects, 1);
  assert.equal(clean.getPageCount(), 1);
  assert.equal(clean.getAuthor(), undefined);
  assert.equal(clean.getTitle(), undefined);
  assert.equal(clean.catalog.has(PDFName.of('OpenAction')), false);
  assert.deepEqual(clean.getForm().getFields().map((f) => f.getName()), ['customer_name']);
  assert.equal(report.length >= 4, true);

  assert.equal(after.visible, true);

  const links = clean.getPage(0).node.Annots()!.asArray().map((ref) => String(clean.context.lookup(ref)));
  assert.equal(links.some((l) => l.includes('/GoTo')), true);
  assert.equal(links.some((l) => l.includes('Launch')), false);
});

test('cleaning only the details leaves attachments alone', async () => {
  const doc = await PDFDocument.load(await makeMessyPdf(), { updateMetadata: false });
  cleanPdfDocument(doc, { removeDetails: true, removeHiddenContent: false });
  const out = await PDFDocument.load(await doc.save(), { updateMetadata: false });
  assert.equal(out.getAuthor(), undefined);
  assert.equal(scan(out).filespecs, 1);
  assert.equal(out.catalog.has(PDFName.of('OpenAction')), true);
});

test('cleaning drops removed pages that a link or form still holds, and the details inside figures', async () => {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const first = doc.addPage([300, 300]);
  const second = doc.addPage([300, 300]);
  first.drawText('Visible text', { x: 20, y: 250, size: 14, font });
  second.drawText('TOPSECRET', { x: 20, y: 150, size: 18, font });
  const link = doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [0, 0, 50, 50], Dest: [second.ref, 'Fit'] });
  first.node.set(PDFName.of('Annots'), doc.context.obj([doc.context.register(link)]));
  const form = doc.getForm();
  const place = { x: 20, y: 100, width: 120, height: 20 };
  form.createTextField('kept').addToPage(first, place);
  const gone = form.createTextField('gone.answer');
  gone.setText('TOPSECRET');
  gone.addToPage(second, place);
  const both = form.createTextField('both');
  both.addToPage(first, place);
  both.addToPage(second, place);
  const figure = doc.context.stream('', {
    'PTEX.FileName': PDFString.of('./figures/plan.pdf'),
    'PTEX.InfoDict': { Author: PDFString.of('Alice Example') },
  });
  first.node.Resources()!.set(PDFName.of('XObject'), doc.context.obj({ Fig: doc.context.register(figure) }));
  doc.removePage(1);

  const messy = await PDFDocument.load(await doc.save(), { updateMetadata: false });
  assert.equal(scan(messy).pageObjects, 2);
  const report = cleanPdfDocument(messy, { removeDetails: true, removeHiddenContent: true });
  const clean = await PDFDocument.load(await messy.save(), { updateMetadata: false });
  const after = scan(clean);
  assert.deepEqual([after.pageObjects, after.secret, after.visible], [1, false, true]);
  assert.deepEqual(clean.getForm().getFields().map((f) => f.getName()), ['kept', 'both']);
  assert.ok(report.some((line) => line.startsWith('1 hidden old page')));
  const everything = clean.context.enumerateIndirectObjects().map(([, obj]) => String(obj)).join();
  assert.equal(hasWord(everything, 'TOPSECRET') || everything.includes('PTEX'), false);
});

/** Cleans a saved copy and returns everything left in it as one text, with the report. */
async function cleanAndRead(doc: PDFDocument) {
  const messy = await PDFDocument.load(await doc.save({ useObjectStreams: false }), { updateMetadata: false });
  const report = cleanPdfDocument(messy, { removeDetails: true, removeHiddenContent: true });
  const clean = await PDFDocument.load(await messy.save(), { updateMetadata: false });
  const everything = clean.context
    .enumerateIndirectObjects()
    .map(([, obj]) => String(obj) + (obj instanceof PDFRawStream ? Buffer.from(obj.contents).toString('latin1') : ''))
    .join('\n');
  return { clean, report, everything };
}

test('an attachment goes even when a pop-up, reply, bookmark or the reading order still points at it', async () => {
  const doc = await PDFDocument.create();
  const page = doc.addPage([300, 300]);
  const { context } = doc;
  const add = (obj: Record<string, any>) => context.register(context.obj(obj));
  const attach = () => {
    const file = context.register(context.stream('TOPSECRET', { Type: 'EmbeddedFile' }));
    return add({ Type: 'Filespec', F: PDFString.of('TOPSECRET.txt'), EF: { F: file } });
  };
  const pin = add({ Type: 'Annot', Subtype: 'FileAttachment', Rect: [0, 0, 20, 20], FS: attach() });
  const popup = add({ Type: 'Annot', Subtype: 'Popup', Rect: [0, 0, 20, 20], Parent: pin });
  const reply = add({
    Type: 'Annot', Subtype: 'Text', Rect: [0, 0, 20, 20], IRT: pin,
    M: PDFString.of('TOPSECRET'), Contents: PDFString.of('Kept words'),
  });
  page.node.set(PDFName.of('Annots'), context.obj([pin, popup, reply]));
  const bookmark = add({ Title: PDFString.of('Kept bookmark'), A: { S: 'Launch', F: attach() } });
  doc.catalog.set(PDFName.of('Outlines'), add({ First: bookmark, Last: bookmark }));
  const tag = add({ Type: 'StructElem', S: 'Annot', K: { Type: 'OBJR', Obj: pin, Pg: page.ref } });
  doc.catalog.set(PDFName.of('StructTreeRoot'), add({ Type: 'StructTreeRoot', K: tag }));

  const { report, everything } = await cleanAndRead(doc);
  assert.equal(everything.includes('TOPSECRET'), false);
  assert.ok(everything.includes('Kept words') && everything.includes('Kept bookmark'));
  assert.ok(report.includes('2 attached files removed'));
});

test('answers, descriptions and pictures of a deleted page go, and those of the other pages stay', async () => {
  const doc = await PDFDocument.create();
  const { context } = doc;
  const pages = [doc.addPage([300, 300]), doc.addPage([300, 300])];
  const add = (obj: Record<string, any>) => context.register(context.obj(obj));
  const words = ['Kept', 'TOPSECRET'];
  const picture = (word: string) =>
    context.register(context.stream(word, { Type: 'XObject', Subtype: 'Image', Width: 1, Height: 1 }));
  // Both pages use one list of pictures.
  const resources = add({ XObject: { Im0: picture('Kept picture'), Im1: picture('TOPSECRET') } });
  const fields: PDFRef[] = [];
  const tags: PDFRef[] = [];
  pages.forEach((page, i) => {
    page.node.set(PDFName.of('Resources'), resources);
    page.node.set(PDFName.of('Contents'), context.register(context.stream(`q /Im${i} Do Q`)));
    // Without /P, the link from a field back to its page, which many programs leave out.
    fields.push(add({
      Type: 'Annot', Subtype: 'Widget', FT: 'Tx', Rect: [0, 0, 50, 20],
      T: PDFString.of(`field${i}`), V: PDFString.of(`${words[i]} answer`),
    }));
    page.node.set(PDFName.of('Annots'), context.obj([fields[i]]));
    tags.push(add({ Type: 'StructElem', S: 'Figure', Alt: PDFString.of(`${words[i]} description`), Pg: page.ref, K: 0 }));
  });
  doc.catalog.set(PDFName.of('AcroForm'), add({ Fields: fields }));
  doc.catalog.set(
    PDFName.of('StructTreeRoot'),
    add({ Type: 'StructTreeRoot', K: tags, ParentTree: { Nums: [0, [tags[0]], 1, [tags[1]]] } })
  );
  doc.removePage(1);

  const { report, everything } = await cleanAndRead(doc);
  assert.equal(everything.includes('TOPSECRET'), false);
  for (const kept of ['Kept answer', 'Kept description', 'Kept picture']) assert.ok(everything.includes(kept), kept);
  assert.ok(report.includes('Leftover data from earlier edits removed'));
});

test('a font that happens to be called like a hidden thing stays, so its words stay readable', async () => {
  const doc = await PDFDocument.create();
  const page = doc.addPage([300, 300]);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  page.node.setFontDictionary(PDFName.of('AA'), font.ref);
  const { clean, report } = await cleanAndRead(doc);
  assert.ok(clean.getPage(0).node.Resources()!.lookup(PDFName.of('Font'), PDFDict).has(PDFName.of('AA')));
  assert.equal(report.some((line) => line.startsWith('Scripts')), false);
});

test('a damaged form that lists the pages as a field does not take the pages away', async () => {
  const doc = await PDFDocument.create();
  doc.addPage([300, 300]);
  doc.catalog.set(PDFName.of('AcroForm'), doc.context.obj({ Fields: [doc.catalog.get(PDFName.of('Pages'))!] }));
  const { clean } = await cleanAndRead(doc);
  assert.equal(clean.getPageCount(), 1);
});

test('photos lose their hidden place and camera data, and nothing of the picture itself', async () => {
  const note = (marker: number, text: string) => {
    const body = Buffer.from(text, 'latin1');
    return Buffer.concat([Buffer.from([0xff, marker, 0, body.length + 2]), body]);
  };
  const start = Buffer.from([0xff, 0xd8]);
  const size = note(0xe0, 'JFIF\0 size');
  const colours = Buffer.concat([note(0xe2, 'ICC_PROFILE\0 colours'), note(0xee, 'Adobe colours')]);
  // Inside a picture, FF 00 and FF D0 are ordinary data, not the start of a note.
  const picture = Buffer.concat([note(0xda, 'scan'), Buffer.from([1, 0xff, 0, 2, 0xff, 0xd0, 3, 0xff, 0xd9])]);
  const jpeg = Buffer.concat([
    start, size, note(0xe1, 'Exif\0\0TOPSECRET'), colours, note(0xed, 'TOPSECRET'), note(0xfe, 'TOPSECRET'),
    Buffer.from('loose end, TOPSECRET'),
    picture, Buffer.from('TOPSECRET video '.repeat(8)),
  ]);
  const box = (kind: string, text: string) => {
    const head = Buffer.alloc(4);
    head.writeUInt32BE(text.length + 8);
    return Buffer.concat([head, Buffer.from(kind + text, 'latin1')]);
  };
  const jpeg2000 = Buffer.concat([box('jP  ', 'sign'), box('uuid', 'TOPSECRET'), box('jp2c', 'Kept dots')]);

  const doc = await PDFDocument.create();
  const page = doc.addPage([300, 300]);
  const { context } = doc;
  const add = (bytes: Uint8Array, Filter: string | string[]) =>
    context.register(PDFRawStream.of(context.obj({ Type: 'XObject', Subtype: 'Image', Filter }) as PDFDict, bytes));
  const photos = [add(jpeg, 'DCTDecode'), add(deflateSync(jpeg), ['FlateDecode', 'DCTDecode']), add(jpeg2000, 'JPXDecode')];
  // Not in the page's list of pictures, because pictures no page draws are left out there.
  page.node.set(PDFName.of('Group'), context.obj({ Photos: photos }));

  const { clean, report, everything } = await cleanAndRead(doc);
  assert.equal(everything.includes('TOPSECRET'), false);
  assert.ok(report.includes('Hidden photo data removed from 3 pictures'));
  const kept = clean.context.enumerateIndirectObjects().flatMap(([, obj]) =>
    obj instanceof PDFRawStream && obj.dict.get(PDFName.of('Subtype')) === PDFName.of('Image') ? [Buffer.from(obj.contents)] : []
  );
  const wanted = Buffer.concat([start, size, colours, picture]);
  assert.deepEqual(kept.map((bytes) => bytes.equals(wanted)), [true, true, false]);
  assert.equal(kept[2].length, jpeg2000.length);
  assert.ok(kept[2].includes('Kept dots'));
});
