import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument, PDFName, PDFRawStream, PDFString, StandardFonts, decodePDFRawStream } from 'pdf-lib';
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
