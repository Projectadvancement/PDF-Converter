import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument, PDFName, PDFRawStream } from 'pdf-lib';
import { isSigned, loadPdfForEditing, savePdf } from './loadPdf';

const asFile = (data: Uint8Array | string, name: string) => new File([data as BlobPart], name);

test('loadPdfForEditing opens normal files and refuses locked and damaged ones in plain words', async () => {
  const doc = await PDFDocument.create();
  doc.addPage();
  const normal = await loadPdfForEditing(asFile(await doc.save(), 'ok.pdf'));
  assert.equal(normal.getPageCount(), 1);

  doc.context.trailerInfo.Encrypt = doc.context.register(doc.context.obj({ Filter: 'Standard' }));
  const locked = await doc.save({ useObjectStreams: false });
  await assert.rejects(loadPdfForEditing(asFile(locked, 'locked.pdf')), /"locked\.pdf" is locked/);

  await assert.rejects(
    loadPdfForEditing(asFile('not a pdf', 'bad.pdf')),
    /"bad\.pdf" could not be read/
  );
});

test('loadPdfForEditing gives a page without a size the size viewers use', async () => {
  const doc = await PDFDocument.create();
  doc.addPage().node.delete(PDFName.MediaBox);
  const opened = await loadPdfForEditing(asFile(await doc.save(), 'no-size.pdf'));
  assert.deepEqual(opened.getPage(0).getSize(), { width: 612, height: 792 });
});

test('a file that changed after it was chosen is not called damaged', async () => {
  const gone = asFile('', 'gone.pdf');
  gone.arrayBuffer = () => Promise.reject(new DOMException('The requested file could not be read', 'NotReadableError'));
  await assert.rejects(loadPdfForEditing(gone), /"gone\.pdf": This file could not be opened\. It was changed or moved/);
});

test('savePdf writes the same file as pdf-lib, also when it is longer than one piece', async () => {
  const doc = await PDFDocument.create({ updateMetadata: false });
  doc.addPage().drawText('Hello');
  const big = Uint8Array.from({ length: 9_000_000 }, (_, i) => (i * i) % 251);
  for (let i = 0; i < 2; i++) doc.context.register(PDFRawStream.of(doc.context.obj({ Kind: i }), big));
  doc.context.register(doc.context.obj({ ByteRange: [0, 1, 2, 3] }));
  const blob = await savePdf(doc);
  assert.equal(blob.type, 'application/pdf');
  assert.ok(Buffer.from(await blob.arrayBuffer()).equals(await doc.save()));
  assert.equal(isSigned(await loadPdfForEditing(asFile(await doc.save(), 'signed.pdf'))), true);
});

test('savePdf rests while it writes a big file, so that Cancel can answer', async () => {
  const doc = await PDFDocument.create();
  doc.addPage();
  // A stream more or less must not matter: pdf-lib's own count of its rests went wrong there.
  doc.context.register(doc.context.stream('one'));
  for (let i = 0; i < 40000; i++) doc.context.register(doc.context.obj({ Number: i, Text: `Item ${i * 7919}` }));
  let rests = 0;
  const timer = setInterval(() => rests++, 1);
  await savePdf(doc);
  clearInterval(timer);
  assert.ok(rests > 2, `rested ${rests} times`);
});

test('a damaged PDF whose pages cannot be found is refused, instead of giving an empty file', async () => {
  const doc = await PDFDocument.create();
  doc.catalog.Pages().set(PDFName.of('Kids'), doc.context.obj([]));
  const file = new File([(await doc.save({ addDefaultPage: false })) as Uint8Array<ArrayBuffer>], 'none.pdf');
  await assert.rejects(loadPdfForEditing(file), /could not be read/);
});
