import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument, PDFName } from 'pdf-lib';
import { loadPdfForEditing } from './loadPdf';

test('loadPdfForEditing opens normal files and refuses locked and damaged ones in plain words', async () => {
  const doc = await PDFDocument.create();
  doc.addPage();
  const normal = await loadPdfForEditing(await doc.save(), 'ok.pdf');
  assert.equal(normal.getPageCount(), 1);

  doc.context.trailerInfo.Encrypt = doc.context.register(doc.context.obj({ Filter: 'Standard' }));
  const locked = await doc.save({ useObjectStreams: false });
  await assert.rejects(loadPdfForEditing(locked, 'locked.pdf'), /"locked\.pdf" is locked/);

  await assert.rejects(
    loadPdfForEditing(new TextEncoder().encode('not a pdf'), 'bad.pdf'),
    /"bad\.pdf" could not be read/
  );
});

test('loadPdfForEditing gives a page without a size the size viewers use', async () => {
  const doc = await PDFDocument.create();
  doc.addPage().node.delete(PDFName.MediaBox);
  const opened = await loadPdfForEditing(await doc.save(), 'no-size.pdf');
  assert.deepEqual(opened.getPage(0).getSize(), { width: 612, height: 792 });
});
