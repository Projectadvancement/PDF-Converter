import test from 'node:test';
import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { PDFDocument } from 'pdf-lib';

// pdfEngine needs two things only Vite and the browser provide: "?url" imports and DOMMatrix.
registerHooks({
  resolve: (specifier, context, nextResolve) =>
    specifier.endsWith('?url')
      ? { url: 'data:text/javascript,export default ""', shortCircuit: true }
      : nextResolve(specifier, context),
});
(globalThis as { DOMMatrix?: unknown }).DOMMatrix ??= class {};
const { splitOrModifyPdf } = await import('./pdfEngine');

test('splitting into a ZIP hands the preview one PDF per chosen page, in order and rotated', async () => {
  const doc = await PDFDocument.create();
  for (const width of [100, 200, 300]) doc.addPage([width, 400]);
  const file = new File([new Uint8Array(await doc.save())], 'report.pdf', { type: 'application/pdf' });

  const out = await splitOrModifyPdf(file, { selectedPages: [1, 3], rotations: { 3: 90 }, mode: 'split-zip' });

  assert.deepEqual(out.zippedFiles?.map((part) => part.fileName), ['report-page-001.pdf', 'report-page-003.pdf']);
  const pages = await Promise.all(
    out.zippedFiles!.map(async (part) => (await PDFDocument.load(await part.blob.arrayBuffer())).getPages())
  );
  assert.deepEqual(pages.map((p) => [p.length, p[0].getWidth(), p[0].getRotation().angle]), [[1, 100, 0], [1, 300, 90]]);
});

test('splitting says so when files attached to the PDF are left out', async () => {
  const doc = await PDFDocument.create();
  doc.addPage();
  const split = async () => {
    const file = new File([new Uint8Array(await doc.save())], 'invoice.pdf', { type: 'application/pdf' });
    return (await splitOrModifyPdf(file, { selectedPages: [1], rotations: {}, mode: 'extract-single' })).note;
  };
  assert.equal(await split(), undefined);
  await doc.attach(new Uint8Array([1, 2, 3]), 'invoice.xml');
  assert.match((await split()) ?? '', /^Files attached to this PDF are not in the new file/);
});
