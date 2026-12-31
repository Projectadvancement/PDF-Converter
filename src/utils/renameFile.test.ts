import assert from 'node:assert/strict';
import { test } from 'node:test';
import type { ConversionOutput } from './pdfEngine';
import { isRenamed, renameFile, renameResult } from './renameFile';

const file = (name: string) => new File(['x'], name);
const pdf = (fileName: string): ConversionOutput => ({ blob: new Blob([fileName]), fileName, mimeType: 'application/pdf' });

test('renameFile keeps the ending and leaves out what Windows refuses', () => {
  const name = (typed: string) => renameFile(file('scan.v2.PDF'), typed)?.name;
  assert.equal(name('Hợp đồng tháng 3'), 'Hợp đồng tháng 3.PDF');
  assert.equal(name('Contract.pdf'), 'Contract.PDF');
  assert.equal(name(' a/b: "c"?.. '), 'a b c.PDF');
  assert.equal(name('  '), undefined);
  assert.equal(name('.pdf'), undefined);
  assert.equal(name('scan.v2'), undefined);
  assert.ok(isRenamed(renameFile(file('a.pdf'), 'b')!));
});

test('renameResult names finished results after the new name', async () => {
  const one = await renameResult(pdf('a-compressed.pdf'), [file('a.pdf')], 0, 'New.pdf');
  assert.equal(one?.fileName, 'New.pdf');

  const files = [file('a.docx'), file('b.docx'), file('c.docx')];
  const outputs = [pdf('a.pdf'), pdf('b.pdf')];
  const batch = [...outputs.map((output, i) => ({ sourceName: files[i].name, output })), { sourceName: 'c.docx', error: 'bad' }];
  const zip = { blob: new Blob(), fileName: 'converted-files.zip', mimeType: 'application/zip', isZip: true, zippedFiles: outputs, batch };
  const many = await renameResult(zip, files, 0, 'B.docx');
  assert.deepEqual(many?.zippedFiles?.map(({ fileName }) => fileName), ['B-2.pdf', 'b.pdf']);
  assert.match(await many!.blob.text(), /B-2\.pdf/);
  assert.equal((await renameResult(zip, files, 2, 'z.docx'))?.batch?.[2].sourceName, 'z.docx');

  const parts = [pdf('a-part-001.pdf'), pdf('a-part-002.pdf')];
  const split = { ...zip, fileName: 'a-split-pages.zip', zippedFiles: parts, batch: parts.map((output) => ({ sourceName: 'a.pdf', output })) };
  const named = await renameResult(split, [file('a.pdf')], 0, 'New.pdf');
  assert.equal(named?.fileName, 'New.zip');
  assert.deepEqual(named?.zippedFiles?.map(({ fileName }) => fileName), ['New-part-001.pdf', 'New-part-002.pdf']);
  assert.equal(named?.batch?.[1].output?.fileName, 'New-part-002.pdf');
  assert.equal((await renameResult(pdf('a-extracted.pdf'), [file('a.pdf')], 0, 'New.pdf'))?.fileName, 'New.pdf');

  const photos = [file('p.jpg'), file('q.jpg')];
  assert.equal((await renameResult(pdf('p-images.pdf'), photos, 0, 'Trip.jpg'))?.fileName, 'Trip.pdf');
  assert.equal((await renameResult(pdf('p-images.pdf'), photos, 1, 'Trip.jpg'))?.fileName, 'p-images.pdf');
});
