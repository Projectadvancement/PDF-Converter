import assert from 'node:assert/strict';
import { test } from 'node:test';
import type { ConversionOutput } from './pdfEngine';
import { isRenamed, renameFile, renameResult, resultToFile } from './renameFile';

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

test('renaming one of several files renames only its own pictures', async () => {
  const files = [file('a.pdf'), file('b.pdf'), file('bad.pdf')];
  const from = [['a-1.png', 0], ['a-2.png', 0], ['b-1.png', 1]] as const;
  const pictures = from.map(([fileName, fileIndex], i) => ({ ...pdf(fileName), pageNumber: i + 1, fileIndex }));
  const batch = [{ sourceName: 'bad.pdf', error: 'bad' }];
  const loose = { ...pdf('a-1.png'), individualFiles: pictures, batch };
  const names = (list?: { fileName: string }[]) => list?.map(({ fileName }) => fileName);
  assert.deepEqual(names((await renameResult(loose, files, 0, 'Trip.pdf'))?.individualFiles), ['Trip-1.png', 'Trip-2.png', 'b-1.png']);
  assert.equal((await renameResult(loose, files, 0, 'Trip.pdf'))?.fileName, 'Trip-1.png');
  assert.deepEqual(names((await renameResult(loose, files, 1, 'a.pdf'))?.individualFiles), ['a-1.png', 'a-2.png', 'a-1-2.png']);
  assert.equal((await renameResult(loose, files, 2, 'z.pdf'))?.batch?.[0].sourceName, 'z.pdf');

  const zip = { ...pdf('converted-files.zip'), isZip: true, zippedFiles: pictures, batch };
  const zipped = await renameResult(zip, files, 1, 'Sea.pdf');
  assert.deepEqual([zipped?.fileName, names(zipped?.zippedFiles)], ['converted-files.zip', ['a-1.png', 'a-2.png', 'Sea-1.png']]);
  assert.match(await zipped!.blob.text(), /Sea-1\.png/);
});

test('a typed name still counts as typed in the next tool, the names from the app do not', () => {
  renameFile(file('a.pdf'), 'Signed');
  assert.ok(isRenamed(resultToFile(pdf('Signed.pdf'))));
  assert.ok(!isRenamed(resultToFile(pdf('a-compressed.pdf'))));
  assert.ok(!isRenamed(file('Signed.pdf')));
});
