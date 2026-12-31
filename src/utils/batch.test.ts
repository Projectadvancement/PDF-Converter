import assert from 'node:assert/strict';
import { test } from 'node:test';
import { runBatch } from './batch';
import { AppError } from './errorText';
import type { CompressionOutput, ConversionOutput } from './pdfEngine';

const file = (name: string) => new File(['x'], name);
const pdf = (fileName: string): ConversionOutput => ({ blob: new Blob(['x']), fileName, mimeType: 'application/pdf' });
const picture = (fileName: string): ConversionOutput => ({ blob: new Blob(['x']), fileName, mimeType: 'image/png' });
const quiet = () => {};

test('a file that fails is listed and does not stop the others, and equal names get a number', async () => {
  const seen: number[] = [];
  const out = await runBatch(
    [file('a.docx'), file('bad.docx'), file('a.md')],
    async ({ name }, onProgress) => {
      onProgress(100, 'x');
      if (name === 'bad.docx') throw new AppError('Damaged.');
      return pdf('a.pdf');
    },
    { zipName: 'all.zip' },
    (pct) => seen.push(pct)
  );
  assert.equal(out.fileName, 'all.zip');
  assert.deepEqual(out.zippedFiles?.map(({ fileName }) => fileName), ['a.pdf', 'a-2.pdf']);
  assert.deepEqual(out.batch?.map(({ output, error }) => output?.fileName ?? error), ['a.pdf', 'Damaged.', 'a-2.pdf']);
  assert.deepEqual(seen, [...seen].sort((a, b) => a - b));
});

test('when every file fails, the message names each one', async () => {
  const work = async ({ name }: File) => {
    throw new AppError(name === 'a.pdf' ? '"a.pdf" is locked.' : 'Damaged.');
  };
  await assert.rejects(runBatch([file('a.pdf'), file('b.pdf')], work, { zipName: 'all.zip' }, quiet), {
    message: '"a.pdf" is locked.\nb.pdf: Damaged.',
  });
});

test('pictures come out loose or in one ZIP, as chosen', async () => {
  const work = async (): Promise<ConversionOutput> => ({
    ...picture('p-1.png'),
    individualFiles: ['p-1.png', 'p-2.png'].map((fileName, i) => ({ ...picture(fileName), pageNumber: i + 1 })),
  });
  const files = [file('p.pdf'), file('p.pdf')];
  const loose = await runBatch(files, work, { zipName: 'all.zip', zipPictures: false }, quiet);
  const names = ['p-1.png', 'p-2.png', 'p-1-2.png', 'p-2-2.png'];
  assert.deepEqual(loose.individualFiles?.map(({ fileName }) => fileName), names);
  const zipped = await runBatch(files, work, { zipName: 'all.zip' }, quiet);
  assert.deepEqual([zipped.isZip, zipped.zippedFiles?.map(({ fileName }) => fileName)], [true, names]);
});

test('compressed files add up', async () => {
  const work = async ({ name }: File): Promise<CompressionOutput> => {
    const compressedSize = name === 'a.pdf' ? 100 : 300;
    return { ...pdf(name), originalSize: 1000, compressedSize, savedBytes: 1000 - compressedSize, savedPercent: 0, limitMb: 2 };
  };
  const out = await runBatch([file('a.pdf'), file('b.pdf')], work, { zipName: 'all.zip' }, quiet);
  assert.ok('originalSize' in out);
  assert.deepEqual([out.originalSize, out.compressedSize, out.savedPercent, out.limitMb], [2000, 400, 80, 2]);
});
