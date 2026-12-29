import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { zipFiles } from './zipFiles';

test('a ZIP written here opens elsewhere with every file and name as it was', async () => {
  const files = [
    { fileName: 'Hợp đồng-page-001.pdf', blob: new Blob(['first page']) },
    { fileName: 'b.png', blob: new Blob([Uint8Array.from({ length: 5000 }, (_, i) => i % 251)]) },
    { fileName: 'empty.txt', blob: new Blob([]) },
  ];
  const zip = await JSZip.loadAsync(await (await zipFiles(files)).arrayBuffer(), { checkCRC32: true });
  assert.deepEqual(Object.keys(zip.files), files.map((file) => file.fileName));
  for (const { fileName, blob } of files) {
    assert.deepEqual(await zip.file(fileName)!.async('uint8array'), new Uint8Array(await blob.arrayBuffer()));
  }
});
