import { AppError } from './errorText';
import { t } from './i18n';

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let bit = 0; bit < 8; bit++) n = n & 1 ? (n >>> 1) ^ 0xedb88320 : n >>> 1;
  return n;
});

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

/** Writes numbers one after the other, as [value, size in bytes]. */
function pack(fields: [value: number, size: 2 | 4][]): Uint8Array<ArrayBuffer> {
  const view = new DataView(new ArrayBuffer(fields.reduce((sum, [, size]) => sum + size, 0)));
  let at = 0;
  for (const [value, size] of fields) {
    if (size === 2) view.setUint16(at, value, true);
    else view.setUint32(at, value, true);
    at += size;
  }
  return new Uint8Array(view.buffer);
}

/**
 * Puts finished pictures or PDFs into a ZIP as they are; packing those tighter gains nothing. Only one of
 * them is in memory at a time, while JSZip holds all of them twice, which is too much for a phone.
 */
export async function zipFiles(files: { fileName: string; blob: Blob }[]): Promise<Blob> {
  const now = new Date();
  const time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const date = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  const content: BlobPart[] = [];
  const index: BlobPart[] = [];
  let offset = 0;
  let indexSize = 0;

  for (const { fileName, blob } of files) {
    const name = new TextEncoder().encode(fileName);
    const crc = crc32(new Uint8Array(await blob.arrayBuffer()));
    // Version 2.0, names in UTF-8, stored without packing.
    const shared: [number, 2 | 4][] = [
      [20, 2], [0x0800, 2], [0, 2], [time, 2], [date, 2], [crc, 4], [blob.size, 4], [blob.size, 4], [name.length, 2], [0, 2],
    ];
    content.push(pack([[0x04034b50, 4], ...shared]), name, blob);
    index.push(pack([[0x02014b50, 4], [20, 2], ...shared, [0, 2], [0, 2], [0, 2], [0, 4], [offset, 4]]), name);
    offset += 30 + name.length + blob.size;
    indexSize += 46 + name.length;
  }
  // A plain ZIP cannot count further than this.
  if (offset + indexSize > 0xffffffff || files.length > 0xffff) {
    throw new AppError(t('That is too much for one ZIP file. Choose fewer pages and make several.'));
  }
  const end = pack([[0x06054b50, 4], [0, 2], [0, 2], [files.length, 2], [files.length, 2], [indexSize, 4], [offset, 4], [0, 2]]);
  return new Blob([...content, ...index, end], { type: 'application/zip' });
}
