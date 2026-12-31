import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';
import { AppError, FileError } from './errorText';
import { adviceFor } from './fileTips';
import { findProblem, type Problem, type Trouble, troublesOf } from './fileTrouble';

const damaged = new FileError('It may be damaged.');
const problemOf = async (trouble: Trouble) => {
  const finding = await findProblem([trouble]);
  return finding && [finding.problem, finding.kind].join(' ');
};

/** The start of an old Office file, or of a locked new one: the header, then the list of its parts. */
const oldOffice = (part: string) => {
  const bytes = new Uint8Array(4096);
  bytes.set([0xd0, 0xcf, 0x11, 0xe0]);
  new DataView(bytes.buffer).setUint16(30, 9, true);
  new DataView(bytes.buffer).setUint32(48, 1, true);
  [...part].forEach((letter, i) => (bytes[1024 + i * 2] = letter.charCodeAt(0)));
  return bytes;
};
const office = (folder: string) => {
  const zip = new JSZip();
  zip.file(`${folder}/main.xml`, 'x'.repeat(9000));
  return zip.generateAsync({ type: 'uint8array' }) as Promise<Uint8Array<ArrayBuffer>>;
};

test('tells what is wrong with a file by looking inside it', async () => {
  const docx = await office('word');
  const cases: [string, string | Uint8Array<ArrayBuffer>, unknown, string | undefined][] = [
    ['empty.pdf', '', damaged, 'empty pdf'],
    ['web.docx', '\n<!DOCTYPE html><html>', damaged, 'web-page docx'],
    ['photo.jpg', '\0\0\0\x18ftypheic', damaged, 'heic jpg'],
    ['cut.docx', docx.slice(0, 200), damaged, 'damaged-office docx'],
    ['cut.pdf', '%PDF-1.7 and no more', damaged, 'damaged pdf'],
    ['letter.docx', '%PDF-1.7', damaged, 'wrong-ending pdf'],
    ['table.docx', await office('xl'), damaged, 'wrong-ending xlsx'],
    ['locked.docx', oldOffice('EncryptedPackage'), damaged, 'locked-office docx'],
    ['locked.pdf', '%PDF-1.7', new FileError('', 'locked'), 'locked-pdf pdf'],
    ['scan.pdf', '%PDF-1.7', new FileError('', 'scan'), 'scan pdf'],
    ['old.doc', oldOffice('WordDocument'), undefined, 'old-office doc'],
    ['big.pdf', '%PDF-1.7', new RangeError('Array buffer allocation failed'), 'memory pdf'],
    // Files that are fine, or only of a kind that this tool does not take.
    ['good.docx', docx, undefined, undefined],
    ['good.docm', docx, undefined, undefined],
    ['song.mp3', 'ID3', undefined, undefined],
  ];
  for (const [name, content, cause, expected] of cases) {
    assert.equal(await problemOf({ file: new File([content], name), cause }), expected, name);
  }
});

test('blames only the files that an error is about', () => {
  const files = [new File(['a'], 'a.pdf'), new File(['b'], 'b.pdf')];
  assert.deepEqual(troublesOf(files, new AppError('Type a text first.')), []);
  assert.deepEqual(troublesOf(files, new FileError('"b.pdf" may be damaged.')).map(({ file }) => file.name), ['b.pdf']);
  // Which file it was is not known, so none is called damaged.
  assert.ok(troublesOf(files, new Error('?')).every(({ cause }) => cause === undefined));
});

test('every problem has a tip on every device, and Windows steps show only in Windows', () => {
  const kinds: Record<Problem, string> = {
    'damaged-office': 'xlsx', damaged: 'pdf', 'locked-office': 'pptx', 'locked-pdf': 'pdf', empty: 'pdf', 'web-page': 'pdf',
    scan: 'pdf', 'old-office': 'doc', 'wrong-ending': 'pdf', heic: 'heic', unreachable: 'pdf', memory: 'pdf',
  };
  for (const [problem, kind] of Object.entries(kinds) as [Problem, string][]) {
    for (const device of ['Windows NT 10.0', 'Macintosh', 'X11; Linux', 'iPhone', 'Android 15; Mobile']) {
      const advice = adviceFor({ file: new File([], `a.${kind}`), problem, kind }, device);
      const all = JSON.stringify(advice);
      assert.ok(advice.tips.length > 0 && advice.tips.every(({ steps }) => steps.length > 0), problem);
      assert.doesNotMatch(all, /\{\w+\}/, problem);
      if (device !== 'Windows NT 10.0') assert.doesNotMatch(all, /Windows|Right-click|OneDrive/, `${problem} on ${device}`);
    }
  }
});
