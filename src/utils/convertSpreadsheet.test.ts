import test from 'node:test';
import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import {
  readCsvForDisplay,
  splitColumns,
  getShortDateFormat,
  isDamagedZip,
  readWorkbookForDisplay,
  removeHiddenRowsAndColumns,
  sheetToDisplayedRows,
} from './spreadsheetCells';

// pdfEngine needs two things only Vite and the browser provide: "?url" imports and DOMMatrix.
registerHooks({
  resolve: (specifier, context, nextResolve) =>
    specifier.endsWith('?url')
      ? { url: 'data:text/javascript,export default ""', shortCircuit: true }
      : nextResolve(specifier, context),
});
(globalThis as { DOMMatrix?: unknown }).DOMMatrix ??= class {};
const { convertFiles } = await import('./pdfEngine');
const { getDocument, GlobalWorkerOptions } = await import('pdfjs-dist/legacy/build/pdf.mjs');
// The app points pdf.js at a web address for its worker; Node needs the file itself.
GlobalWorkerOptions.workerSrc = import.meta.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs');

const SERIAL = 46086; // 5 March 2026

const CELLS: [value: number, format: string, shown: string][] = [
  [SERIAL, 'yyyy-mm-dd', '2026-03-05'],
  [SERIAL, 'dd/mm/yyyy', '05/03/2026'],
  [SERIAL, 'd-mmm-yy', '5-Mar-26'],
  [0.25, '0%', '25%'],
  [0.2567, '0.00%', '25.67%'],
  [1234.5, '"$"#,##0.00', '$1,234.50'],
  [-1234.5, '"$"#,##0.00_);("$"#,##0.00)', '($1,234.50)'],
  [987.6, '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)', '$987.60'],
  [1234.5, '[$£-809]#,##0.00', '£1,234.50'],
  [0.1 + 0.2, 'General', '0.3'],
  [412, '00000', '00412'],
];

function makeWorkbook(cells: XLSX.CellObject[], bookType: 'xlsx' | 'xls', date1904 = false) {
  const sheet: XLSX.WorkSheet = { '!ref': `A1:A${cells.length}` };
  cells.forEach((cell, i) => (sheet[`A${i + 1}`] = cell));
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, 'Data');
  workbook.Workbook = { WBProps: { date1904 } };
  return XLSX.write(workbook, { type: 'array', bookType }) as ArrayBuffer;
}

async function convertToPdfCells(
  data: BlobPart,
  name: string,
  format: 'xlsx' | 'xls' | 'csv'
): Promise<string[]> {
  const { blob } = await convertFiles([new File([data], name)], format, 'pdf');
  const task = getDocument({ data: new Uint8Array(await blob.arrayBuffer()), verbosity: 0 });
  const page = await (await task.promise).getPage(1);
  const { items } = await page.getTextContent();
  await task.destroy();
  return items.map((item) => ('str' in item ? item.str.trim() : ''));
}

for (const format of ['xlsx', 'xls'] as const) {
  test(`${format} to PDF prints dates, percentages and currency as Excel shows them`, async () => {
    const cells = CELLS.map(([v, z]): XLSX.CellObject => ({ t: 'n', v, z }));
    const printed = await convertToPdfCells(makeWorkbook(cells, format), `book.${format}`, format);
    for (const [, numberFormat, shown] of CELLS) {
      assert.ok(printed.includes(shown), `${numberFormat} should print ${shown}`);
    }
    assert.ok(!printed.includes(String(SERIAL)));
  });
}

test('csv to PDF prints values exactly as written', async () => {
  const printed = await convertToPdfCells(
    'Date,Share,Price,Code\n2026-03-05,25%,"$1,234.50",00412\n',
    'book.csv',
    'csv'
  );
  for (const shown of ['2026-03-05', '25%', '$1,234.50', '00412']) {
    assert.ok(printed.includes(shown), `should print ${shown}`);
  }
});

test('default Excel dates follow the region, and error cells keep their text', () => {
  const show = (locale: string, date1904 = false) => {
    const cells: XLSX.CellObject[] = [
      { t: 'n', v: SERIAL, z: 'm/d/yy' },
      { t: 'n', v: SERIAL + 0.5625, z: 'm/d/yy h:mm' },
      { t: 'e', v: 7 },
    ];
    const workbook = readWorkbookForDisplay(makeWorkbook(cells, 'xlsx', date1904), locale);
    return sheetToDisplayedRows(workbook.Sheets.Data).flat();
  };
  assert.deepEqual(show('en-US'), ['3/5/2026', '3/5/2026 13:30', '#DIV/0!']);
  assert.deepEqual(show('en-GB'), ['05/03/2026', '05/03/2026 13:30', '#DIV/0!']);
  assert.deepEqual(show('vi-VN'), ['5/3/2026', '5/3/2026 13:30', '#DIV/0!']);
  assert.deepEqual(show('en-US', true), ['3/6/2030', '3/6/2030 13:30', '#DIV/0!']);
  for (const locale of ['de-DE', 'ja-JP', 'ko-KR', 'ar-EG', 'bg-BG', 'th-TH']) {
    assert.match(getShortDateFormat(locale), /^[dmy./ -]+$/);
  }
});

test('hidden sheets, rows and columns are left out of the PDF, and it says so', async () => {
  for (const bookType of ['xlsx', 'xls'] as const) {
    const open = XLSX.utils.aoa_to_sheet([
      ['Name', 'Pay'],
      ['An', 'secretColumn'],
      // The library used here to make the test file cannot store hidden rows as .xls.
      [bookType === 'xlsx' ? 'secretRow' : 'Chi', 'x'],
      ['Binh', 'y'],
    ]);
    open['!rows'] = [{}, {}, { hidden: true }];
    open['!cols'] = [{}, { hidden: true }];
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, open, 'Open');
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([['secretSheet']]), 'Salaries');
    workbook.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 1 }] };
    const data = XLSX.write(workbook, { type: 'array', bookType, cellStyles: true });
    const { blob, note, pageCount } = await convertFiles([new File([data], `b.${bookType}`)], bookType, 'pdf');
    const pdf = await getDocument({ data: new Uint8Array(await blob.arrayBuffer()), verbosity: 0 }).promise;
    const { items } = await (await pdf.getPage(1)).getTextContent();
    const text = items.map((item) => ('str' in item ? item.str : '')).join(' ');
    await pdf.loadingTask.destroy();
    assert.equal(pageCount, 1);
    assert.match(text, /An[\s\S]*Binh/);
    assert.doesNotMatch(text, /secret|Pay|Salaries/);
    assert.match(note ?? '', /Hidden/);
  }
});

test('hiding a column keeps a title merged across it and leaves no empty gap', () => {
  const sheet = XLSX.utils.aoa_to_sheet([['Title'], ['a', 'b', 'c'], ['d', 'e', 'f']]);
  sheet['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 2 } }];
  sheet['!cols'] = [{ hidden: true }, {}, {}];
  removeHiddenRowsAndColumns({ SheetNames: ['S'], Sheets: { S: sheet } });
  assert.deepEqual(sheetToDisplayedRows(sheet), [['Title', ''], ['b', 'c'], ['e', 'f']]);
});

test('a stray cell far from the data does not make the sheet endless', () => {
  const sheet = XLSX.utils.aoa_to_sheet([['Name'], ['Ann']]);
  sheet.XFD1048576 = { t: 's', v: ' ' };
  sheet['!ref'] = 'A1:XFD1048576';
  assert.deepEqual(sheetToDisplayedRows(sheet), [['Name'], ['Ann']]);
  sheet.XFD1048576 = { t: 's', v: 'typed by accident' };
  assert.throws(() => sheetToDisplayedRows(sheet), /XFD1048576/);
});

test('formulas saved without a result, and charts, are reported instead of silently missing', async () => {
  const zip = await JSZip.loadAsync(makeWorkbook([{ t: 'n', v: 2 }, { t: 'n', v: 4, f: 'A1*2' }], 'xlsx'));
  const path = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(path)!.async('string');
  zip.file(path, xml.replace('<f>A1*2</f><v>4</v>', '<f>A1*2</f><v></v>')).file('xl/charts/chart1.xml', '<c/>');
  const file = new File([await zip.generateAsync({ type: 'arraybuffer' })], 'a.xlsx');
  const { note } = await convertFiles([file], 'xlsx', 'pdf');
  assert.match(note ?? '', /^1 formula cell is empty in the PDF.*Charts, pictures/);
  const whole = await convertFiles([new File([makeWorkbook([{ t: 'n', v: 4, f: 'A1*2' }], 'xlsx')], 'b.xlsx')], 'xlsx', 'pdf');
  assert.equal(whole.note, undefined);
});

test('csv is read as csv even when it starts like another kind of file', () => {
  for (const text of ['<a href="x">b</a>,2', 'TABLE,2', 'sep=;\nTABLE;2', 'TABLE\t2']) {
    const workbook = readCsvForDisplay(text);
    const [first] = sheetToDisplayedRows(workbook.Sheets[workbook.SheetNames[0]]);
    assert.deepEqual([first.length, first[1]], [2, '2'], text);
  }
});

test('columns that do not fit continue on further pages, with no word cut', async () => {
  assert.deepEqual(splitColumns([10, 40, 40, 40], 95), [[0, 1, 2], [0, 3]]);
  assert.deepEqual(splitColumns([50, 40, 40, 200], 95), [[0, 1], [2], [3]]);
  const names = Array.from({ length: 40 }, (_, i) => `Department${i}`);
  const file = new File([[names, names.map((n) => `Value${n}`)].map((row) => row.join()).join('\n')], 'wide.csv');
  const { blob, pageCount } = await convertFiles([file], 'csv', 'pdf');
  assert.ok(pageCount! > 1 && pageCount! < 8);
  const pdf = await getDocument({ data: new Uint8Array(await blob.arrayBuffer()), verbosity: 0 }).promise;
  const texts: string[] = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const { items } = await (await pdf.getPage(p)).getTextContent();
    texts.push(...items.map((item) => ('str' in item ? item.str : '')));
  }
  await pdf.loadingTask.destroy();
  for (const name of names) assert.ok(texts.includes(name) && texts.includes(`Value${name}`), name);
});

test('a spreadsheet that was only partly downloaded is spotted, because reading it would never end', async () => {
  const bytes = new Uint8Array(makeWorkbook([{ t: 's', v: 'x'.repeat(500) }], 'xlsx'));
  const openZip = (data: Uint8Array) => JSZip.loadAsync(data).catch(() => null);
  assert.equal(await isDamagedZip(bytes.slice().buffer, await openZip(bytes)), false);

  const cutShort = bytes.slice(0, bytes.length / 2);
  assert.equal(await isDamagedZip(cutShort.buffer, await openZip(cutShort)), true);

  const packed = new Uint8Array(await new JSZip().file('a.xml', 'some text '.repeat(200)).generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }));
  packed.fill(0xff, 36, 44);
  assert.equal(await isDamagedZip(packed.buffer, await openZip(packed)), true);
});

test('an old .xls file is no ZIP, and no damaged one either', async () => {
  assert.equal(await isDamagedZip(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]).buffer, null), false);
});
