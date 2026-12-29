import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createRequire, registerHooks } from 'node:module';
import { pathToFileURL } from 'node:url';
import {
  Document,
  ExternalHyperlink,
  Header,
  HeadingLevel,
  ImageRun,
  Math as WordMath,
  MathRun,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
} from 'docx';
import JSZip from 'jszip';
import { PDFDocument, PDFName, type PDFPage, rgb, StandardFonts } from 'pdf-lib';
import type { ConvertOptions } from './pdfEngine';
import type { SourceFormat, TargetFormat } from './formatters';

// Runs the real converter in Node: resolves Vite's "?url" imports and picks each library's matching build.
const require = createRequire(import.meta.url);
registerHooks({
  resolve(specifier, context, nextResolve) {
    if (specifier.endsWith('?url')) {
      const file = specifier.endsWith('.ttf?url')
        ? require.resolve(specifier.slice(0, -4))
        : require.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs');
      // Node's fetch cannot read file: URLs, so fonts are passed as data.
      const url = file.endsWith('.ttf')
        ? `data:font/ttf;base64,${readFileSync(file, 'base64')}`
        : pathToFileURL(file).href;
      const source = `export default ${JSON.stringify(url)}`;
      return { url: `data:text/javascript,${encodeURIComponent(source)}`, shortCircuit: true };
    }
    if (specifier === 'mammoth') return nextResolve('mammoth/mammoth.browser.js', context);
    return nextResolve(specifier, context);
  },
});
// Node has no DOMParser of its own.
Object.assign(globalThis, { DOMParser: (await import('@xmldom/xmldom')).DOMParser });
const { compressPdfFile, convertFiles } = await import('./pdfEngine');
const { getDocument, OPS } = await import('pdfjs-dist/legacy/build/pdf.mjs');
const { default: mammoth } = await import('mammoth');

async function convert(
  data: BlobPart,
  source: SourceFormat,
  target: TargetFormat,
  options: ConvertOptions = {}
) {
  const result = await convertFiles([new File([data], `sample.${source}`)], source, target, options);
  return { ...result, data: await result.blob.arrayBuffer() };
}

interface DrawnText {
  str: string;
  x: number;
  y: number;
  bold: boolean;
}

async function readPdf(data: ArrayBuffer) {
  const doc = await getDocument({ data: new Uint8Array(data.slice(0)), fontExtraProperties: true }).promise;
  const texts: DrawnText[] = [];
  const links: string[] = [];
  const imageWidths: number[] = [];
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n);
    const ops = await page.getOperatorList();
    let scaleX = 0;
    ops.fnArray.forEach((fn, i) => {
      const args = ops.argsArray[i] as number[];
      if (fn === OPS.transform && args[0] > 1) scaleX = args[0];
      if (fn === OPS.paintImageXObject) imageWidths.push(Math.round(scaleX));
    });
    for (const item of (await page.getTextContent()).items) {
      if (!('str' in item) || !item.str.trim()) continue;
      const font = page.commonObjs.get(item.fontName) as { name: string; bold?: boolean };
      const [x, y] = [item.transform[4], item.transform[5]].map(Math.round);
      texts.push({ str: item.str, x, y: y - n * 10000, bold: !!font.bold || /bold/i.test(font.name) });
    }
    for (const link of await page.getAnnotations()) if (link.url) links.push(link.url);
  }
  await doc.loadingTask.destroy();
  return { texts, links, imageWidths, text: texts.map((t) => t.str).join(' ') };
}

const find = (texts: DrawnText[], str: string) => {
  const hit = texts.find((t) => t.str === str);
  assert.ok(hit, `"${str}" not drawn as its own run in: ${texts.map((t) => t.str).join(' | ')}`);
  return hit;
};

const docxHtml = async (data: ArrayBuffer) =>
  (await mammoth.convertToHtml({ arrayBuffer: data })).value;
const docxLines = async (data: ArrayBuffer) =>
  (await docxHtml(data))
    .replace(/<\/(p|li|h\d)>/g, '\n')
    .replace(/<[^>]+>/g, '')
    .split('\n')
    .filter(Boolean);

const LONG = 'A long note that needs several lines to fit inside its column of the table. '.repeat(3).trim();
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
  'base64'
);

function makeDocx(extraRows = 0): Promise<ArrayBuffer> {
  const cell = (text: string, span = {}) =>
    new TableCell({ children: [new Paragraph(text)], ...span });
  const row = (...cells: TableCell[]) => new TableRow({ children: cells });
  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({ text: 'Report', heading: HeadingLevel.HEADING_1 }),
          new Paragraph({
            children: [
              new TextRun('Costs '),
              new TextRun({ text: 'fell sharply', bold: true }),
              new TextRun(' in May, see '),
              new ExternalHyperlink({
                link: 'https://example.com/a(b)',
                children: [new TextRun('the site')],
              }),
            ],
          }),
          new Paragraph({
            children: [
              new ImageRun({ type: 'png', data: PNG, transformation: { width: 200, height: 200 } }),
            ],
          }),
          new Table({
            rows: [
              row(cell('Region'), cell('Notes'), cell('Revenue')),
              row(cell('North', { rowSpan: 2 }), cell(LONG), cell('1,200')),
              row(cell('Short note'), cell('900')),
              row(cell('Total', { columnSpan: 2 }), cell('2,100')),
              ...Array.from({ length: extraRows }, (_, i) =>
                row(cell(`R${i}`), cell(`N${i}`), cell(`V${i}`))
              ),
            ],
          }),
          new Paragraph('After the table'),
        ],
      },
    ],
  });
  return Packer.toArrayBuffer(doc);
}

test('Word to PDF keeps table rows and columns, bold, links and images', async () => {
  const { data, note } = await convert(await makeDocx(), 'docx', 'pdf');
  const { texts, links, imageWidths } = await readPdf(data);

  const [region, notes, revenue] = ['Region', 'Notes', 'Revenue'].map((s) => find(texts, s));
  assert.equal(region.y, notes.y);
  assert.equal(region.y, revenue.y);
  assert.ok(region.x < notes.x && notes.x < revenue.x);
  assert.equal(find(texts, '1,200').x, revenue.x);
  assert.equal(find(texts, 'North').y, find(texts, '1,200').y);
  // The rows below a merged cell stay in their own columns.
  assert.equal(find(texts, 'Short note').x, notes.x);
  assert.equal(find(texts, '2,100').x, revenue.x);
  // Wrapped cell text stays inside its column and pushes the next row down.
  const wrapped = texts.filter((t) => t.x === notes.x && t.y <= find(texts, 'North').y);
  assert.ok(wrapped.length > 2);
  assert.ok(find(texts, 'Short note').y < find(texts, '1,200').y - 20);

  assert.equal(find(texts, 'fell sharply').bold, true);
  assert.equal(texts.find((t) => t.str.startsWith('Costs'))?.bold, false);
  assert.deepEqual(links, ['https://example.com/a(b)']);
  assert.deepEqual(imageWidths, [150]); // 200 px in Word is 150 pt
  assert.equal(note, undefined);
});

test('Word to PDF continues a long table over pages without losing or repeating rows', async () => {
  const { data, pageCount } = await convert(await makeDocx(80), 'docx', 'pdf');
  const { texts } = await readPdf(data);
  assert.ok(pageCount! >= 2);
  for (let i = 0; i < 80; i++) {
    assert.equal(texts.filter((t) => t.str === `V${i}`).length, 1, `row ${i}`);
    assert.equal(find(texts, `R${i}`).y, find(texts, `V${i}`).y);
  }
  assert.ok(texts.every((t) => ((t.y % 10000) + 10000) % 10000 > 40), 'text runs into the bottom margin');
});

test('a table row taller than a page is split, not cut off', async () => {
  const words = Array.from({ length: 1500 }, (_, i) => `w${i}`);
  const { data } = await convert(`| A | B |\n|---|---|\n| x | ${words.join(' ')} |\n`, 'md', 'pdf');
  const drawn = (await readPdf(data)).text.split(/\s+/).filter((w) => /^w\d+$/.test(w));
  assert.deepEqual(drawn, words);
});

test('Eco quality keeps the tables and images of a Word file too', async () => {
  const { data, note } = await convert(await makeDocx(), 'docx', 'pdf', { documentTier: 'eco' });
  const { texts, imageWidths } = await readPdf(data);
  assert.equal(find(texts, 'Region').y, find(texts, 'Revenue').y);
  assert.deepEqual(imageWidths, [150]);
  assert.equal(note, undefined);
});

test('Word to Markdown writes tables and bold as Markdown', async () => {
  const { data } = await convert(await makeDocx(), 'docx', 'md');
  const md = new TextDecoder().decode(data);
  assert.match(md, /Costs \*\*fell sharply\*\* in May, see \[the site\]\(https:\/\/example\.com\/a\(b\)\)/);
  assert.match(md, /\| Region \| Notes \| Revenue \|\n\| --- \| --- \| --- \|\n\| North \|/);
  assert.match(md, /\|  \| Short note \| 900 \|\n\| Total \|  \| 2,100 \|/);
});

const MARKDOWN = `# Plan

Some **bold words** and plain a < b.

| Item | Price |
|------|-------|
| **Apples** | $4 |
| Pears \\| plums | $20 |

3. Third
4. Fourth
   - Nested

\`\`\`
if (a) {
  indented();
\`\`\`

![Remote](https://example.com/x.png)
`;

test('Markdown to PDF draws tables and bold instead of raw syntax', async () => {
  const { data, note } = await convert(MARKDOWN, 'md', 'pdf');
  const { texts, text } = await readPdf(data);
  assert.equal(find(texts, 'bold words').bold, true);
  assert.equal(find(texts, 'Apples').bold, true);
  assert.equal(find(texts, 'Apples').y, find(texts, '$4').y);
  assert.equal(find(texts, 'Pears | plums').x, find(texts, 'Item').x);
  assert.equal(find(texts, '$20').x, find(texts, 'Price').x);
  assert.equal(find(texts, '3.').y, find(texts, 'Third').y);
  assert.ok(find(texts, 'Nested').x > find(texts, 'Fourth').x);
  assert.match(text, /and plain a < b\./);
  assert.doesNotMatch(text, /\*\*|---/);
  assert.match(note ?? '', /1 image left out/);
});

test('Markdown to Word builds real tables, bold text and code lines', async () => {
  const { data } = await convert(MARKDOWN, 'md', 'docx');
  const html = await docxHtml(data);
  assert.match(html, /Some <strong>bold words<\/strong> and plain a &lt; b\./);
  assert.match(html, /<table>.*<strong>Apples<\/strong>.*Pears \| plums.*<\/table>/s);
  assert.equal(html.match(/<tr>/g)?.length, 3);
  assert.match(html, /if \(a\) \{<br \/> {2}indented\(\);/);
  assert.match(html, /3\.\s+Third/);
  assert.doesNotMatch(html, /\*\*/);
});

/** Draws each [x, y, text] at 11 pt. */
async function makePdf(
  items: [number, number, string][],
  size = 11,
  draw?: (page: PDFPage) => void
): Promise<ArrayBuffer> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.addPage([595, 842]);
  for (const [x, y, text] of items) page.drawText(text, { x, y, size, font });
  draw?.(page);
  return (await doc.save()).slice().buffer;
}

test('PDF to Word keeps separate lines apart and joins wrapped ones', async () => {
  const pdf = await makePdf([
    [56, 780, 'Mary Example'],
    [56, 766, '123 Long Street Name'],
    [56, 752, 'Springfield'],
    [56, 710, 'This paragraph was wrapped by the program that made the file, so its lines should'],
    [56, 696, 'come back together as one paragraph in Word.'],
    [56, 660, '1. Uses <T> and * and _x_ literally'],
    [56, 646, '2.'],
    [90, 646, 'A numbered item whose label sits far from its text and which wraps onto a'],
    [90, 632, 'second line'],
  ]);
  for (const documentTier of ['standard', 'eco'] as const) {
    const { data } = await convert(pdf, 'pdf', 'docx', { documentTier });
    assert.deepEqual(await docxLines(data), [
      'Mary Example',
      '123 Long Street Name',
      'Springfield',
      'This paragraph was wrapped by the program that made the file, so its lines should come back together as one paragraph in Word.',
      '1.\tUses &lt;T&gt; and * and _x_ literally',
      '2.\tA numbered item whose label sits far from its text and which wraps onto a second line',
    ]);
  }
});

test('PDF to Word and TXT read two columns one after the other', async () => {
  const column = (name: string) =>
    Array.from({ length: 8 }, (_, i) => `${name}${i} words that fill the whole column`);
  const pdf = await makePdf([
    [56, 780, 'A title that runs across both of the columns on this page of the document'],
    ...column('left').map((t, i): [number, number, string] => [56, 740 - i * 14, t]),
    ...column('right').map((t, i): [number, number, string] => [310, 740 - i * 14, t]),
    [56, 590, 'A closing line that runs across both of the columns on this page as well'],
  ]);
  const expected = [
    'title',
    ...[0, 1, 2, 3, 4, 5, 6, 7].map((i) => `left${i}`),
    ...[0, 1, 2, 3, 4, 5, 6, 7].map((i) => `right${i}`),
    'closing',
  ];
  const order = (text: string) => text.match(/title|left\d|right\d|closing/g);
  const word = await convert(pdf, 'pdf', 'docx');
  assert.deepEqual(order((await docxLines(word.data)).join('\n')), expected);
  const txt = await convert(pdf, 'pdf', 'txt');
  assert.deepEqual(order(new TextDecoder().decode(txt.data)), expected);
});

test('PDF to Word keeps the font, size, bold, colour, alignment and paper size', async () => {
  const doc = await PDFDocument.create();
  const [plain, bold] = [await doc.embedFont(StandardFonts.TimesRoman), await doc.embedFont(StandardFonts.TimesRomanBold)];
  const page = doc.addPage([500, 700]);
  const title = 'Quarterly report';
  page.drawText(title, { x: 250 - bold.widthOfTextAtSize(title, 24) / 2, y: 620, size: 24, font: bold, color: rgb(1, 0, 0) });
  page.drawText('This paragraph starts at the left margin and runs across to the right.', { x: 60, y: 560, size: 12, font: plain });
  const { data } = await convert((await doc.save()).slice().buffer, 'pdf', 'docx');
  const xml = await (await JSZip.loadAsync(data)).file('word/document.xml')!.async('string');
  const heading = xml.match(/<w:p>(?:(?!<\/w:p>).)*Quarterly report.*?<\/w:p>/s)![0];
  for (const part of [/w:ascii="Times New Roman"/, /<w:sz w:val="48"\/>/, /<w:b\/>/, /<w:color w:val="FF0000"\/>/i, /<w:jc w:val="center"\/>/]) {
    assert.match(heading, part);
  }
  assert.match(xml, /<w:pgSz w:w="10000" w:h="14000"/);
});

test('Markdown keeps crossed-out words, tick boxes and table alignment in Word', async () => {
  const md = '~~old~~ new\n\n- [x] done\n- [ ] open\n\n| a | b |\n|---|--:|\n| x | 5 |\n';
  const { data } = await convert(new TextEncoder().encode(md).buffer as ArrayBuffer, 'md', 'docx');
  const xml = await (await JSZip.loadAsync(data)).file('word/document.xml')!.async('string');
  assert.match(xml, /<w:strike\/>(?:(?!<\/w:r>).)*old/s);
  assert.match(xml, /\[x\] (?:(?!<\/w:p>).)*done/s);
  assert.match(xml, /\[ \] (?:(?!<\/w:p>).)*open/s);
  assert.match(xml, /<w:jc w:val="(right|end)"\/>(?:(?!<\/w:p>).)*5/s);
});

/** The rows of each table in a Word file; merged cells show their span, as in "North:1x2". */
async function docxTables(data: ArrayBuffer): Promise<string[][][]> {
  const html = await docxHtml(data);
  return [...html.matchAll(/<table>.*?<\/table>/gs)].map(([table]) =>
    [...table.matchAll(/<tr>(.*?)<\/tr>/gs)].map(([, row]) =>
      [...row.matchAll(/<t[dh]([^>]*)>(.*?)<\/t[dh]>/gs)].map(([, attributes, cell]) => {
        const span = (name: string) => new RegExp(`${name}="(\\d+)"`).exec(attributes)?.[1] ?? '1';
        const spans = `${span('colspan')}x${span('rowspan')}`;
        const text = cell.replace(/<br \/>/g, '\n').replace(/<[^>]+>/g, '');
        return spans === '1x1' ? text : `${text}:${spans}`;
      })
    )
  );
}

test('PDF to Word rebuilds a bordered table with merged cells and wrapped text', async () => {
  const pdf = await convert(await makeDocx(80), 'docx', 'pdf');
  const [table, ...others] = await docxTables((await convert(pdf.data, 'pdf', 'docx')).data);
  assert.equal(others.length, 0, 'a table that runs over pages stays one table');
  assert.deepEqual(table.slice(0, 5), [
    ['Region', 'Notes', 'Revenue'],
    ['North:1x2', LONG, '1,200'],
    ['Short note', '900'],
    ['Total:2x1', '2,100'],
    ['R0', 'N0', 'V0'],
  ]);
  assert.equal(table.length, 84);
});

const toItems = (rows: string[], columns: number[], top: number, step: number) =>
  rows.flatMap((row, r) =>
    row.split('|').flatMap((text, c): [number, number, string][] =>
      text ? [[columns[c], top - r * step, text]] : []
    )
  );

test('PDF to Word rebuilds a table without borders and leaves the text around it alone', async () => {
  const rows = ['Tên|Chức vụ|Lương', 'Hồng|Kế toán|1,200', 'Đức|Kỹ sư|2,500', '|Tổng|3,700'];
  const ascii = (text: string) => text.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/gi, 'D');
  const pdf = await makePdf([
    [56, 780, 'The table below lists the staff of the company.'],
    ...toItems(rows.map(ascii), [56, 206, 356], 750, 18),
    [56, 660, 'The figures above are for this month only.'],
  ]);
  const { data } = await convert(pdf, 'pdf', 'docx');
  assert.deepEqual(await docxTables(data), [rows.map((row) => ascii(row).split('|'))]);
  const lines = await docxLines(data);
  assert.equal(lines[0], 'The table below lists the staff of the company.');
  assert.equal(lines[lines.length - 1], 'The figures above are for this month only.');
});

test('PDF to Word puts wrapped and vertically centred cell text in the right row', async () => {
  const pdf = await makePdf([
    ...toItems(['Name|Note|Pay', 'Ann|Short|100'], [56, 156, 456], 780, 20),
    [156, 740, 'A note that is centred beside its label and that'],
    [56, 733, 'Bob'],
    [456, 733, '200'],
    [156, 726, 'wraps onto a second line'],
    ...toItems(['Cy|Short|300'], [56, 156, 456], 706, 20),
  ]);
  assert.deepEqual(await docxTables((await convert(pdf, 'pdf', 'docx')).data), [
    [
      ['Name', 'Note', 'Pay'],
      ['Ann', 'Short', '100'],
      ['Bob', 'A note that is centred beside its label and that wraps onto a second line', '200'],
      ['Cy', 'Short', '300'],
    ],
  ]);
});

test('PDF to Word finds rows in a box that only has column lines', async () => {
  const rows = ['Item|Qty|Price', 'Pen|2|1.00', 'Ruler|1|2.50', 'Paper|9|3.75'];
  const pdf = await makePdf(toItems(rows, [60, 160, 260], 780, 16), 11, (page) => {
    page.drawRectangle({ x: 56, y: 726, width: 300, height: 70, borderWidth: 1 });
    for (const x of [156, 256]) page.drawLine({ start: { x, y: 726 }, end: { x, y: 796 } });
  });
  assert.deepEqual(await docxTables((await convert(pdf, 'pdf', 'docx')).data), [
    rows.map((row) => row.split('|')),
  ]);
});

test('PDF to Word does not take columns of text, dated headings or a chart for a table', async () => {
  const left = 'the results of the survey were read by all members who then agreed on the plan';
  const words = left.split(' ');
  const column = (x: number, top: number) =>
    Array.from({ length: 8 }, (_, i): [number, number, string] => [
      x,
      top - i * 14,
      words.slice(i, i + 7).join(' '),
    ]);
  const pdf = await makePdf(
    [
      ...column(56, 780),
      ...column(310, 780),
      [56, 640, 'Acme Ltd'],
      [450, 640, '2019 - 2024'],
      [56, 620, 'Built the tools that the whole company uses to plan its work each week of the year.'],
      [56, 590, 'Beta Inc'],
      [450, 590, '2016 - 2019'],
      ...['100', '50', '0'].map((t, i): [number, number, string] => [56, 496 - i * 50, t]),
    ],
    11,
    (page) => {
      for (const y of [400, 450, 500]) page.drawLine({ start: { x: 90, y }, end: { x: 400, y } });
      for (const x of [90, 200, 300, 400]) page.drawLine({ start: { x, y: 400 }, end: { x, y: 500 } });
    }
  );
  assert.deepEqual(await docxTables((await convert(pdf, 'pdf', 'docx')).data), []);
});

test('Vietnamese that appears only inside a table is kept in the PDF', async () => {
  const { data } = await convert('| City | Total |\n|---|---|\n| **Đà Nẵng** | 900 |\n', 'md', 'pdf');
  const { texts } = await readPdf(data);
  assert.equal(find(texts, 'Đà Nẵng').y, find(texts, '900').y);
});

test('plain text keeps its line breaks in PDF and Word', async () => {
  const lines = ['Shopping list', 'milk', 'eggs', 'Second paragraph'];
  const text = 'Shopping list\r\nmilk\r\neggs\r\n\r\nSecond paragraph\r\n';
  const { texts } = await readPdf((await convert(text, 'txt', 'pdf')).data);
  const heights = lines.map((line) => find(texts, line).y);
  assert.deepEqual([...heights].sort((a, b) => b - a), heights);
  assert.equal(new Set(heights).size, lines.length);
  const word = await docxHtml((await convert(text, 'txt', 'docx')).data);
  assert.equal(word, '<p>Shopping list<br />milk<br />eggs</p><p>Second paragraph</p>');
});

test('PDF to text and Word keeps form answers and says when a page had nothing to read', async () => {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.addPage([400, 400]);
  page.drawText('Full name:', { x: 20, y: 205, size: 12, font });
  page.drawText('Signed below', { x: 20, y: 100, size: 12, font });
  const field = doc.getForm().createTextField('name');
  field.setText('Tran An');
  field.addToPage(page, { x: 100, y: 200, width: 200, height: 20 });
  doc.addPage([400, 400]);
  const data = new Uint8Array(await doc.save());

  const txt = await convert(data, 'pdf', 'txt');
  assert.match(Buffer.from(txt.data).toString(), /Full name: +Tran An\n[\s\S]*Signed below/);
  assert.match(txt.note ?? '', /1 of 2 pages has no selectable text/);
  const word = await convert(data, 'pdf', 'docx');
  assert.match((await mammoth.extractRawText({ arrayBuffer: word.data })).value, /Tran An/);
  assert.match(word.note ?? '', /1 of 2 pages/);
  assert.match((await convert(data, 'pdf', 'xlsx')).note ?? '', /1 of 2 pages/);
});

test('Word conversion says when equations, headers or footers were left out', async () => {
  const make = async (withExtras: boolean) =>
    new Uint8Array(
      await Packer.toBuffer(
        new Document({
          sections: [
            {
              headers: withExtras ? { default: new Header({ children: [new Paragraph('Top line')] }) } : {},
              children: [
                new Paragraph({
                  children: [
                    new TextRun('Energy '),
                    ...(withExtras ? [new WordMath({ children: [new MathRun('E=mc')] })] : []),
                  ],
                }),
              ],
            },
          ],
        })
      )
    );
  for (const target of ['pdf', 'html', 'txt', 'md'] as const) {
    assert.equal(
      (await convert(await make(true), 'docx', target)).note,
      // Only a PDF has pages, so only there headers and footers are kept.
      target === 'pdf'
        ? 'Left out: 1 equation.'
        : 'Left out: 1 equation and the text in page headers and footers.'
    );
    assert.equal((await convert(await make(false), 'docx', target)).note, undefined);
  }
});

test('Compress leaves a drawing without any text as a drawing', async () => {
  const doc = await PDFDocument.create();
  const page = doc.addPage([400, 400]);
  for (let i = 0; i < 100; i++) page.drawLine({ start: { x: i * 4, y: 0 }, end: { x: 400, y: i * 4 } });
  const result = await compressPdfFile(new File([(await doc.save()).slice()], 'plan.pdf'), 'strong');
  const pdf = await getDocument({ data: await result.blob.arrayBuffer() }).promise;
  const { fnArray } = await (await pdf.getPage(1)).getOperatorList();
  assert.equal(fnArray.filter((fn) => fn === OPS.constructPath).length, 100);
  await pdf.loadingTask.destroy();
});

test('Compress drops double and unused data but keeps text, form answers, title and bookmarks', async () => {
  const doc = await PDFDocument.create();
  doc.setTitle('My report');
  const font = await doc.embedFont(StandardFonts.Helvetica);
  for (const text of ['First page', 'Second page']) {
    const page = doc.addPage([400, 400]);
    page.drawText(text, { x: 40, y: 300, size: 14, font });
    // The same big data on both pages, and once more where nothing uses it.
    const same = Array.from({ length: 3000 }, (_, i) => `${i % 400} ${(i * 7) % 400} m`).join('\n');
    page.node.set(PDFName.of('Extra'), doc.context.register(doc.context.stream(same)));
    doc.context.register(doc.context.stream(same));
  }
  doc.getForm().createTextField('name').addToPage(doc.getPage(0), { x: 40, y: 200 });
  doc.getForm().getTextField('name').setText('Mary Example');
  doc.catalog.set(PDFName.of('Outlines'), doc.context.register(doc.context.obj({ Type: 'Outlines', Count: 0 })));
  const file = new File([(await doc.save()).slice()], 'report.pdf');

  const result = await compressPdfFile(file, 'balanced');
  assert.ok(result.compressedSize < file.size * 0.4, `${file.size} -> ${result.compressedSize}`);
  const small = await PDFDocument.load(await result.blob.arrayBuffer(), { updateMetadata: false });
  assert.equal(small.getTitle(), 'My report');
  assert.equal(small.getForm().getTextField('name').getText(), 'Mary Example');
  assert.ok(small.catalog.has(PDFName.of('Outlines')));
  const { texts } = await readPdf(await result.blob.arrayBuffer());
  assert.deepEqual(texts.map(({ str }) => str).filter((str) => str.includes('page')), ['First page', 'Second page']);
});
