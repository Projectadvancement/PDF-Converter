import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createRequire, registerHooks } from 'node:module';
import { DOMParser } from '@xmldom/xmldom'; // installed with mammoth
import JSZip from 'jszip';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';

// Runs the real page layout in Node: fonts come from disk, xmldom stands in for the browser's DOMParser.
const require = createRequire(import.meta.url);
const fontFile = (name: string) => readFileSync(require.resolve(`@expo-google-fonts/${name}`));
registerHooks({
  resolve(specifier, context, next) {
    if (!specifier.endsWith('.ttf?url')) return next(specifier, context);
    const bytes = readFileSync(require.resolve(specifier.slice(0, -4)), 'base64');
    const source = `export default ${JSON.stringify(`data:font/ttf;base64,${bytes}`)}`;
    return { url: `data:text/javascript,${encodeURIComponent(source)}`, shortCircuit: true };
  },
});
Object.assign(globalThis, { DOMParser });
const { renderWordToPdf } = await import('./docxToPdf');

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string, props = '') => `<w:r><w:rPr>${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (inner: string, props = '') => `<w:p><w:pPr>${props}</w:pPr>${inner}</w:p>`;
const item = (list: number, level: number, text: string) =>
  para(run(text), `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${list}"/></w:numPr><w:ind w:left="${720 * (level + 1)}" w:hanging="360"/>`);
const align = (value: string) => `<w:jc w:val="${value}"/>`;
const page = (extra = '') =>
  `<w:sectPr>${extra}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/></w:sectPr>`;

/** Builds a file with the same parts and settings as a Google Docs download. */
async function makeDocx(body: string, files: Record<string, string | Uint8Array> = {}): Promise<JSZip> {
  const level = (index: number, format: string, text: string) =>
    `<w:lvl w:ilvl="${index}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`;
  const zip = new JSZip();
  const all: Record<string, string | Uint8Array> = {
    'word/document.xml': `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    'word/styles.xml': `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/></w:styles>`,
    'word/numbering.xml': `<w:numbering ${NS}><w:abstractNum w:abstractNumId="1">${level(0, 'decimal', '%1.')}${level(1, 'lowerLetter', '%2)')}</w:abstractNum><w:abstractNum w:abstractNumId="2">${level(0, 'bullet', '●')}${level(1, 'bullet', '-')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num></w:numbering>`,
    'word/settings.xml': `<w:settings ${NS}><w:compat><w:compatSetting w:name="compatibilityMode" w:val="15"/></w:compat></w:settings>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="h" Type="${OFFICE}/header" Target="header1.xml"/><Relationship Id="f" Type="${OFFICE}/footer" Target="footer1.xml"/></Relationships>`,
    ...files,
  };
  for (const [path, content] of Object.entries(all)) zip.file(path, content);
  return zip;
}

interface Text {
  str: string;
  page: number;
  x: number;
  y: number;
  end: number;
  font: string;
}

async function convert(zip: JSZip) {
  const { blob, note, pageCount } = await renderWordToPdf(zip, 'test', async () => null);
  const pdf = await getDocument({ data: new Uint8Array(await blob.arrayBuffer()), fontExtraProperties: true }).promise;
  const texts: Text[] = [];
  for (let n = 1; n <= pdf.numPages; n++) {
    const sheet = await pdf.getPage(n);
    await sheet.getOperatorList();
    for (const entry of (await sheet.getTextContent()).items) {
      if (!('str' in entry) || !entry.str.trim()) continue;
      const [x, y] = [entry.transform[4], entry.transform[5]];
      const { name } = sheet.commonObjs.get(entry.fontName) as { name: string };
      texts.push({ str: entry.str, page: n, x, y, end: x + entry.width, font: name });
    }
  }
  await pdf.loadingTask.destroy();
  /** The lines of a page, top to bottom, as a reader sees them. */
  const lines = (n: number) => {
    const rows = new Map<number, Text[]>();
    for (const t of texts.filter((t) => t.page === n)) rows.set(Math.round(t.y), [...(rows.get(Math.round(t.y)) ?? []), t]);
    return [...rows.entries()].sort(([a], [b]) => b - a).map(([, row]) => {
      row.sort((a, b) => a.x - b.x);
      return { text: row.map((t) => t.str.trim()).join(' '), x: row[0].x, end: Math.max(...row.map((t) => t.end)) };
    });
  };
  const find = (str: string) => {
    const hit = texts.find((t) => t.str.trim() === str);
    assert.ok(hit, `"${str}" not found in: ${texts.map((t) => t.str).join(' | ')}`);
    return hit;
  };
  return { texts, lines, find, note, pageCount };
}

const near = (actual: number, expected: number, message?: string) =>
  assert.ok(Math.abs(actual - expected) < 0.6, `${message ?? ''} expected ${expected}, got ${actual}`);
const WORDS = 'Báo cáo này trình bày kết quả làm việc của nhóm trong học kỳ vừa qua. '.repeat(4).trim();

test('sections and page breaks start new pages, and lists keep numbers, letters and levels', async () => {
  const { lines, pageCount, find } = await convert(
    await makeDocx(
      [
        item(1, 0, 'First'), item(1, 1, 'Nested one'), item(1, 1, 'Nested two'),
        item(2, 0, 'Bullet'), item(2, 1, 'Dash'), item(1, 0, 'Second'), item(1, 1, 'Starts again'),
        `<w:p><w:pPr>${page()}</w:pPr></w:p>`,
        para(run('Next section')), para('<w:r><w:br w:type="page"/></w:r>'),
        para(run('After the break')), para(run('Own page'), '<w:pageBreakBefore/>'), page('<w:type w:val="nextPage"/>'),
      ].join('')
    )
  );
  assert.equal(pageCount, 4);
  assert.deepEqual(lines(1).map((line) => line.text), [
    '1. First', 'a) Nested one', 'b) Nested two', '● Bullet', '- Dash', '2. Second', 'a) Starts again',
  ]);
  near(find('1.').x, 72 + 18);
  near(find('First').x, 72 + 36);
  near(find('Nested one').x, 72 + 72);
  assert.deepEqual([2, 3, 4].map((n) => lines(n).map((line) => line.text)), [['Next section'], ['After the break'], ['Own page']]);
});

test('text keeps its alignment, and justified lines end exactly at the margin', async () => {
  const { lines } = await convert(
    await makeDocx(
      para(run('Middle'), align('center')) + para(run('Right'), align('right')) + para(run(`${WORDS} Đây là dòng cuối cùng của đoạn văn.`), align('both')) + page()
    )
  );
  const [middle, right, ...justified] = lines(1);
  near((middle.x + middle.end) / 2, 306);
  near(right.end, 540);
  assert.ok(justified.length > 2);
  justified.slice(0, -1).forEach((line) => near(line.end, 540, line.text));
  assert.ok(justified[justified.length - 1].end < 530, 'the last line is not stretched');
  assert.equal(justified.map((line) => line.text).join(' '), `${WORDS} Đây là dòng cuối cùng của đoạn văn.`);
});

test('fonts come from the file, or from one with the same letter widths', async () => {
  const font = (name: string) => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}"/>`;
  const { find, note } = await convert(
    await makeDocx(
      [['Arial', 'one'], ['Times New Roman', 'two'], ['Calibri', 'three'], ['My Font', 'four'], ['Unknown Serif', 'five']]
        .map(([name, text]) => para(run(text, font(name))))
        .join('') + para(run('six', `${font('Times New Roman')}<w:b/><w:i/>`)) + page(),
      {
        // Google Docs stores fonts as they are, with a key of zeros.
        'word/fontTable.xml': `<w:fonts ${NS}><w:font w:name="My Font"><w:embedRegular r:id="a" w:fontKey="{00000000-0000-0000-0000-000000000000}"/></w:font></w:fonts>`,
        'word/_rels/fontTable.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="a" Type="${OFFICE}/font" Target="fonts/a.ttf"/></Relationships>`,
        'word/fonts/a.ttf': fontFile('cousine/400Regular/Cousine_400Regular.ttf'),
      }
    )
  );
  const names = ['one', 'two', 'three', 'four', 'five', 'six'].map((text) => find(text).font.replace(/-\d+$/, ''));
  assert.deepEqual(names, ['Arimo-Regular', 'Tinos-Regular', 'Carlito-Regular', 'Cousine-Regular', 'Tinos-Regular', 'Tinos-BoldItalic']);
  assert.match(note ?? '', /does not contain the font Unknown Serif,/);
});

test('headers, footers and page numbers are on every page, and no text is lost or runs off a page', async () => {
  const field = (name: string) =>
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>${name}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const rows = Array.from({ length: 60 }, (_, i) => `row${i}`);
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${para(run(text))}</w:tc>`;
  const { texts, lines, pageCount } = await convert(
    await makeDocx(
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('Name')}${cell('Text')}</w:tr>${rows
        .map((name) => `<w:tr>${cell(name)}${cell(WORDS)}</w:tr>`)
        .join('')}</w:tbl>${page('<w:headerReference r:id="h" w:type="default"/><w:footerReference r:id="f" w:type="default"/>')}`,
      {
        'word/header1.xml': `<w:hdr ${NS}>${para(run('Top line'))}</w:hdr>`,
        'word/footer1.xml': `<w:ftr ${NS}>${para(field('PAGE') + run(' of ') + field('NUMPAGES'))}</w:ftr>`,
      }
    )
  );
  assert.ok(pageCount > 5);
  for (let n = 1; n <= pageCount; n++) {
    const all = lines(n).map((line) => line.text);
    assert.equal(all[0], 'Top line');
    assert.equal(all[1], 'Name Text', 'the heading row is repeated');
    assert.equal(all[all.length - 1], `${n} of ${pageCount}`);
  }
  const drawn = texts.map((t) => t.str.trim());
  assert.deepEqual(drawn.filter((s) => /^row\d/.test(s)), rows);
  const body = texts.filter((t) => t.x > 300 && t.str !== 'Text').map((t) => t.str.trim()).join(' ');
  assert.equal(body.split(/\s+/).join(' '), rows.map(() => WORDS).join(' '));
  assert.ok(texts.every((t) => t.y > 30 && t.y < 770 && t.x >= 71 && t.end < 545));
});
