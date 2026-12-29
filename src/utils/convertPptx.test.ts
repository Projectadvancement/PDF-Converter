import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import { DOMParser as XmlDomParser } from '@xmldom/xmldom'; // installed with mammoth
import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import { getDocument, GlobalWorkerOptions, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { createServer } from 'vite';

// Runs the real converter in Node: Vite resolves its `?url` import, xmldom stands in for the browser's DOMParser.
class NodeDomParser {
  parseFromString(xml: string, type: string) {
    const doc = new XmlDomParser().parseFromString(xml, type);
    const elementProto = Object.getPrototypeOf(doc.documentElement);
    if (!('children' in elementProto)) {
      Object.defineProperty(elementProto, 'children', {
        get(this: Node) {
          return Array.from(this.childNodes).filter((n) => n.nodeType === 1);
        },
      });
    }
    return doc;
  }
}
// Fonts are fetched by server path, which Node's fetch cannot resolve.
const realFetch = globalThis.fetch;
const fetchFromDisk: typeof fetch = async (input, init) =>
  typeof input === 'string' && input.startsWith('/node_modules/')
    ? new Response(readFileSync(`.${input}`))
    : realFetch(input, init);
Object.assign(globalThis, { DOMParser: NodeDomParser, fetch: fetchFromDisk });

const vite = await createServer({
  configFile: false,
  logLevel: 'error',
  appType: 'custom',
  server: { middlewareMode: true, ws: false },
  optimizeDeps: { noDiscovery: true },
});
after(() => vite.close());
const { convertFiles } = (await vite.ssrLoadModule(
  '/src/utils/pdfEngine.ts'
)) as typeof import('./pdfEngine');
// The app points pdf.js at a web address for its worker; Node needs the file itself.
GlobalWorkerOptions.workerSrc = import.meta.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs');

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** [x, y, width, height] in points; the slide is 960 x 540. */
type Box = [number, number, number, number];
const xfrm = (tag: string, box?: Box) =>
  box
    ? `<${tag}><a:off x="${box[0] * 12700}" y="${box[1] * 12700}"/><a:ext cx="${box[2] * 12700}" cy="${box[3] * 12700}"/></${tag}>`
    : '';
const placeholder = (ph: string, lines: string[] = [], box?: Box) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr>${xfrm('a:xfrm', box)}</p:spPr><p:txBody><a:bodyPr/>${lines
    .map((line) => `<a:p><a:r><a:t>${line}</a:t></a:r></a:p>`)
    .join('')}</p:txBody></p:sp>`;
const tree = (root: string, shapes: string) =>
  `<p:${root} ${NS}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:${root}>`;
const rels = (entries: [string, string][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries
    .map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`)
    .join('')}</Relationships>`;

const MASTER =
  placeholder('type="title"', [], [48, 20, 864, 90]) +
  placeholder('type="body" idx="1"', [], [48, 126, 864, 356]);

/** Converts a one-slide deck and returns each drawn text line with its position from the slide's top left. */
async function convertSlide(
  layout: string,
  slide: string,
  extra: { slideRels?: [string, string][]; files?: Record<string, string | Uint8Array>; styles?: string } = {}
) {
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels([['slide', 'slides/slide1.xml']]));
  zip.file('ppt/slides/slide1.xml', tree('sld', slide));
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels([['slideLayout', '../slideLayouts/slideLayout1.xml'], ...(extra.slideRels ?? [])]));
  for (const [path, xml] of Object.entries(extra.files ?? {})) zip.file(path, xml);
  zip.file('ppt/slideLayouts/slideLayout1.xml', tree('sldLayout', layout));
  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    rels([['slideMaster', '../slideMasters/slideMaster1.xml']])
  );
  zip.file('ppt/slideMasters/slideMaster1.xml', tree('sldMaster', MASTER).replace('</p:sldMaster>', `${extra.styles ?? ''}</p:sldMaster>`));

  const file = new File([await zip.generateAsync({ type: 'arraybuffer' })], 'deck.pptx');
  return readFirstPage(file, 'pptx', 540);
}

async function readFirstPage(file: File, format: 'pptx' | 'xlsx', height: number) {
  const { blob, note } = await convertFiles([file], format, 'pdf');
  const task = getDocument({ data: await blob.arrayBuffer(), verbosity: 0 });
  const page = await (await task.promise).getPage(1);
  const { items } = await page.getTextContent();
  const ops = await page.getOperatorList();
  let fill = '';
  const textColors: string[] = [];
  const fills: string[] = [];
  const matrices: number[][] = [];
  ops.fnArray.forEach((fn, i) => {
    if (fn === OPS.setFillRGBColor) fill = String(ops.argsArray[i][0]);
    if (fn === OPS.setFillRGBColor) fills.push(fill);
    if (fn === OPS.showText) textColors.push(fill);
    if (fn === OPS.transform) matrices.push(Array.from(ops.argsArray[i] as number[], (n) => Math.round(n)));
  });
  await task.destroy();
  const lines = items
    .flatMap((item) => ('str' in item && item.str.trim() ? [item] : []))
    .map((item, i) => ({
      text: item.str,
      x: item.transform[4],
      y: height - item.transform[5],
      size: Math.round(Math.hypot(item.transform[2], item.transform[3]) * 10) / 10,
      width: item.width,
      color: textColors[i],
    }));
  return Object.assign(lines, { note, matrices, fills });
}

const find = (items: Awaited<ReturnType<typeof convertSlide>>, text: string) => {
  const item = items.find((i) => i.text.includes(text));
  assert.ok(item, `"${text}" is missing from the PDF`);
  return item;
};

test('PPTX to PDF keeps the body of a Title and Content slide, placed by the slide master', async () => {
  const items = await convertSlide(
    placeholder('type="title"') + placeholder('idx="1"'),
    placeholder('type="title"', ['Deck title']) + placeholder('idx="1"', ['First point', 'Second point'])
  );
  assert.ok(find(items, 'Deck title').y < 110);
  assert.ok(find(items, 'First point').y > 126);
  assert.ok(find(items, 'Second point').y > find(items, 'First point').y);
});

test('PPTX to PDF puts every Comparison placeholder where the layout puts it', async () => {
  const boxes: Record<string, Box> = {
    '1': [48, 120, 420, 50],
    '2': [48, 180, 420, 300],
    '3': [490, 120, 420, 50],
    '4': [490, 180, 420, 300],
  };
  const ph = (idx: string) => (idx === '1' || idx === '3' ? `type="body" idx="${idx}"` : `idx="${idx}"`);
  const items = await convertSlide(
    placeholder('type="title"') + Object.keys(boxes).map((i) => placeholder(ph(i), [], boxes[i])).join(''),
    placeholder('type="title"', ['Compare']) +
      Object.keys(boxes).map((i) => placeholder(ph(i), [`Block ${i}`])).join('')
  );
  find(items, 'Compare');
  for (const [i, [x, y, w, h]] of Object.entries(boxes)) {
    const item = find(items, `Block ${i}`);
    assert.ok(item.x >= x && item.x < x + w && item.y > y && item.y < y + h, `Block ${i} is misplaced`);
  }
});

test('PPTX to PDF keeps text that overflows its placeholder, on the slide', async () => {
  const lines = Array.from({ length: 60 }, (_, i) => `Line ${i + 1}.`);
  const items = await convertSlide(placeholder('idx="1"'), placeholder('idx="1"', lines));
  for (const line of lines) {
    const { y } = find(items, line);
    assert.ok(y > 0 && y < 540, `"${line}" is off the slide`);
  }
});

test('PPTX to PDF keeps long table cell text', async () => {
  const cell = (id: string) =>
    `<a:tc><a:txBody><a:p><a:r><a:t>${'words that need wrapping '.repeat(4)}${id}</a:t></a:r></a:p></a:txBody></a:tc>`;
  const items = await convertSlide(
    '',
    `<p:graphicFrame>${xfrm('p:xfrm', [60, 150, 300, 60])}<a:graphic><a:graphicData><a:tbl>${['1', '2', '3']
      .map((r) => `<a:tr>${cell(`endA${r}`)}${cell(`endB${r}`)}</a:tr>`)
      .join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  );
  for (const id of ['endA1', 'endB1', 'endA2', 'endB2', 'endA3', 'endB3']) find(items, id);
  assert.ok(find(items, 'endA1').y < find(items, 'endA2').y);
});

const textBox = (text: string, box: Box, fill = '', runProps = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="3" name="x"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm('a:xfrm', box)}${fill}</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr>${runProps}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
const frame = (box: Box, content: string) =>
  `<p:graphicFrame>${xfrm('p:xfrm', box)}<a:graphic><a:graphicData>${content}</a:graphicData></a:graphic></p:graphicFrame>`;

const DGM =
  'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"';
const smartArtData = (text: string, drawingRel = '') =>
  `<dgm:dataModel ${NS} ${DGM}><dgm:ptLst><dgm:pt type="doc"/><dgm:pt><dgm:t><a:p><a:r><a:t>${text}</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:extLst><a:ext><dsp:dataModelExt ${drawingRel}/></a:ext></dgm:extLst></dgm:dataModel>`;
const smartArtFrame = frame([100, 150, 700, 300], `<dgm:relIds ${DGM} r:dm="rId2"/>`);

test('PPTX to PDF keeps SmartArt text where its drawing puts it', async () => {
  const shape = (text: string, x: number) =>
    `<dsp:sp><dsp:nvSpPr><dsp:cNvPr id="0" name=""/></dsp:nvSpPr><dsp:spPr>${xfrm('a:xfrm', [x, 40, 200, 80])}</dsp:spPr><dsp:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></dsp:txBody>${xfrm('dsp:txXfrm', [x + 5, 45, 190, 70])}</dsp:sp>`;
  const items = await convertSlide('', smartArtFrame, {
    slideRels: [
      ['diagramData', '../diagrams/data1.xml'],
      ['diagramDrawing', '../diagrams/drawing1.xml'],
    ],
    files: {
      'ppt/diagrams/data1.xml': smartArtData('Unused', 'relId="rId3"'),
      'ppt/diagrams/drawing1.xml': `<dsp:drawing ${NS} ${DGM}><dsp:spTree>${shape('Bước một', 0)}${shape('Bước hai', 300)}</dsp:spTree></dsp:drawing>`,
    },
  });
  const [first, second] = [find(items, 'Bước một'), find(items, 'Bước hai')];
  assert.ok(first.x >= 105 && first.x < 300 && first.y > 190 && first.y < 270);
  assert.ok(second.x >= 405 && Math.abs(second.y - first.y) < 1);
});

test('PPTX to PDF lists SmartArt text when the file has no drawing of it', async () => {
  const items = await convertSlide('', smartArtFrame, {
    slideRels: [['diagramData', '../diagrams/data1.xml']],
    files: { 'ppt/diagrams/data1.xml': smartArtData('Only in the data') },
  });
  find(items, 'Only in the data');
});

test('PPTX to PDF prints chart titles, series, categories and formatted values', async () => {
  const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
  const pts = (values: (string | number)[]) =>
    values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
  const ser = (name: string, values: number[]) =>
    `<c:ser><c:tx><c:strRef><c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:strCache>${pts(['North', 'South'])}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:formatCode>0%</c:formatCode>${pts(values)}</c:numCache></c:numRef></c:val><c:dLbls><c:showVal val="1"/></c:dLbls></c:ser>`;
  const title = (text: string) =>
    `<c:title><c:tx><c:rich><a:p><a:r><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
  const items = await convertSlide('', frame([100, 150, 600, 300], `<c:chart ${C} r:id="rId2"/>`), {
    slideRels: [['chart', '../charts/chart1.xml']],
    files: {
      'ppt/charts/chart1.xml': `<c:chartSpace ${NS} ${C}><c:chart>${title('Growth')}<c:plotArea><c:barChart>${ser('Plan', [0.25, 0.5])}${ser('Actual', [0.3, 0.45])}<c:extLst><c:ext>${ser('Filtered out', [0.1, 0.1])}</c:ext></c:extLst></c:barChart><c:catAx>${title('Region')}</c:catAx></c:plotArea><c:legend/></c:chart></c:chartSpace>`,
    },
  });
  for (const text of ['Growth', 'Region', 'Plan', 'Actual']) find(items, text);
  assert.ok(!items.some((i) => i.text.includes('Filtered')));
  // Each value stands above its column: the higher column has the higher label.
  const [south, plan, actual] = [find(items, 'South'), find(items, '50%'), find(items, '45%')];
  assert.ok(plan.y < actual.y && actual.y < south.y && plan.x < actual.x);
  assert.ok(items.fills.includes('#4472c4') && items.fills.includes('#ed7d31'), 'the columns have the theme colours');
});

test('PPTX to PDF draws layout text but not its placeholder prompts', async () => {
  const layout = placeholder('type="title"', ['Click to add title']) + textBox('Company tagline', [40, 500, 300, 30]);
  const slide = textBox('Slide text', [40, 200, 300, 30]);
  const items = await convertSlide(layout, slide);
  find(items, 'Company tagline');
  assert.ok(!items.some((i) => i.text.includes('Click to add')));

  const number = '<a:fld type="slidenum"><a:t>‹#›</a:t></a:fld>';
  const numbered = textBox('', [900, 500, 50, 30]).replace('</a:p>', `${number}</a:p>`);
  assert.equal(find(await convertSlide(numbered, slide), '1').text, '1');
});

test('PPTX to PDF draws fills in theme colours, so text made for them stays readable', async () => {
  const solid = (color: string) => `<a:solidFill>${color}</a:solidFill>`;
  const white = solid('<a:srgbClr val="FFFFFF"/>');
  const box: Box = [40, 200, 300, 60];
  const themeFill = await convertSlide('', textBox('Label', box, solid('<a:schemeClr val="accent1"/>'), white));
  assert.equal(find(themeFill, 'Label').color, '#ffffff');
  assert.ok(themeFill.fills.includes('#4472c4'));
  const darkFill = await convertSlide('', textBox('Label', box, solid('<a:srgbClr val="1F2937"/>'), white));
  assert.equal(find(darkFill, 'Label').color, '#ffffff');
});

test('PPTX to PDF keeps every row of a long table on the slide', async () => {
  const rows = Array.from({ length: 45 }, (_, i) => `Row ${i + 1}.`);
  const items = await convertSlide(
    '',
    frame(
      [60, 110, 400, 380],
      `<a:tbl>${rows.map((r) => `<a:tr><a:tc><a:txBody><a:p><a:r><a:t>${r}</a:t></a:r></a:p></a:txBody></a:tc></a:tr>`).join('')}</a:tbl>`
    )
  );
  for (const row of rows) assert.ok(find(items, row).y < 540, `"${row}" is off the slide`);
});

test('PPTX to PDF keeps content that PowerPoint stores in alternate versions', async () => {
  const items = await convertSlide(
    '',
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p14">${textBox('Newer object', [40, 200, 300, 60])}</mc:Choice><mc:Fallback/></mc:AlternateContent>`
  );
  find(items, 'Newer object');
});

test('PPTX to PDF crops pictures, turns shapes, and says what it leaves out', async () => {
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
  const picture = (id: string) =>
    `<p:pic><p:nvPicPr/><p:blipFill><a:blip r:embed="${id}"/><a:srcRect l="25000" r="25000"/></p:blipFill><p:spPr>${xfrm('a:xfrm', [100, 40, 200, 100])}</p:spPr></p:pic>`;
  const lines = await convertSlide(
    '',
    picture('rId2') + picture('rId3') + textBox('Turned', [400, 200, 200, 50]).replace('<a:xfrm>', '<a:xfrm rot="16200000">') +
      textBox('Themed', [100, 300, 200, 50], '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>') + textBox('Tick ✓', [100, 400, 200, 50]),
    {
      slideRels: [['image', '../media/image1.png'], ['image', '../media/image2.emf']],
      files: { 'ppt/media/image1.png': new Uint8Array(png), 'ppt/media/image2.emf': 'x' },
    }
  );
  assert.ok(lines.matrices.some(([a, , , d]) => a === 400 && d === 100), 'the whole picture is twice as wide as its frame');
  assert.ok(lines.matrices.some(([a, b]) => a === 0 && b === 1), 'the text box is turned a quarter to the left');
  find(lines, 'Turned');
  assert.match(lines.note ?? '', /^Left out: 1 picture\..*show as "\?"/);
});

test('PPTX to PDF takes text sizes, alignment and bullets from the master, and keeps mixed formatting', async () => {
  const styles = '<p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400" b="1"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL="342900" indent="-342900"><a:buChar char="•"/><a:defRPr sz="3200"/></a:lvl1pPr><a:lvl2pPr marL="742950" indent="-285750"><a:buChar char="–"/><a:defRPr sz="2800"/></a:lvl2pPr></p:bodyStyle></p:txStyles>';
  const body = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Cấp một </a:t></a:r><a:r><a:rPr sz="1400"/><a:t>nhỏ</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:t>Cấp hai</a:t></a:r></a:p></p:txBody></p:sp>`;
  const items = await convertSlide(
    placeholder('type="title"') + placeholder('idx="1"'),
    placeholder('type="title"', ['Tiêu đề']) + body,
    { styles }
  );
  const title = find(items, 'Tiêu đề');
  assert.equal(title.size, 44);
  assert.ok(Math.abs(title.x + title.width / 2 - 480) < 1, 'the title is centred');
  assert.deepEqual(['Cấp một', 'nhỏ', 'Cấp hai'].map((text) => find(items, text).size), [32, 14, 28]);
  // Lines start with their bullet, at the indent of their level.
  assert.ok(Math.abs(find(items, '• Cấp một').x - 55.2) < 0.5 && Math.abs(find(items, '– Cấp hai').x - 91.2) < 0.5);
});

test('PPTX to PDF keeps the column widths, merged cells and colours of a table', async () => {
  const cell = (text: string, extra = '') => `<a:tc ${extra}><a:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></a:txBody></a:tc>`;
  const items = await convertSlide(
    '',
    frame(
      [60, 100, 400, 90],
      `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="${300 * 12700}"/><a:gridCol w="${50 * 12700}"/><a:gridCol w="${50 * 12700}"/></a:tblGrid><a:tr h="381000">${cell('Môn')}${cell('Điểm', 'gridSpan="2"')}${cell('', 'hMerge="1"')}</a:tr><a:tr h="381000">${cell('Toán')}${cell('8')}${cell('9')}</a:tr></a:tbl>`
    )
  );
  const [head, first, second] = [find(items, 'Điểm'), find(items, '8'), find(items, '9')];
  assert.ok(Math.abs(head.x - 367.2) < 0.5 && Math.abs(first.x - 367.2) < 0.5 && Math.abs(second.x - 417.2) < 0.5);
  assert.equal(head.color, '#ffffff');
  assert.ok(items.fills.includes('#4472c4') && items.fills.includes('#cfd5ea'), 'heading and stripe colours');
});

test('XLSX to PDF keeps fonts, sizes, colours, alignment and merged cells', async () => {
  const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const cell = (at: string, style: number, content: string | number) =>
    typeof content === 'number' ? `<c r="${at}" s="${style}"><v>${content}</v></c>` : `<c r="${at}" s="${style}" t="inlineStr"><is><t>${content}</t></is></c>`;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
  zip.file('_rels/.rels', rels([['officeDocument', 'xl/workbook.xml']]));
  zip.file('xl/workbook.xml', `<workbook ${main}><sheets><sheet name="Điểm" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', rels([['worksheet', 'worksheets/sheet1.xml'], ['styles', 'styles.xml']]));
  zip.file(
    'xl/styles.xml',
    `<styleSheet ${main}><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="20"/><color rgb="FFC00000"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="1" fillId="2" borderId="0"><alignment horizontal="center"/></xf></cellXfs></styleSheet>`
  );
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet ${main}><cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="10" customWidth="1"/></cols><sheetData><row r="1">${cell('A1', 1, 'Bảng điểm')}</row><row r="2">${cell('A2', 0, 'Toán học\u00a01')}${cell('B2', 0, 9)}</row></sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells></worksheet>`
  );
  const file = new File([await zip.generateAsync({ type: 'arraybuffer' })], 'diem.xlsx');
  const items = await readFirstPage(file, 'xlsx', 841.9);
  const [title, name, mark] = [find(items, 'Bảng điểm'), find(items, 'Toán học'), find(items, '9')];
  assert.deepEqual([title.size, title.color, name.size], [20, '#c00000', 11]);
  // Column A is 157.5 points wide and column B 52.5, after a margin of 50.4.
  assert.ok(Math.abs(title.x + title.width / 2 - (50.4 + 210 / 2)) < 1, 'the title is in the middle of both columns');
  assert.ok(Math.abs(mark.x + mark.width - (50.4 + 210 - 1.5)) < 1, 'numbers are at the right');
  assert.ok(items.fills.includes('#1f4e78'));
});
