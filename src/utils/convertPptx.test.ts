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
  extra: { slideRels?: [string, string][]; files?: Record<string, string | Uint8Array> } = {}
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
  zip.file('ppt/slideMasters/slideMaster1.xml', tree('sldMaster', MASTER));

  const file = new File([await zip.generateAsync({ type: 'arraybuffer' })], 'deck.pptx');
  const { blob, note } = await convertFiles([file], 'pptx', 'pdf');
  const task = getDocument({ data: await blob.arrayBuffer(), verbosity: 0 });
  const page = await (await task.promise).getPage(1);
  const { items } = await page.getTextContent();
  const ops = await page.getOperatorList();
  let fill = '';
  const textColors: string[] = [];
  const matrices: number[][] = [];
  ops.fnArray.forEach((fn, i) => {
    if (fn === OPS.setFillRGBColor) fill = String(ops.argsArray[i][0]);
    if (fn === OPS.showText) textColors.push(fill);
    if (fn === OPS.transform) matrices.push(Array.from(ops.argsArray[i] as number[], (n) => Math.round(n)));
  });
  await task.destroy();
  const lines = items
    .flatMap((item) => ('str' in item && item.str.trim() ? [item] : []))
    .map((item, i) => ({
      text: item.str,
      x: item.transform[4],
      y: 540 - item.transform[5],
      color: textColors[i],
    }));
  return Object.assign(lines, { note, matrices });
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
    `<c:ser><c:tx><c:strRef><c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:strCache>${pts(['North', 'South'])}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:formatCode>0%</c:formatCode>${pts(values)}</c:numCache></c:numRef></c:val></c:ser>`;
  const title = (text: string) =>
    `<c:title><c:tx><c:rich><a:p><a:r><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
  const items = await convertSlide('', frame([100, 150, 600, 300], `<c:chart ${C} r:id="rId2"/>`), {
    slideRels: [['chart', '../charts/chart1.xml']],
    files: {
      'ppt/charts/chart1.xml': `<c:chartSpace ${NS} ${C}><c:chart>${title('Growth')}<c:plotArea><c:barChart>${ser('Plan', [0.25, 0.5])}${ser('Actual', [0.3, 0.45])}<c:extLst><c:ext>${ser('Filtered out', [0.1, 0.1])}</c:ext></c:extLst></c:barChart><c:catAx>${title('Region')}</c:catAx></c:plotArea></c:chart></c:chartSpace>`,
    },
  });
  for (const text of ['Growth', 'Region', 'Plan', 'Actual']) find(items, text);
  assert.ok(!items.some((i) => i.text.includes('Filtered')));
  const south = find(items, 'South');
  assert.deepEqual(
    items.filter((i) => Math.abs(i.y - south.y) < 1).map((i) => i.text),
    ['South', '50%', '45%']
  );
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

test('PPTX to PDF never draws text in a colour too close to what is behind it', async () => {
  const solid = (color: string) => `<a:solidFill>${color}</a:solidFill>`;
  const white = solid('<a:srgbClr val="FFFFFF"/>');
  const box: Box = [40, 200, 300, 60];
  const themeFill = await convertSlide('', textBox('Label', box, solid('<a:schemeClr val="accent1"/>'), white));
  assert.notEqual(find(themeFill, 'Label').color, '#ffffff');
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
  assert.match(lines.note ?? '', /^1 picture left out.*1 drawn shape was left out.*show as "\?"/);
});
