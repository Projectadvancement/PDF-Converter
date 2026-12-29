import test from 'node:test';
import assert from 'node:assert/strict';
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFNumber,
  PDFRawStream,
  PDFRef,
  PDFString,
  StandardFonts,
  decodePDFRawStream,
} from 'pdf-lib';
import { OPS, getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { copyAttachments, copyBookmarks, copyPagesInto, renameFieldsInScript } from './copyPages';
import { getPageText } from './pageText';
import {
  detectSmartPatternsInDocumentLines,
  extractDocumentTextLines,
  findSearchMatchesInDocumentLines,
  measureLetterWidths,
  replaceWithBlankPage,
  saveVisiblePagesOnly,
} from './protectRedact';

const name = PDFName.of;

/** Two pages: each has its own field in the group "form1", and page 1 links to page 2. */
async function makeForm(ssn = 'SECRET-123', rotate = 0): Promise<PDFDocument> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const [first, second] = [doc.addPage([400, 400]), doc.addPage([400, 400])];
  first.drawText('First page', { x: 20, y: 300, font, size: 12 });
  second.drawText('Second page HIDDENTEXT', { x: 20, y: 300, font, size: 12 });
  const form = doc.getForm();
  const email = form.createTextField('form1.email');
  email.setText('an@example.com');
  email.addToPage(first, { x: 20, y: 200, width: 200, height: 20 });
  const id = form.createTextField('form1.ssn');
  id.setText(ssn);
  id.addToPage(second, { x: 20, y: 200, width: 200, height: 20 });
  const link = doc.context.register(
    doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [0, 0, 50, 50], Dest: [second.ref, 'Fit'] })
  );
  first.node.addAnnot(link);
  if (rotate) first.node.set(name('Rotate'), doc.context.obj(rotate));
  return PDFDocument.load(await doc.save());
}

const reload = async (doc: PDFDocument) => PDFDocument.load(await doc.save());

function everythingIn(doc: PDFDocument): string {
  return doc.context
    .enumerateIndirectObjects()
    .map(([, obj]) => {
      if (!(obj instanceof PDFRawStream)) return obj.toString();
      const body = Buffer.from(decodePDFRawStream(obj).decode()).toString('latin1');
      return obj.dict.toString() + body.replace(/<([0-9a-f]+)>/gi, (_, hex) => Buffer.from(hex, 'hex').toString('latin1'));
    })
    .join('\n');
}

function linkTarget(doc: PDFDocument, pageIndex: number): unknown {
  const annots = doc.getPage(pageIndex).node.Annots()!;
  for (let i = 0; i < annots.size(); i++) {
    const annot = annots.lookup(i, PDFDict);
    if (annot.get(name('Subtype')) === name('Link')) return annot.lookup(name('Dest'), PDFArray).get(0);
  }
  return undefined;
}

test('pages left out leave nothing behind through links or form fields', async () => {
  const source = await makeForm();
  assert.match(everythingIn(source), /HIDDENTEXT/);
  assert.match(everythingIn(source), /SECRET-123/);

  const target = await PDFDocument.create();
  (await copyPagesInto(target, source, [0])).forEach((page) => target.addPage(page));
  const out = await reload(target);
  assert.doesNotMatch(everythingIn(out), /HIDDENTEXT|SECRET-123/);
  assert.deepEqual(out.getForm().getFields().map((f) => f.getName()), ['form1.email']);
  assert.ok(!(linkTarget(out, 0) instanceof PDFRef));
});

test('a redacted page does not survive through a form field on another page', async () => {
  const doc = await makeForm();
  replaceWithBlankPage(doc, 1, 400, 400);
  const out = await PDFDocument.load(await (await saveVisiblePagesOnly(doc)).arrayBuffer());
  assert.doesNotMatch(everythingIn(out), /HIDDENTEXT|SECRET-123/);
  assert.equal(out.getForm().getTextField('form1.email').getText(), 'an@example.com');
});

test('merged forms stay fillable, keep their own answers, and links reach the merged page', async () => {
  const target = await PDFDocument.create();
  for (const source of [await makeForm('one'), await makeForm('two')]) {
    (await copyPagesInto(target, source)).forEach((page) => target.addPage(page));
  }
  const out = await reload(target);
  const form = out.getForm();
  assert.deepEqual(form.getFields().map((f) => f.getName()).sort(), [
    'form1-2.email',
    'form1-2.ssn',
    'form1.email',
    'form1.ssn',
  ]);
  assert.equal(form.getTextField('form1.ssn').getText(), 'one');
  assert.equal(form.getTextField('form1-2.ssn').getText(), 'two');
  form.getTextField('form1-2.ssn').setText('changed');
  await out.save();
  assert.equal(linkTarget(out, 0), out.getPage(1).ref);
  assert.equal(linkTarget(out, 2), out.getPage(3).ref);
});

test('pictures the page does not draw are dropped, ones it draws stay', async () => {
  const doc = await PDFDocument.create();
  const picture = (text: string) =>
    doc.context.register(
      doc.context.stream(`% ${text}`, { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 1, 1], Resources: {} })
    );
  const shared = doc.context.register(
    doc.context.obj({ XObject: { Im1: picture('PICTURE-ONE'), Im10: picture('PICTURE-TEN') } })
  );
  for (const content of ['q /Im1 Do Q', 'q /Im10 Do Q']) {
    const page = doc.addPage();
    page.node.set(name('Resources'), shared);
    page.node.set(name('Contents'), doc.context.register(doc.context.stream(content)));
  }
  const source = await reload(doc);
  for (const [index, kept, dropped] of [
    [0, 'PICTURE-ONE', 'PICTURE-TEN'],
    [1, 'PICTURE-TEN', 'PICTURE-ONE'],
  ] as const) {
    const target = await PDFDocument.create();
    (await copyPagesInto(target, source, [index])).forEach((page) => target.addPage(page));
    const all = everythingIn(await reload(target));
    assert.ok(all.includes(kept) && !all.includes(dropped));
  }
});

test('text typed into form fields is read, and found for redaction, on turned pages too', async () => {
  for (const rotate of [0, 90, 180, 270]) {
    const doc = await makeForm('x', rotate);
    const pdf = await getDocument({ data: await doc.save() }).promise;
    const page = await pdf.getPage(1);
    const typed = (await getPageText(page)).filter((item) => item.box);
    assert.deepEqual(typed.map((item) => item.str), ['an@example.com']);

    const pages = await extractDocumentTextLines(pdf);
    for (const boxes of [
      findSearchMatchesInDocumentLines(pages, 'example.com'),
      detectSmartPatternsInDocumentLines(pages, 'email'),
    ]) {
      assert.equal(boxes.length, 1);
      // The box must cover the field where the turned page shows it.
      const viewport = page.getViewport({ scale: 1 });
      const [x1, y1] = viewport.convertToViewportPoint(20, 200);
      const [x2, y2] = viewport.convertToViewportPoint(220, 220);
      const { xPct, yPct, wPct, hPct } = boxes[0];
      assert.ok(xPct * 400 <= Math.min(x1, x2) + 0.6 && (xPct + wPct) * 400 >= Math.max(x1, x2) - 0.6);
      assert.ok(yPct * 400 <= Math.min(y1, y2) + 0.6 && (yPct + hPct) * 400 >= Math.max(y1, y2) - 0.6);
      assert.ok(wPct * hPct < 0.05);
    }
    await pdf.loadingTask.destroy();
  }
});

test('links that name their target reach the copied page', async () => {
  for (const viaAction of [false, true]) {
    const doc = await PDFDocument.create();
    const [first, second] = [doc.addPage(), doc.addPage()];
    doc.catalog.set(
      name('Names'),
      doc.context.obj({ Dests: { Kids: [{ Names: [PDFString.of('ch1'), { D: [second.ref, 'Fit'] }] }] } })
    );
    const target = PDFString.of('ch1');
    first.node.addAnnot(
      doc.context.register(
        doc.context.obj({
          Type: 'Annot',
          Subtype: 'Link',
          Rect: [0, 0, 9, 9],
          ...(viaAction ? { A: { S: 'GoTo', D: target } } : { Dest: target }),
        })
      )
    );
    const merged = await PDFDocument.create();
    (await copyPagesInto(merged, await reload(doc))).forEach((page) => merged.addPage(page));
    const out = await reload(merged);
    assert.equal(linkTarget(out, 0), out.getPage(1).ref);
  }
});

test('hidden layers stay hidden and visible ones stay visible', async () => {
  for (const startsOff of [false, true]) {
    const doc = await PDFDocument.create();
    const [shown, hidden] = ['Shown', 'Hidden'].map((title) =>
      doc.context.register(doc.context.obj({ Type: 'OCG', Name: PDFString.of(title) }))
    );
    doc.catalog.set(
      name('OCProperties'),
      doc.context.obj({
        OCGs: [shown, hidden],
        D: startsOff ? { BaseState: 'OFF', ON: [shown] } : { OFF: [hidden] },
      })
    );
    const page = doc.addPage();
    page.node.set(name('Resources'), doc.context.obj({ Properties: { A: shown, B: hidden } }));
    const merged = await PDFDocument.create();
    const source = await reload(doc);
    for (let i = 0; i < 2; i++) {
      (await copyPagesInto(merged, source)).forEach((copy) => merged.addPage(copy));
    }
    const pdf = await getDocument({ data: await merged.save() }).promise;
    const layers = [...(await pdf.getOptionalContentConfig())].map(([, layer]) => [layer.name, layer.visible]);
    await pdf.loadingTask.destroy();
    assert.deepEqual(layers, [['Shown', true], ['Hidden', false], ['Shown', true], ['Hidden', false]]);
  }
});

test('redaction also finds the choices of a form list that nobody picked', async () => {
  const doc = await PDFDocument.create();
  const list = doc.getForm().createOptionList('people');
  list.setOptions(['Anna Example', 'Bao Example']);
  list.select('Bao Example');
  list.addToPage(doc.addPage([400, 400]), { x: 20, y: 200, width: 200, height: 60 });
  const pdf = await getDocument({ data: await doc.save() }).promise;
  assert.deepEqual((await getPageText(await pdf.getPage(1))).map((item) => item.str), ['Bao Example']);
  const pages = await extractDocumentTextLines(pdf);
  assert.equal(findSearchMatchesInDocumentLines(pages, 'Anna').length, 1);
  assert.equal(findSearchMatchesInDocumentLines(pages, 'Bao').length, 1);
  await pdf.loadingTask.destroy();
});

test('redaction boxes sit on the word when a scan stretches every word differently', async () => {
  const doc = await PDFDocument.create();
  const page = doc.addPage([400, 200]);
  const font = page.node.newFontDictionary('F', (await doc.embedFont('Courier')).ref);
  // In Courier every letter is 6 wide at size 10, so "tape" runs from 20 + 15 to 20 + 15 + 48.
  const words = '50 Tz (many ) Tj 200 Tz (tape ) Tj 40 Tz (recorder with ) Tj 150 Tz (play) Tj';
  const stream = doc.context.flateStream(`BT ${font} 10 Tf 1 0 0 1 20 100 Tm 3 Tr ${words} ET`);
  page.node.set(PDFName.of('Contents'), doc.context.register(stream));
  const pdf = await getDocument({ data: await doc.save() }).promise;
  const pages = await extractDocumentTextLines(pdf);
  assert.equal(pages[0].lines.length, 1);
  await measureLetterWidths(pdf, pages, OPS);
  const [box] = findSearchMatchesInDocumentLines(pages, 'tape');
  assert.ok(box.xPct * 400 <= 35 && box.xPct * 400 > 30, `left ${box.xPct * 400}`);
  const right = (box.xPct + box.wPct) * 400;
  assert.ok(right >= 83 && right < 88, `right ${right}`);
  await pdf.loadingTask.destroy();
});

test('the words inside a signature or stamp are read, and found for redaction', async () => {
  const doc = await PDFDocument.create();
  const page = doc.addPage([400, 400]);
  const font = (await doc.embedFont(StandardFonts.Helvetica)).ref;
  const look = (text: string) =>
    doc.context.register(
      doc.context.flateStream(`BT /F 10 Tf 12 TL 5 30 Td (Signed by) Tj T* ${text} TJ ET`, {
        Type: 'XObject',
        Subtype: 'Form',
        BBox: [0, 0, 150, 50],
        Resources: { Font: { F: font } },
      })
    );
  const base = { Type: 'Annot', F: 4 };
  const annots = [
    { ...base, Subtype: 'Widget', FT: 'Sig', Rect: [20, 20, 170, 70], AP: { N: look('[(Anna) -300 (Example)]') } },
    { ...base, Subtype: 'Stamp', Rect: [20, 200, 170, 250], AP: { N: look('[(Bao)]') } },
  ];
  page.node.set(name('Annots'), doc.context.obj(annots.map((a) => doc.context.register(doc.context.obj(a)))));
  const pdf = await getDocument({ data: await doc.save() }).promise;
  const texts = (await getPageText(await pdf.getPage(1))).map((item) => item.str);
  assert.deepEqual(texts.sort(), ['Anna Example', 'Bao', 'Signed by', 'Signed by']);
  const [box] = findSearchMatchesInDocumentLines(await extractDocumentTextLines(pdf), 'Anna Example');
  assert.ok(box.xPct * 400 <= 20 && (box.xPct + box.wPct) * 400 >= 170);
  assert.ok(box.yPct * 400 <= 330 && (box.yPct + box.hPct) * 400 >= 380);
  await pdf.loadingTask.destroy();
});

/** Three pages: "Part" (page 1, open) holds "Named" (page 2, by name) and "Last" (page 3). */
async function makeBookmarked(title: string): Promise<PDFDocument> {
  const doc = await PDFDocument.create();
  const pages = [doc.addPage(), doc.addPage(), doc.addPage()];
  const { context, catalog } = doc;
  const [root, part, named, last] = Array.from({ length: 4 }, () => context.nextRef());
  const text = (value: string) => PDFString.of(value);
  context.assign(root, context.obj({ Type: 'Outlines', First: part, Last: part, Count: 3 }));
  context.assign(part, context.obj({ Title: text(title), Parent: root, First: named, Last: last, Count: 2, Dest: [pages[0].ref, 'Fit'] }));
  context.assign(named, context.obj({ Title: text('Named'), Parent: part, Next: last, A: { S: 'GoTo', D: text('there') } }));
  context.assign(last, context.obj({ Title: text('Last'), Parent: part, Prev: named, Dest: [2, 'XYZ', null, 50, null] }));
  catalog.set(name('Outlines'), root);
  catalog.set(name('Names'), context.obj({ Dests: { Names: [text('there'), [pages[1].ref, 'Fit']] } }));
  await doc.attach(new TextEncoder().encode(`data of ${title}`), 'data.txt');
  return reload(doc);
}

const readBookmarks = async (doc: PDFDocument) => {
  const pdf = await getDocument({ data: await doc.save() }).promise;
  const list = async (items: Awaited<ReturnType<typeof pdf.getOutline>>): Promise<string[]> =>
    (
      await Promise.all(
        (items ?? []).map(async (item) => [
          `${item.title} ${(await pdf.getPageIndex((item.dest as [never])[0])) + 1}`,
          ...(await list(item.items as typeof items)).map((line) => `- ${line}`),
        ])
      )
    ).flat();
  const names = [...((await pdf.getAttachments()) as Map<string, unknown> | null ?? new Map()).keys()];
  const files = await Promise.all(names.map((id) => pdf.getAttachmentContent(id)));
  return {
    bookmarks: await list(await pdf.getOutline()),
    files: files.map((file) => new TextDecoder().decode(file as Uint8Array)),
  };
};

test('merged files keep their bookmarks and attached files', async () => {
  const target = await PDFDocument.create();
  for (const title of ['One', 'Two']) {
    const source = await makeBookmarked(title);
    const pages = await copyPagesInto(target, source);
    pages.forEach((page) => target.addPage(page));
    copyBookmarks(target, source, pages);
    copyAttachments(target, source);
  }
  const { bookmarks, files } = await readBookmarks(target);
  assert.deepEqual(bookmarks, ['One 1', '- Named 2', '- Last 3', 'Two 4', '- Named 5', '- Last 6']);
  assert.deepEqual(files, ['data of One', 'data of Two']);
  assert.equal(target.catalog.lookup(name('Outlines'), PDFDict).lookup(name('Count'), PDFNumber).asNumber(), 6);
});

test('split pages keep only their own bookmarks, below the headings they had', async () => {
  const source = await makeBookmarked('One');
  const target = await PDFDocument.create();
  const pages = await copyPagesInto(target, source, [2]);
  pages.forEach((page) => target.addPage(page));
  copyBookmarks(target, source, pages, [2]);
  const { bookmarks, files } = await readBookmarks(target);
  assert.deepEqual(bookmarks, ['One 1', '- Last 1']);
  assert.deepEqual(files, []);
});

test('fields that add up others keep doing so in the new file', async () => {
  const source = await makeForm();
  const form = source.catalog.getAcroForm()!.dict;
  const field = source.getForm().getTextField('form1.email').acroField.ref;
  form.set(name('CO'), source.context.obj([field, source.getForm().getTextField('form1.ssn').acroField.ref]));
  const target = await PDFDocument.create();
  (await copyPagesInto(target, source, [0])).forEach((page) => target.addPage(page));
  const order = target.catalog.getAcroForm()!.dict.lookup(name('CO'), PDFArray);
  assert.equal(order.size(), 1);
  assert.equal(order.get(0), target.getForm().getTextField('form1.email').acroField.ref);
});

test('scripts of a second form ask for its own fields, and all other words stay', () => {
  const renamed = new Map([['a', 'a-2'], ['row', 'row-2'], ['SUM', 'SUM-2'], ['tổng', 'tổng-2']]);
  for (const [before, after] of [
    ['AFSimple_Calculate("SUM", new Array ("a", "b", "row.1", "SUM"));', 'AFSimple_Calculate("SUM", new Array ("a-2", "b", "row-2.1", "SUM-2"));'],
    ["AFSimple_Calculate('SUM', 'b, a,row.1')", `AFSimple_Calculate('SUM', "b,a-2,row-2.1")`],
    [`this.getField('a').value * getField( "b" ).value`, `this.getField("a-2").value * getField( "b" ).value`],
    ['getField("t\\u1ed5ng")', 'getField("tổng-2")'],
    ['if (getField("b").value == "a") event.value = "row";', 'if (getField("b").value == "a") event.value = "row";'],
  ]) {
    assert.equal(renameFieldsInScript(before, renamed), after);
  }
  const asked: string[] = [];
  const doc = { getField: (field: string) => asked.push(field) };
  new Function(renameFieldsInScript('for (var i = 1; i < 3; i++) { this.getField("row." + (i)); this.getField("x" + i); }', renamed)).call(doc);
  assert.deepEqual(asked, ['row-2.1', 'x1', 'row-2.2', 'x2']);
});

test('the total of a second copy of a form adds up its own numbers', async () => {
  const doc = await PDFDocument.create();
  const total = doc.getForm().createTextField('total');
  total.addToPage(doc.addPage());
  const script = 'AFSimple_Calculate("SUM", new Array("total"));';
  for (const JS of [PDFString.of(script), doc.context.register(doc.context.flateStream(script))]) {
    total.acroField.dict.set(name('AA'), doc.context.obj({ C: { S: 'JavaScript', JS } }));
    const target = await PDFDocument.create();
    for (let i = 0; i < 2; i++) {
      (await copyPagesInto(target, await reload(doc))).forEach((page) => target.addPage(page));
    }
    const scripts = (await reload(target)).getForm().getFields().map((field) => {
      const js = field.acroField.dict.lookup(name('AA'), PDFDict).lookup(name('C'), PDFDict).lookup(name('JS'));
      const text = js instanceof PDFRawStream ? Buffer.from(decodePDFRawStream(js).decode()).toString() : (js as PDFString).decodeText();
      return [field.getName(), text];
    });
    assert.deepEqual(scripts, [['total', script], ['total-2', script.replace('"total"', '"total-2"')]]);
  }
});
