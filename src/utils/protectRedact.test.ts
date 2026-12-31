import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument, PDFName, PDFRawStream, PDFString, StandardFonts, decodePDFRawStream } from 'pdf-lib';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import {
  buildTextLinesFromSpans,
  clampRedactBoxRect,
  onlyNewBoxes,
  describeTextlessPages,
  detectSmartPatternsInDocumentLines,
  extractDocumentTextLines,
  findSearchMatchesInDocumentLines,
  mapPdfTextItemToVisualSpan,
  replaceWithBlankPage,
  resizeRedactBoxRect,
  saveVisiblePagesOnly,
} from './protectRedact';

// Builds a 2-page PDF: page 2 holds the secret, page 1 links to page 2, author is set.
async function makeSecretPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  doc.setAuthor('Alice Example');
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const first = doc.addPage([300, 300]);
  const second = doc.addPage([300, 300]);
  second.drawText('TOPSECRET', { x: 20, y: 150, size: 18, font });
  const link = doc.context.register(
    doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [0, 0, 50, 50], Dest: [second.ref, 'Fit'] })
  );
  first.node.set(PDFName.of('Annots'), doc.context.obj([link]));
  return doc.save();
}

// Looks through every object in the file, hidden ones included, for the secret and the author.
async function findLeftovers(bytes: Uint8Array) {
  const doc = await PDFDocument.load(bytes);
  const secretHex = Buffer.from('TOPSECRET').toString('hex').toUpperCase();
  let secret = false;
  let pageObjects = 0;
  for (const [, obj] of doc.context.enumerateIndirectObjects()) {
    if (obj instanceof PDFRawStream) {
      const text = Buffer.from(decodePDFRawStream(obj).decode()).toString('latin1').toUpperCase();
      if (text.includes(secretHex) || text.includes('TOPSECRET')) secret = true;
    } else if (obj.toString().includes('/Type /Page') && !obj.toString().includes('/Type /Pages')) {
      pageObjects++;
    }
  }
  return { secret, author: doc.getAuthor() ?? '', pageObjects, visiblePages: doc.getPageCount() };
}

test('redacting a page leaves no hidden copy of its text, even when another page links to it', async () => {
  // Control: the old way (removePage + insertPage + save) keeps the secret, so the check below can see it.
  const before = await PDFDocument.load(await makeSecretPdf());
  before.removePage(1);
  before.insertPage(1, [300, 300]);
  assert.equal((await findLeftovers(await before.save())).secret, true);

  const doc = await PDFDocument.load(await makeSecretPdf());
  replaceWithBlankPage(doc, 1, 300, 300);
  const found = await findLeftovers(new Uint8Array(await (await saveVisiblePagesOnly(doc)).arrayBuffer()));

  assert.equal(found.visiblePages, 2);
  assert.equal(found.secret, false);
  assert.equal(found.author, '');
});

test('mapPdfTextItemToVisualSpan maps 0 deg and 90 deg rotated viewport transforms into 0..1 visual coords', () => {
  // Upright 600x800 viewport: transform scales Y downward: [1, 0, 0, -1, 0, 800]
  const vp0 = [1, 0, 0, -1, 0, 800];
  const span0 = mapPdfTextItemToVisualSpan(
    { str: 'SECRET', transform: [12, 0, 0, 12, 60, 700], width: 60, height: 12 },
    vp0,
    600,
    800
  );
  assert.ok(span0);
  assert.ok(span0.xPct >= 0.09 && span0.xPct <= 0.11);
  // PDF y=700 in 800pt height => near visual top (~0.11)
  assert.ok(span0.yPct >= 0.1 && span0.yPct <= 0.14);

  // 90 deg CW rotated 600x800 PDF (upright width=800, height=600):
  // PDF.js viewport transform for 90 deg CW: [0, 1, 1, 0, 0, 0]
  const vp90 = [0, 1, 1, 0, 0, 0];
  const span90 = mapPdfTextItemToVisualSpan(
    { str: 'TOP', transform: [12, 0, 0, 12, 100, 100], width: 40, height: 12 },
    vp90,
    800,
    600
  );
  assert.ok(span90);
  assert.ok(span90.xPct >= 0 && span90.xPct <= 1);
  assert.ok(span90.yPct >= 0 && span90.yPct <= 1);
});

test('buildTextLinesFromSpans + findSearchMatchesInDocumentLines match across split spans case-insensitively', () => {
  const lines = buildTextLinesFromSpans(1, [
    { str: 'Contact', xPct: 0.1, yPct: 0.2, wPct: 0.12, hPct: 0.02 },
    { str: 'alice', xPct: 0.24, yPct: 0.2, wPct: 0.08, hPct: 0.02 },
    { str: '@acme.com', xPct: 0.32, yPct: 0.2, wPct: 0.15, hPct: 0.02 },
    { str: 'today', xPct: 0.49, yPct: 0.2, wPct: 0.08, hPct: 0.02 },
  ]);

  assert.equal(lines.length, 1);
  assert.equal(lines[0].text, 'Contact alice@acme.com today');

  const hits = findSearchMatchesInDocumentLines([{ pageNumber: 1, lines }], 'ALICE@ACME.COM');
  assert.equal(hits.length, 1);
  assert.equal(hits[0].source, 'search');
  assert.ok(hits[0].xPct >= 0.23 && hits[0].xPct <= 0.25);
  assert.ok(hits[0].wPct >= 0.22 && hits[0].wPct <= 0.25);
});

test('detectSmartPatternsInDocumentLines identifies emails, phones, and IDs/cards while ignoring dates', () => {
  const lines = buildTextLinesFromSpans(2, [
    { str: 'Email: jane.doe@secret.io | Phone: (415) 555-0182', xPct: 0.1, yPct: 0.1, wPct: 0.7, hPct: 0.02 },
    { str: 'Date: 2026-12-07 | SSN: 123-45-6789 | Card: 4111-2222-3333-4444', xPct: 0.1, yPct: 0.2, wPct: 0.8, hPct: 0.02 },
  ]);
  const pages = [{ pageNumber: 2, lines }];

  const emails = detectSmartPatternsInDocumentLines(pages, 'email');
  assert.equal(emails.length, 1);
  assert.equal(emails[0].label, 'jane.doe@secret.io');

  const phones = detectSmartPatternsInDocumentLines(pages, 'phone');
  assert.equal(phones.length, 1);
  assert.equal(phones[0].label, '(415) 555-0182');

  const ids = detectSmartPatternsInDocumentLines(pages, 'id-card');
  assert.equal(ids.length, 2);
  assert.deepEqual(
    ids.map((x) => x.label),
    ['123-45-6789', '4111-2222-3333-4444']
  );
});

test('clampRedactBoxRect and resizeRedactBoxRect keep boxes inside 0..1 page bounds', () => {
  const clamped = clampRedactBoxRect({ xPct: 0.9, yPct: 0.95, wPct: 0.3, hPct: 0.2 });
  assert.ok(clamped.xPct + clamped.wPct <= 1.00001);
  assert.ok(clamped.yPct + clamped.hPct <= 1.00001);

  const resized = resizeRedactBoxRect({ xPct: 0.5, yPct: 0.5, wPct: 0.2, hPct: 0.1 }, 0.8, 0.8);
  assert.equal(resized.xPct, 0.5);
  assert.equal(resized.yPct, 0.5);
  assert.equal(resized.wPct, 0.5);
  assert.equal(resized.hPct, 0.5);
});

test('a box can cover a whole page or a single thin line', () => {
  const page = { xPct: 0, yPct: 0, wPct: 1, hPct: 1 };
  assert.deepEqual(clampRedactBoxRect(page), page);
  const line = { xPct: 0.1, yPct: 0.3, wPct: 0.4, hPct: 0.006 };
  assert.deepEqual(clampRedactBoxRect(line), line);
});

test('onlyNewBoxes keeps every box that hides something more', () => {
  const box = (xPct: number, yPct: number, wPct: number, enabled = true) => ({
    id: `${xPct}-${yPct}-${wPct}`,
    pageNumber: 1,
    xPct,
    yPct,
    wPct,
    hPct: 0.004,
    source: 'search' as const,
    label: '',
    enabled,
  });
  const hoa = box(0.1, 0.5, 0.03);
  const hoan = box(0.1, 0.5, 0.04);
  assert.deepEqual(onlyNewBoxes([hoa], [hoan]), [hoan]);
  assert.deepEqual(onlyNewBoxes([hoan], [hoa, hoan]), []);
  // Switched off boxes hide nothing, but the same box is not listed twice.
  assert.deepEqual(onlyNewBoxes([{ ...hoan, enabled: false }], [hoa, hoan]), [hoa]);
  // Small print: lines right under each other are different finds.
  const lines = [0.5, 0.504, 0.508].map((y) => box(0.1, y, 0.04));
  assert.deepEqual(onlyNewBoxes([], lines), lines);
});

test('search boxes follow the real letter widths, also on sideways text', () => {
  // "iiSS": narrow letters, then the part to hide. Text of 100 pt starting at 100, 100 on a 400 x 400 page.
  const letterWidths = new Map([['f1', new Map([['i', 0.2], ['S', 0.8]])]]);
  const boxFor = (transform: number[]) => {
    const span = mapPdfTextItemToVisualSpan(
      { str: 'iiSS', transform, width: 100, height: 50, fontName: 'f1' },
      [1, 0, 0, -1, 0, 400],
      400,
      400
    );
    assert.ok(span);
    const page = { pageNumber: 1, lines: buildTextLinesFromSpans(1, [span]), letterWidths };
    const [box] = findSearchMatchesInDocumentLines([page], 'SS');
    return {
      left: box.xPct * 400,
      right: (box.xPct + box.wPct) * 400,
      top: box.yPct * 400,
      bottom: (box.yPct + box.hPct) * 400,
    };
  };

  // "ii" takes 20 of the 100 points, so the hidden part runs from 120 to 200.
  const level = boxFor([50, 0, 0, 50, 100, 100]);
  assert.ok(level.left <= 120 && level.left > 115, `left ${level.left}`);
  assert.ok(level.right >= 200 && level.right < 205, `right ${level.right}`);

  // Running up the page, it covers 120..200 from the bottom, which is 200..280 from the top.
  const sideways = boxFor([0, 50, -50, 0, 100, 100]);
  assert.ok(sideways.top <= 200 && sideways.top > 195, `top ${sideways.top}`);
  assert.ok(sideways.bottom >= 280 && sideways.bottom < 285, `bottom ${sideways.bottom}`);
});

test('search finds phrases that wrap, are widely spaced, or store their accents separately', () => {
  const at = (str: string, yPct: number) => ({ str, xPct: 0.1, yPct, wPct: 0.5, hPct: 0.02 });
  const search = (query: string, ...texts: string[]) =>
    findSearchMatchesInDocumentLines(
      [{ pageNumber: 1, lines: buildTextLinesFromSpans(1, texts.map((t, i) => at(t, 0.1 + i * 0.1))) }],
      query
    ).map((box) => box.label);

  assert.deepEqual(search('Nguyen Van Anh', 'signed by Nguyen Van', 'Anh on Monday'), ['Nguyen Van', 'Anh']);
  assert.deepEqual(search('secret plan', 'T H E S E C R E T P L A N'), ['S E C R E T P L A N']);
  assert.equal(search('Nguy\u1EC5n', 'Nguy\u00EA\u0303n').length, 1);
  assert.deepEqual(search('Suite 300', 'Scottsdale R o a d , S u i t e 3 0 0 Arizona'), ['S u i t e 3 0 0']);
  assert.deepEqual(search('cat', 'epic at noon'), []);
});

test('phone detection knows numbers that end in a short group, and leaves amounts alone', () => {
  const detect = (text: string) =>
    detectSmartPatternsInDocumentLines(
      [
        {
          pageNumber: 1,
          lines: buildTextLinesFromSpans(1, [{ str: text, xPct: 0.1, yPct: 0.1, wPct: 0.5, hPct: 0.02 }]),
        },
      ],
      'phone'
    ).map((box) => box.label);

  const phones = ['0912 345 678', '+84 912 345 678', '0171 123 45 67', '(415) 555-0182'];
  const inPairs = ['0912.34.56.78', '0912 34 56 78', '+84 912 34 56 78', '091.2345.678', '0912 3456 78', '024 38 25 12 34'];
  for (const phone of [...phones, ...inPairs]) {
    assert.deepEqual(detect(`Call ${phone} today`), [phone]);
  }
  for (const text of ['Total 12.345.678 VND', 'Total 1.012.345.678 VND', 'Date 2026-12-07', '01.02.2026 10', '0 10 20 30 40 50']) {
    assert.deepEqual(detect(text), []);
  }
});

test('describeTextlessPages warns when pages cannot be searched', () => {
  const lines = buildTextLinesFromSpans(1, [{ str: 'Hi', xPct: 0.1, yPct: 0.1, wPct: 0.1, hPct: 0.02 }]);
  const page = (pageNumber: number, isScan: boolean) => ({ pageNumber, lines: isScan ? [] : lines });
  assert.equal(describeTextlessPages([page(1, false)]), '');
  assert.match(describeTextlessPages([page(1, false), page(2, true)]), /1 of 2 pages/);
  assert.match(describeTextlessPages([page(1, true)]), /scanned/);
});

test('detects 12-digit Vietnamese citizen IDs in full', () => {
  const detect = (text: string) =>
    detectSmartPatternsInDocumentLines(
      [
        {
          pageNumber: 1,
          lines: buildTextLinesFromSpans(1, [{ str: text, xPct: 0.1, yPct: 0.1, wPct: 0.5, hPct: 0.02 }]),
        },
      ],
      'id-card'
    ).map((box) => box.label);
  assert.deepEqual(detect('CCCD: 012345678901'), ['012345678901']);
  assert.deepEqual(detect('So 012 345 678 901.'), ['012 345 678 901']);
  assert.deepEqual(detect('Order 112345678901, 0123456789012, 0912345678'), ['0123456789012']);
});

test('finds passports, old 9-digit ID cards and other personal numbers by their Vietnamese and English names', () => {
  const detect = (...texts: string[]) =>
    detectSmartPatternsInDocumentLines(
      [
        {
          pageNumber: 1,
          lines: texts.flatMap((str, i) =>
            buildTextLinesFromSpans(1, [{ str, xPct: 0.1, yPct: 0.1 + i * 0.05, wPct: 0.5, hPct: 0.02 }])
          ),
        },
      ],
      'id-card'
    ).map((box) => box.label);

  const found: Record<string, string> = {
    'Hộ chiếu: C1234567': 'C1234567',
    ['Hộ chiếu số C1234567 cấp ngày 01/02/2020'.normalize('NFD')]: 'C1234567',
    'Số hộ chiếu (Passport No.): P01234567': 'P01234567',
    'Passport number: 561234567': '561234567',
    'Số CMND: 125678901 cấp ngày 01/02/2010': '125678901',
    'CMND: 125.678.901': '125.678.901',
    'CMND: 012345678 01/02/2010': '012345678',
    'Giấy CMND số: 0 1 2 3 4 5 6 7 8': '0 1 2 3 4 5 6 7 8',
    'Nguyễn Văn An, 125678901, Hà Nội': '125678901',
    'Ông An – 012 345 678': '012 345 678',
    'Mã số thuế: 0312345678-001': '0312345678-001',
    'Số tài khoản: 0011 0022 33445 Vietcombank': '0011 0022 33445',
    'Giấy phép lái xe số 790123456789': '790123456789',
    'Số thẻ BHYT: DN4797912345678': 'DN4797912345678',
    'Employee ID: NV0123': 'NV0123',
  };
  for (const [text, number] of Object.entries(found)) assert.deepEqual(detect(text), [number], text);

  // Numbers in a column whose heading names an ID paper.
  assert.deepEqual(detect('Họ tên | Số CMND/Hộ chiếu', 'An 512345678', 'Bình EA1234567'), ['512345678', 'EA1234567']);

  for (const text of [
    'Tổng cộng: 150000000',
    'Giá 125678901 đồng',
    'USD 125678901',
    'Thành tiền 125.678.901',
    'Lệ phí cấp hộ chiếu: 200.000 đồng',
    'Số dư tài khoản: 15.000.000',
    'CMND cấp ngày 01.02.2010',
    'CMND: ........ Điện thoại: 0912345678',
    'Thông tin chung',
    'They were identified, ideally at home',
    'Đơn hàng 512345678',
    'Phone 024 382 512 34',
    '0 1 2 3 4 5 6 7 8',
  ]) {
    assert.deepEqual(detect(text), [], text);
  }
});

test('search also finds what comments say and where links lead, without mistaking them for page text', async () => {
  const doc = await PDFDocument.create();
  const page = doc.addPage([300, 300]);
  const note = { Type: 'Annot', Subtype: 'Text', Rect: [30, 240, 50, 260], T: PDFString.of('Boss'), Contents: PDFString.of('Ask Zorblatt') };
  const link = (uri: string) => ({ Type: 'Annot', Subtype: 'Link', Rect: [150, 0, 300, 30], A: { S: 'URI', URI: PDFString.of(uri) } });
  const annots = [note, link('mailto:zed@example.com'), link('https://example.com/Zorblatt/0912345678')];
  page.node.set(PDFName.of('Annots'), doc.context.obj(annots));
  const pdf = await getDocument({ data: await doc.save() }).promise;
  const pages = await extractDocumentTextLines(pdf);

  const hits = findSearchMatchesInDocumentLines(pages, 'zorblatt');
  assert.equal(hits.length, 2);
  // The box covers the note itself: 10% to 17% from the left, 13% to 20% from the top.
  assert.ok(hits[0].xPct <= 0.1 && hits[0].xPct + hits[0].wPct >= 50 / 300);
  assert.ok(hits[0].yPct <= 40 / 300 && hits[0].yPct + hits[0].hPct >= 0.2);
  assert.equal(findSearchMatchesInDocumentLines(pages, 'Boss').length, 1);
  assert.equal(detectSmartPatternsInDocumentLines(pages, 'email').length, 1);
  assert.equal(detectSmartPatternsInDocumentLines(pages, 'phone').length, 0);
  assert.match(describeTextlessPages(pages), /no selectable text/);
  await pdf.loadingTask.destroy();
});
