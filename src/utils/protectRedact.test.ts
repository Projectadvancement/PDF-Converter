import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument, PDFName, PDFRawStream, StandardFonts, decodePDFRawStream } from 'pdf-lib';
import {
  buildTextLinesFromSpans,
  clampRedactBoxRect,
  detectSmartPatternsInDocumentLines,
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
  const found = await findLeftovers(await saveVisiblePagesOnly(doc));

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
