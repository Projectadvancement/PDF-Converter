import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument, degrees } from 'pdf-lib';
import {
  applyPageNumbersToPdf,
  applyWatermarkToPdf,
  clampWatermarkOpacity,
  computePageNumberPlacement,
  computeRotatedTextCenterPlacement,
  computeTiledWatermarkCenters,
  formatPageNumberLabel,
} from './protectExtras';
import { getUprightPageDimensions } from './protectPdf';

test('clampWatermarkOpacity constrains slider range strictly between 10% and 60%', () => {
  assert.equal(clampWatermarkOpacity(5), 0.1);
  assert.equal(clampWatermarkOpacity(10), 0.1);
  assert.equal(clampWatermarkOpacity(35), 0.35);
  assert.equal(clampWatermarkOpacity(60), 0.6);
  assert.equal(clampWatermarkOpacity(95), 0.6);
});

test('computeRotatedTextCenterPlacement handles 0/90/180/270 rotations with CropBox offsets and shrinks wide text', () => {
  const box = { x: 20, y: 30, width: 500, height: 700 };

  for (const rot of [0, 90, 180, 270] as const) {
    const { width: dispW, height: dispH } = getUprightPageDimensions(box, rot);
    const placed = computeRotatedTextCenterPlacement(
      dispW / 2,
      dispH / 2,
      45,
      box,
      rot,
      48,
      (s) => s * 6,
      dispW * 0.8
    );

    assert.equal(placed.rotateDegrees, (rot + 45) % 360);
    assert.ok(placed.x >= box.x - 10 && placed.x <= box.x + box.width + 10);
    assert.ok(placed.y >= box.y - 10 && placed.y <= box.y + box.height + 10);
  }

  const shrunk = computeRotatedTextCenterPlacement(
    300,
    400,
    45,
    box,
    0,
    100,
    (s) => s * 20, // way wider than maxSpanWidth
    400
  );
  assert.ok(shrunk.fontSize < 25, `Expected shrunk fontSize < 25, got ${shrunk.fontSize}`);
});

test('computeTiledWatermarkCenters produces staggered multi-point coverage', () => {
  const centers = computeTiledWatermarkCenters(612, 792, 160, 32);
  assert.ok(centers.length >= 6);
  for (const c of centers) {
    assert.ok(c.cx >= -80 && c.cx <= 692);
    assert.ok(c.cy >= -32 && c.cy <= 824);
  }
});

test('formatPageNumberLabel formats all 4 required formats', () => {
  assert.equal(formatPageNumberLabel(2, 12, 'number'), '2');
  assert.equal(formatPageNumberLabel(2, 12, 'fraction'), '2 / 12');
  assert.equal(formatPageNumberLabel(2, 12, 'page-number'), 'Page 2');
  assert.equal(formatPageNumberLabel(2, 12, 'page-of-total'), 'Page 2 of 12');
});

test('computePageNumberPlacement positions all 6 spots within margins across 0 and 90 deg rotations', () => {
  const box = { x: 10, y: 20, width: 600, height: 800 };

  const tl0 = computePageNumberPlacement('top-left', box, 0, 12, 40);
  const tr0 = computePageNumberPlacement('top-right', box, 0, 12, 40);
  const bl0 = computePageNumberPlacement('bottom-left', box, 0, 12, 40);
  assert.equal(tl0.rotateDegrees, 0);
  assert.ok(tl0.x < tr0.x);
  assert.ok(tl0.y > bl0.y);

  const tr90 = computePageNumberPlacement('top-right', box, 90, 12, 40);
  const br90 = computePageNumberPlacement('bottom-right', box, 90, 12, 40);
  assert.equal(tr90.rotateDegrees, 90);
  // Under 90 deg CW rotation, visual top (small dy) has smaller PDF X than visual bottom (large dy)
  assert.ok(tr90.x < br90.x);
});

test('applyWatermarkToPdf and applyPageNumbersToPdf honor skipCoverPage and produce valid PDFs', async () => {
  const doc = await PDFDocument.create();
  doc.addPage([400, 600]);
  const p2 = doc.addPage([400, 600]);
  p2.setRotation(degrees(90));
  doc.addPage([400, 600]);
  const bytes = await doc.save();
  const file = new File([new Uint8Array(bytes)], 'contract.pdf', { type: 'application/pdf' });

  const wmRes = await applyWatermarkToPdf(file, {
    text: 'CONFIDENTIAL',
    style: 'diagonal',
    opacityPct: 30,
    fontSize: 44,
    colorHex: '#DC2626',
    skipCoverPage: true,
  });
  assert.equal(wmRes.fileName, 'contract-watermarked.pdf');
  assert.equal(wmRes.pageCount, 3);
  assert.equal(wmRes.stampedPages, 2);
  const wmReloaded = await PDFDocument.load(await wmRes.blob.arrayBuffer());
  assert.equal(wmReloaded.getPageCount(), 3);

  const pnRes = await applyPageNumbersToPdf(file, {
    position: 'bottom-center',
    format: 'page-of-total',
    skipCoverPage: true,
    fontSize: 11,
    colorHex: '#0F172A',
  });
  assert.equal(pnRes.fileName, 'contract-numbered.pdf');
  assert.equal(pnRes.pageCount, 3);
  assert.equal(pnRes.stampedPages, 2);
  const pnReloaded = await PDFDocument.load(await pnRes.blob.arrayBuffer());
  assert.equal(pnReloaded.getPageCount(), 3);
});
