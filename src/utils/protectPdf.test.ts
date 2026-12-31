import test from 'node:test';
import assert from 'node:assert/strict';
import {
  fitStampToPage,
  type PlacedStamp,
  putStampOnAllPages,
  clampStampRect,
  getUprightPageDimensions,
  mapVisualRectToPdfImage,
  mapVisualRectToPdfText,
  normalizePageRotation,
  PROTECT_PREVIEW_MAX_BYTES,
  PROTECT_PREVIEW_MAX_PAGES,
  resizeStampRect,
  resolveVisiblePageBox,
  shouldAutoRenderProtectPreview,
} from './protectPdf';

test('normalizePageRotation normalizes arbitrary angles to 0, 90, 180, or 270', () => {
  assert.equal(normalizePageRotation(0), 0);
  assert.equal(normalizePageRotation(90), 90);
  assert.equal(normalizePageRotation(-90), 270);
  assert.equal(normalizePageRotation(450), 90);
  assert.equal(normalizePageRotation(180), 180);
  assert.equal(normalizePageRotation(360), 0);
});

test('resolveVisiblePageBox honors CropBox intersection with MediaBox offsets', () => {
  const media = { x: 0, y: 0, width: 612, height: 792 };
  const crop = { x: 40, y: 60, width: 500, height: 680 };
  assert.deepEqual(resolveVisiblePageBox(media, null), media);
  assert.deepEqual(resolveVisiblePageBox(media, crop), crop);

  // Clipped when CropBox extends outside MediaBox
  const oversizedCrop = { x: -20, y: 50, width: 700, height: 700 };
  assert.deepEqual(resolveVisiblePageBox(media, oversizedCrop), {
    x: 0,
    y: 50,
    width: 612,
    height: 700,
  });
});

test('mapVisualRectToPdfImage maps percentage rects across 0/90/180/270 rotations with CropBox offset', () => {
  const cropBox = { x: 50, y: 80, width: 400, height: 600 };
  // Place stamp at visual top-left: x=10%, y=10%, w=25%, h=10%
  const rect = { xPct: 0.1, yPct: 0.1, wPct: 0.25, hPct: 0.1 };

  // Rotation 0: dispW=400, dispH=600 -> dx=40, dy=60, dw=100, dh=60
  const r0 = mapVisualRectToPdfImage(rect, cropBox, 0);
  assert.deepEqual(r0, {
    x: 50 + 40,
    y: 80 + 600 - (60 + 60),
    width: 100,
    height: 60,
    rotateDegrees: 0,
  });

  // Rotation 90 CW: dispW=600, dispH=400 -> dx=60, dy=40, dw=150, dh=40
  // Anchor visual bottom-left (dx=60, dy+dh=80) -> pdfX = 50 + 80 = 130, pdfY = 80 + 60 = 140
  const r90 = mapVisualRectToPdfImage(rect, cropBox, 90);
  assert.deepEqual(r90, {
    x: 50 + 80,
    y: 80 + 60,
    width: 150,
    height: 40,
    rotateDegrees: 90,
  });

  // Rotation 180 CW: dispW=400, dispH=600 -> dx=40, dy=60, dw=100, dh=60
  // Anchor visual bottom-left (40, 120) -> pdfX = 50 + 400 - 40 = 410, pdfY = 80 + 120 = 200
  const r180 = mapVisualRectToPdfImage(rect, cropBox, 180);
  assert.deepEqual(r180, {
    x: 50 + 400 - 40,
    y: 80 + 120,
    width: 100,
    height: 60,
    rotateDegrees: 180,
  });

  // Rotation 270 CW: dispW=600, dispH=400 -> dx=60, dy=40, dw=150, dh=40
  // Anchor visual bottom-left (60, 80) -> pdfX = 50 + 400 - 80 = 370, pdfY = 80 + 600 - 60 = 620
  const r270 = mapVisualRectToPdfImage(rect, cropBox, 270);
  assert.deepEqual(r270, {
    x: 50 + 400 - 80,
    y: 80 + 600 - 60,
    width: 150,
    height: 40,
    rotateDegrees: 270,
  });
});

test('mapVisualRectToPdfText maps baseline and shrinks font cleanly to fit narrow boxes', () => {
  const box = { x: 20, y: 30, width: 500, height: 700 };
  const narrowRect = { xPct: 0.2, yPct: 0.2, wPct: 0.1, hPct: 0.1 }; // dw=50, dh=70
  const placed = mapVisualRectToPdfText(narrowRect, box, 90, (sz) => sz * 8);

  // Font size must shrink so width (8 * fontSize) <= 50 * 0.92 = 46 -> fontSize ~5.75 clamped to min 6
  assert.equal(placed.rotateDegrees, 90);
  assert.ok(placed.fontSize < 12);
  assert.ok(placed.x > box.x && placed.x < box.x + box.width);
  assert.ok(placed.y > box.y && placed.y < box.y + box.height);
});

test('clampStampRect and resizeStampRect keep stamps inside page bounds and preserve aspect ratio', () => {
  const clamped = clampStampRect({ xPct: 0.92, yPct: -0.1, wPct: 0.2, hPct: 0.1 });
  assert.ok(Math.abs(clamped.xPct - 0.8) < 1e-6);
  assert.equal(clamped.yPct, 0);

  const pageDims = getUprightPageDimensions({ x: 0, y: 0, width: 600, height: 800 }, 0);
  const pageAspect = pageDims.width / pageDims.height; // 0.75
  const resized = resizeStampRect(
    { xPct: 0.1, yPct: 0.1, wPct: 0.2, hPct: 0.075 },
    0.2,
    pageAspect,
    2.0 // signature 2:1 wide
  );
  // nextW = 0.4 -> upright stamp ratio check: (w * 600) / (h * 800) == 2.0
  const actualPixelRatio = (resized.wPct * 600) / (resized.hPct * 800);
  assert.ok(Math.abs(actualPixelRatio - 2.0) < 0.01);
});

test('shouldAutoRenderProtectPreview pauses auto-preview above 25 MB or 50 pages', () => {
  assert.equal(shouldAutoRenderProtectPreview(1024, 1), true);
  assert.equal(
    shouldAutoRenderProtectPreview(PROTECT_PREVIEW_MAX_BYTES, PROTECT_PREVIEW_MAX_PAGES),
    true
  );
  assert.equal(
    shouldAutoRenderProtectPreview(PROTECT_PREVIEW_MAX_BYTES + 1, 10),
    false
  );
  assert.equal(
    shouldAutoRenderProtectPreview(500 * 1024, PROTECT_PREVIEW_MAX_PAGES + 1),
    false
  );
});

test('fitStampToPage keeps the size on paper and the distance to the edges', () => {
  const a4 = { width: 600, height: 800 };
  const rect = { xPct: 0.7, yPct: 0.9, wPct: 0.3, hPct: 0.1 };
  const wide = fitStampToPage(rect, a4, { width: 800, height: 600 });
  assert.ok(Math.abs(wide.wPct * 800 - 180) < 1e-9 && Math.abs(wide.hPct * 600 - 80) < 1e-9);
  assert.ok(Math.abs(wide.xPct + wide.wPct - 1) < 1e-9 && Math.abs(wide.yPct + wide.hPct - 1) < 1e-9);
  const tiny = fitStampToPage(rect, a4, { width: 100, height: 800 });
  assert.ok(tiny.wPct <= 0.95 && Math.abs((tiny.wPct * 100) / (tiny.hPct * 800) - 180 / 80) < 1e-9);
});

test('putStampOnAllPages replaces its earlier copies and leaves other stamps alone', () => {
  const size = { width: 600, height: 800 };
  const stamp = (id: string, pageNumber: number): PlacedStamp => ({
    id, pageNumber, kind: 'text', label: id, xPct: 0.1, yPct: 0.1, wPct: 0.2, hPct: 0.05, colorHex: '#000000', aspectRatio: 4,
  });
  const once = putStampOnAllPages([stamp('a', 2), stamp('b', 1)], 'a', [size, size, size]);
  assert.deepEqual(once.map(({ pageNumber, label }) => label + pageNumber), ['a2', 'a1', 'a3', 'b1']);
  const moved = once.map((s) => (s.label === 'a' && s.pageNumber === 3 ? { ...s, xPct: 0.5 } : s));
  const again = putStampOnAllPages(moved, moved[2].id, [size, size, size]).filter(({ label }) => label === 'a');
  assert.equal(new Set(again.map(({ id }) => id)).size, 3);
  assert.ok(again.every(({ xPct }) => Math.abs(xPct - 0.5) < 1e-9));
});
