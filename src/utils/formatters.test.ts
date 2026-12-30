import test from 'node:test';
import assert from 'node:assert/strict';
import {
  blocksToMarkdown,
  detectHasTransparentPixel,
  detectSourceFormat,
  emuToPdfPoints,
  formatConvertedImageFileName,
  formatFileSize,
  formatPageImageFileName,
  getAvailableTargets,
  getDefaultPreviewOpen,
  getDocumentTierProfile,
  getImageToPdfPlan,
  getPdfImageRenderScale,
  groupPdfTextItemsToLines,
  groupPdfTextItemsToTableRows,
  htmlToBlocks,
  limitRenderScale,
  normalizePreviewText,
  parseHexRgbColor,
  formatPageRanges,
  arrangePages,
  parsePageRanges,
  parseSpreadsheetCellValue,
  readTextFile,
  sanitizeWinAnsiText,
  turnTextUpright,
} from './formatters';

test('formatFileSize formats bytes, KB, and MB cleanly', () => {
  assert.equal(formatFileSize(0), '0 B');
  assert.equal(formatFileSize(512), '512 B');
  assert.equal(formatFileSize(1536), '1.5 KB');
  assert.equal(formatFileSize(2 * 1024 * 1024), '2.00 MB');
});

test('parsePageRanges parses single pages and ranges accurately', () => {
  assert.deepEqual(parsePageRanges('1-3, 5', 6), { pages: [1, 2, 3, 5] });
  assert.deepEqual(parsePageRanges('4, 2-3, 2', 5), { pages: [4, 2, 3] });
});

test('formatPageRanges keeps the order, and parsePageRanges reads it back the same', () => {
  for (const [pages, text] of [
    [[1, 2, 3, 5], '1-3, 5'],
    [[3, 1, 2, 10], '3, 1-2, 10'],
    [[4, 3, 2, 1], '4, 3, 2, 1'],
    [[], ''],
  ] as [number[], string][]) {
    assert.equal(formatPageRanges(pages), text);
    if (text) assert.deepEqual(parsePageRanges(text, 10), { pages });
  }
});

test('arrangePages leaves the pages that were not chosen where they are', () => {
  assert.deepEqual(arrangePages([3, 1, 2], 5), [3, 1, 2, 4, 5]);
  assert.deepEqual(arrangePages([5, 1], 5), [5, 2, 3, 4, 1]);
  assert.deepEqual(arrangePages([], 3), [1, 2, 3]);
});

test('parsePageRanges rejects invalid or out-of-bounds input', () => {
  const outOfRange = parsePageRanges('1-8', 5);
  assert.ok(outOfRange.error);
  assert.equal(outOfRange.pages.length, 0);

  const reversed = parsePageRanges('4-2', 5);
  assert.ok(reversed.error);

  const gibberish = parsePageRanges('abc', 5);
  assert.ok(gibberish.error);
});

test('groupPdfTextItemsToLines preserves lines and paragraph gaps via Y coordinates', () => {
  const lines = groupPdfTextItemsToLines([
    { str: 'World', x: 90, y: 700, height: 12, width: 30 },
    { str: 'Hello', x: 40, y: 700, height: 12, width: 30 },
    { str: 'Second line', x: 40, y: 684, height: 12, width: 60 },
    { str: 'New paragraph', x: 40, y: 640, height: 12, width: 80 },
  ]);

  assert.deepEqual(lines, ['Hello World', 'Second line', '', 'New paragraph']);
});

test('groupPdfTextItemsToLines returns empty array for blank/scanned pages', () => {
  assert.deepEqual(groupPdfTextItemsToLines([]), []);
  assert.deepEqual(
    groupPdfTextItemsToLines([{ str: '   ', x: 10, y: 10, height: 10, width: 5 }]),
    []
  );
});

test('detectSourceFormat and getAvailableTargets map supported types including PPTX, Excel, and CSV', () => {
  assert.equal(detectSourceFormat('report.PDF'), 'pdf');
  assert.equal(detectSourceFormat('deck.pptx'), 'pptx');
  assert.equal(detectSourceFormat('notes.markdown'), 'md');
  assert.equal(detectSourceFormat('photo.webp'), 'webp');
  assert.equal(detectSourceFormat('budget.xlsx'), 'xlsx');
  assert.equal(detectSourceFormat('legacy.xls'), 'xls');
  assert.equal(detectSourceFormat('export.csv'), 'csv');
  assert.equal(detectSourceFormat('archive.zip'), null);
  // Windows with Excel installed reports .csv files as old Excel files.
  assert.equal(detectSourceFormat('export.csv', 'application/vnd.ms-excel'), 'csv');
  assert.equal(detectSourceFormat('download', 'application/pdf'), 'pdf');

  assert.deepEqual(getAvailableTargets('pdf'), ['png', 'jpg', 'txt', 'md', 'docx', 'xlsx']);
  assert.deepEqual(getAvailableTargets('docx'), ['pdf', 'html', 'txt', 'md']);
  assert.deepEqual(getAvailableTargets('pptx'), ['pdf']);
  assert.deepEqual(getAvailableTargets('xlsx'), ['pdf']);
  assert.deepEqual(getAvailableTargets('xls'), ['pdf']);
  assert.deepEqual(getAvailableTargets('csv'), ['pdf']);
  assert.deepEqual(getAvailableTargets('png'), ['pdf', 'jpg']);
  assert.deepEqual(getAvailableTargets('jpg'), ['pdf', 'png']);
  assert.deepEqual(getAvailableTargets('webp'), ['pdf']);
});

test('htmlToBlocks and blocksToMarkdown convert structured HTML cleanly', () => {
  const blocks = htmlToBlocks(
    '<h1>Title</h1><p>Hello &amp; welcome.</p><ul><li>One</li><li>Two</li></ul>'
  );
  assert.equal(blocks.length, 4);
  assert.equal(
    blocksToMarkdown(blocks),
    '# Title\n\nHello & welcome.\n\n- One\n\n- Two'
  );
});

test('sanitizeWinAnsiText replaces curly quotes and dashes safely', () => {
  assert.equal(sanitizeWinAnsiText('“Hello” — world…'), '"Hello" -- world...');
});

test('getPdfImageRenderScale maps eco, standard, pro/strong, and ultra tiers', () => {
  assert.equal(getPdfImageRenderScale('eco'), 1.0);
  assert.equal(getPdfImageRenderScale('standard'), 1.75);
  assert.equal(getPdfImageRenderScale('pro'), 2.5);
  assert.equal(getPdfImageRenderScale('strong'), 2.5);
  assert.equal(getPdfImageRenderScale('ultra'), 3.0);
});

test('getDocumentTierProfile returns distinct scaling and fidelity profiles for all 4 tiers', () => {
  const eco = getDocumentTierProfile('eco');
  assert.equal(eco.scale, 1.0);
  assert.equal(eco.textFirst, true);
  assert.equal(eco.skipGraphics, true);
  assert.equal(eco.aggressiveCleanup, true);

  const std = getDocumentTierProfile();
  assert.equal(std.tier, 'standard');
  assert.equal(std.scale, 1.75);
  assert.equal(std.textFirst, false);
  assert.equal(std.skipGraphics, false);
  assert.equal(std.preserveFullFormatting, true);

  const pro = getDocumentTierProfile('pro');
  assert.equal(pro.scale, 2.5);
  assert.equal(pro.highPrecisionAssets, true);
  assert.equal(pro.preserveFullFormatting, true);

  const ultra = getDocumentTierProfile('ultra');
  assert.equal(ultra.scale, 3.0);
  assert.equal(ultra.highPrecisionAssets, true);
  assert.equal(ultra.canvasQuality, 1.0);
  assert.equal(ultra.useObjectStreams, false);
});

test('formatPageImageFileName formats single and multi-page image names cleanly', () => {
  assert.equal(formatPageImageFileName('report', 1, 1, 'jpg'), 'report.jpg');
  assert.equal(formatPageImageFileName('report', 2, 5, 'jpg'), 'report-page-002.jpg');
  assert.equal(formatPageImageFileName('slides', 12, 12, 'png'), 'slides-page-012.png');
});

test('formatConvertedImageFileName swaps extensions and deduplicates colliding names', () => {
  const used = new Set<string>();
  assert.equal(formatConvertedImageFileName('photo.png', 'jpg', used), 'photo.jpg');
  assert.equal(formatConvertedImageFileName('photo.webp', 'jpg', used), 'photo-2.jpg');
  assert.equal(formatConvertedImageFileName('banner.jpeg', 'png'), 'banner.png');
});

test('parseSpreadsheetCellValue converts numbers while preserving leading-zero codes', () => {
  assert.equal(parseSpreadsheetCellValue('42'), 42);
  assert.equal(parseSpreadsheetCellValue(' -19.5 '), -19.5);
  assert.equal(parseSpreadsheetCellValue('0.125'), 0.125);
  assert.equal(parseSpreadsheetCellValue('150.000'), '150.000');
  assert.equal(parseSpreadsheetCellValue('00412'), '00412');
  assert.equal(parseSpreadsheetCellValue('Revenue'), 'Revenue');
});

test('groupPdfTextItemsToTableRows groups coordinates into aligned rows and columns', () => {
  const rows = groupPdfTextItemsToTableRows([
    { str: 'Item', x: 50, y: 700, height: 11, width: 25 },
    { str: 'Qty', x: 220, y: 700, height: 11, width: 20 },
    { str: 'Total', x: 340, y: 700, height: 11, width: 30 },
    { str: 'Office', x: 50, y: 680, height: 11, width: 30 },
    { str: 'Paper', x: 84, y: 680, height: 11, width: 30 },
    { str: '12', x: 222, y: 680, height: 11, width: 14 },
    { str: '$48.00', x: 342, y: 680, height: 11, width: 36 },
    // Missing middle column should remain empty rather than shifting Total left
    { str: 'Stapler', x: 50, y: 660, height: 11, width: 36 },
    { str: '$15.00', x: 341, y: 660, height: 11, width: 36 },
  ]);

  assert.deepEqual(rows, [
    ['Item', 'Qty', 'Total'],
    ['Office Paper', 12, '$48.00'],
    ['Stapler', '', '$15.00'],
  ]);
});

test('numbers lined up at the right stay in one column, under headings that run across', () => {
  const at = (str: string, x: number, endX: number, y: number) => ({ str, x, y, height: 11, width: endX - x });
  const rows = groupPdfTextItemsToTableRows([
    at('Report', 50, 90, 740),
    at('Name', 50, 80, 720), at('Year', 150, 280, 720),
    at('Rice', 50, 75, 700), at('5', 214, 220, 700), at('1,250,000', 236, 280, 700),
    at('Tea', 50, 70, 680), at('98,000', 185, 220, 680), at('7', 274, 280, 680),
  ]);
  assert.deepEqual(rows, [['Report'], ['Name', 'Year'], ['Rice', 5, '1,250,000'], ['Tea', '98,000', 7]]);
});

test('PPTX OOXML helpers convert EMUs and parse hex RGB', () => {
  assert.equal(emuToPdfPoints(914400), 72);
  assert.equal(emuToPdfPoints(12192000), 960);

  const color = parseHexRgbColor('#FF8000');
  assert.ok(color);
  assert.equal(color.r, 1);
  assert.ok(Math.abs(color.g - 128 / 255) < 0.001);
  assert.equal(color.b, 0);
  assert.equal(parseHexRgbColor('invalid'), null);
});

test('getImageToPdfPlan scales upright dimensions and quality distinctly per Computer Performance tier', () => {
  // Large 4000x3000 phone photo (already upright via bitmap.width x bitmap.height)
  const eco = getImageToPdfPlan(4000, 3000, false, false, 'eco');
  assert.deepEqual(eco, {
    targetWidth: 1600,
    targetHeight: 1200,
    outputMime: 'image/jpeg',
    jpegQuality: 0.72,
  });

  const std = getImageToPdfPlan(4000, 3000, false, false, 'standard');
  assert.deepEqual(std, {
    targetWidth: 2200,
    targetHeight: 1650,
    outputMime: 'image/jpeg',
    jpegQuality: 0.88,
  });

  const pro = getImageToPdfPlan(4000, 3000, false, false, 'pro');
  assert.deepEqual(pro, {
    targetWidth: 3200,
    targetHeight: 2400,
    outputMime: 'image/jpeg',
    jpegQuality: 0.95,
  });

  const ultra = getImageToPdfPlan(4000, 3000, false, false, 'ultra');
  assert.deepEqual(ultra, {
    targetWidth: 4000,
    targetHeight: 3000,
    outputMime: 'image/jpeg',
    jpegQuality: 1.0,
  });

  // Transparent PNG keeps PNG in Standard/Pro/Ultra, flattens in Eco
  assert.equal(getImageToPdfPlan(1200, 800, true, true, 'eco').outputMime, 'image/jpeg');
  assert.equal(getImageToPdfPlan(1200, 800, true, true, 'standard').outputMime, 'image/png');
  assert.equal(getImageToPdfPlan(1200, 800, true, true, 'pro').outputMime, 'image/png');
  assert.equal(getImageToPdfPlan(1200, 800, true, false, 'ultra').outputMime, 'image/png');
});

test('detectHasTransparentPixel detects any alpha < 255', () => {
  assert.equal(
    detectHasTransparentPixel(new Uint8ClampedArray([255, 0, 0, 255, 0, 255, 0, 255])),
    false
  );
  assert.equal(
    detectHasTransparentPixel(new Uint8ClampedArray([255, 0, 0, 255, 0, 255, 0, 128])),
    true
  );
});

test('getDefaultPreviewOpen defaults open for PDFs and images, collapsed for text/office docs', () => {
  assert.equal(getDefaultPreviewOpen('application/pdf', 'out.pdf'), true);
  assert.equal(getDefaultPreviewOpen('image/png', 'page.png'), true);
  assert.equal(getDefaultPreviewOpen('image/jpeg', 'photo.jpg'), true);
  assert.equal(getDefaultPreviewOpen('application/zip', 'pages.zip', true, false), true);
  assert.equal(getDefaultPreviewOpen('image/png', 'p1.png', false, true), true);

  assert.equal(getDefaultPreviewOpen('text/plain', 'doc.txt'), false);
  assert.equal(getDefaultPreviewOpen('text/markdown', 'notes.md'), false);
  assert.equal(
    getDefaultPreviewOpen(
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'doc.docx'
    ),
    false
  );
  assert.equal(
    getDefaultPreviewOpen(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'sheet.xlsx'
    ),
    false
  );
});

test('normalizePreviewText trims and truncates cleanly', () => {
  assert.deepEqual(normalizePreviewText('  hello\r\nworld  ', 50), {
    text: 'hello\nworld',
    truncated: false,
  });
  assert.deepEqual(normalizePreviewText('abcdefghij', 5), {
    text: 'abcde',
    truncated: true,
  });
});

test('readTextFile reads UTF-8, UTF-16 and older Western text', async () => {
  const read = (bytes: number[] | Uint8Array) => readTextFile(new Blob([new Uint8Array(bytes)]));
  assert.equal(await read(new TextEncoder().encode('Hà Nội')), 'Hà Nội');
  assert.equal(await read([0xff, 0xfe, 0x48, 0x00, 0xe0, 0x00]), 'Hà');
  assert.equal(await read([0xfe, 0xff, 0x00, 0x48, 0x00, 0xe0]), 'Hà');
  assert.equal(await read([0x47, 0x72, 0xfc, 0xdf, 0x65]), 'Grüße');
  // One damaged byte does not change how the rest of a UTF-8 file is read.
  assert.equal(await read([...new TextEncoder().encode('Nội dung '), 0xff]), 'Nội dung \uFFFD');
});

test('turnTextUpright turns sideways pages so lines read left to right, top to bottom', () => {
  const pageBox = [0, 0, 600, 800];
  const item = (str: string, x: number, y: number) => ({ str, x, y, width: 50, height: 12 });
  const cases: [number[], [number, number], [number, number]][] = [
    [[0, 12], [100, 50], [120, 50]], // text runs up, the next line is to the right
    [[-12, 0], [500, 100], [500, 120]], // upside down, the next line is above
    [[0, -12], [500, 700], [480, 700]], // text runs down, the next line is to the left
  ];
  for (const [direction, first, second] of cases) {
    const { items } = turnTextUpright(
      [item('first', ...first), item('second', ...second)],
      [direction, direction],
      pageBox
    );
    assert.equal(items[0].x, items[1].x);
    assert.equal(items[0].y - items[1].y, 20);
    assert.ok(items.every(({ x, y }) => x >= 0 && y >= 0));
  }
  const upright = [item('as is', 100, 700)];
  assert.equal(turnTextUpright(upright, [[12, 0]], pageBox).items, upright);
});

test('limitRenderScale keeps normal pages as they are and huge pages drawable', () => {
  assert.equal(limitRenderScale(595, 842, 3), 3);
  const scale = limitRenderScale(6000, 9000, 3);
  assert.ok(6000 * scale * 9000 * scale <= 16384 ** 2 + 1);
  assert.ok(limitRenderScale(200, 14400, 3) * 14400 <= 32767.001);
});
