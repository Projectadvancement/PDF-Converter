import test from 'node:test';
import assert from 'node:assert/strict';
import {
  blocksToMarkdown,
  detectSourceFormat,
  formatFileSize,
  formatPageImageFileName,
  getAvailableTargets,
  getPdfImageRenderScale,
  groupPdfTextItemsToLines,
  htmlToBlocks,
  linesToMarkdown,
  parsePageRanges,
  sanitizeWinAnsiText,
} from './formatters';

test('formatFileSize formats bytes, KB, and MB cleanly', () => {
  assert.equal(formatFileSize(0), '0 B');
  assert.equal(formatFileSize(512), '512 B');
  assert.equal(formatFileSize(1536), '1.5 KB');
  assert.equal(formatFileSize(2 * 1024 * 1024), '2.00 MB');
});

test('parsePageRanges parses single pages and ranges accurately', () => {
  assert.deepEqual(parsePageRanges('1-3, 5', 6), { pages: [1, 2, 3, 5] });
  assert.deepEqual(parsePageRanges('4, 2-3, 2', 5), { pages: [2, 3, 4] });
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

test('linesToMarkdown promotes short isolated titles and bullets', () => {
  const md = linesToMarkdown([
    'Project Overview',
    '',
    'This is a complete sentence describing the project.',
    '• First item',
  ]);
  assert.equal(
    md,
    '# Project Overview\n\nThis is a complete sentence describing the project.\n- First item'
  );
});

test('detectSourceFormat and getAvailableTargets map supported types', () => {
  assert.equal(detectSourceFormat('report.PDF'), 'pdf');
  assert.equal(detectSourceFormat('notes.markdown'), 'md');
  assert.equal(detectSourceFormat('photo.webp'), 'webp');
  assert.equal(detectSourceFormat('archive.zip'), null);

  assert.deepEqual(getAvailableTargets('docx'), ['pdf', 'html', 'txt', 'md']);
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

test('getPdfImageRenderScale maps standard vs strong performance tiers', () => {
  assert.equal(getPdfImageRenderScale('standard'), 1.75);
  assert.equal(getPdfImageRenderScale('strong'), 2.5);
});

test('formatPageImageFileName formats single and multi-page image names cleanly', () => {
  assert.equal(formatPageImageFileName('report', 1, 1, 'jpg'), 'report.jpg');
  assert.equal(formatPageImageFileName('report', 2, 5, 'jpg'), 'report-page-002.jpg');
  assert.equal(formatPageImageFileName('slides', 12, 12, 'png'), 'slides-page-012.png');
});

