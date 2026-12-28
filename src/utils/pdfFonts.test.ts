import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createRequire, registerHooks } from 'node:module';
import { fileURLToPath } from 'node:url';
import fontkit from '@pdf-lib/fontkit';
import { Document, HeadingLevel, Packer, Paragraph } from 'docx';
import * as XLSX from 'xlsx';
import { PDFDict, PDFDocument, PDFName, type PDFRawStream, decodePDFRawStream } from 'pdf-lib';
import { needsUnicodePdfFont, sanitizeUnicodePdfText, sanitizeWinAnsiText } from './formatters';

// Stand in for the two things Vite does for the app: `?url` imports and browser builds.
const require = createRequire(import.meta.url);
registerHooks({
  resolve(specifier, context, next) {
    if (specifier === 'mammoth') return next('mammoth/mammoth.browser.js', context);
    if (!specifier.endsWith('?url')) return next(specifier, context);
    return { url: `asset:${require.resolve(specifier.slice(0, -4))}`, shortCircuit: true };
  },
  load(url, context, next) {
    if (!url.startsWith('asset:')) return next(url, context);
    const file = url.slice('asset:'.length);
    const assetUrl = file.endsWith('.ttf')
      ? `data:font/ttf;base64,${readFileSync(file, 'base64')}`
      : `file://${file}`;
    return {
      format: 'module',
      source: `export default ${JSON.stringify(assetUrl)}`,
      shortCircuit: true,
    };
  },
});
// Node has no DOMParser of its own.
Object.assign(globalThis, { DOMParser: (await import('@xmldom/xmldom')).DOMParser });
const { convertFiles } = await import('./pdfEngine');
const { applyProtectStampsToPdf } = await import('./protectPdf');
const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');

const VIETNAMESE = 'Báo cáo tiếng Việt: Nguyễn Thị Hồng Phượng ở Đắk Lắk, đường Trần Hưng Đạo';
// Every Vietnamese letter, and the same text as macOS often writes it: base letters plus loose accents.
const ALPHABET = 'aàảãáạ ăằẳẵắặ âầẩẫấậ eèẻẽéẹ êềểễếệ iìỉĩíị oòỏõóọ ôồổỗốộ ơờởỡớợ uùủũúụ ưừửữứự yỳỷỹýỵ đ';
const LETTERS = `${ALPHABET} ${ALPHABET.toUpperCase()}`;
const LOOSE_ACCENTS = VIETNAMESE.normalize('NFD');

async function convertToPdf(content: BlobPart, name: string, format: 'docx' | 'md' | 'xlsx') {
  const { blob } = await convertFiles([new File([content], name)], format, 'pdf');
  return readPdf(blob);
}

async function readPdf(blob: Blob) {
  const pdf = await pdfjs.getDocument({ data: new Uint8Array(await blob.arrayBuffer()) }).promise;
  let text = '';
  for (let p = 1; p <= pdf.numPages; p++) {
    const { items } = await (await pdf.getPage(p)).getTextContent();
    text += ` ${items.map((item) => ('str' in item ? item.str : '')).join(' ')}`;
  }
  return {
    text: text.replace(/\s+/g, ' '),
    size: blob.size,
    shapes: await readEmbeddedShapes(await blob.arrayBuffer()),
  };
}

function openFont(bytes: Uint8Array) {
  return fontkit.create(bytes) as unknown as {
    numGlyphs: number;
    getGlyph(id: number): { path: { toSVG(): string } };
    glyphForCodePoint(code: number): { path: { toSVG(): string } };
    hasGlyphForCodePoint(code: number): boolean;
  };
}

/** Outlines of every letter stored in the PDF's own fonts, which is what a reader sees on the page. */
async function readEmbeddedShapes(pdfBytes: ArrayBuffer): Promise<Set<string>> {
  const shapes = new Set<string>();
  const { context } = await PDFDocument.load(pdfBytes);
  for (const [, object] of context.enumerateIndirectObjects()) {
    const file = object instanceof PDFDict && object.get(PDFName.of('FontFile2'));
    if (!file) continue;
    const font = openFont(decodePDFRawStream(context.lookup(file) as PDFRawStream).decode());
    for (let id = 0; id < font.numGlyphs; id++) shapes.add(font.getGlyph(id).path.toSVG());
  }
  return shapes;
}

function assertVietnameseIntact(
  { text, shapes }: { text: string; shapes: Set<string> },
  fontFile = 'arimo/400Regular/Arimo_400Regular.ttf'
) {
  const source = openFont(readFileSync(require.resolve(`@expo-google-fonts/${fontFile}`)));
  const undrawn = [...LETTERS].filter(
    (char) => !shapes.has(source.glyphForCodePoint(char.codePointAt(0)!).path.toSVG())
  );
  assert.equal(undrawn.join(''), '', 'letters that are in the text but not drawn on the page');
  assert.ok(text.includes(VIETNAMESE), text);
  assert.ok(text.includes(LETTERS), text);
  assert.equal(text.split(VIETNAMESE).length - 1, 2, 'loose accents are joined into the same letters');
  assert.ok(!text.includes('?'), text);
}

test('Word to PDF keeps Vietnamese text', async () => {
  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({ text: VIETNAMESE, heading: HeadingLevel.HEADING_1 }),
          new Paragraph(LETTERS),
          new Paragraph({ text: LOOSE_ACCENTS, bullet: { level: 0 } }),
        ],
      },
    ],
  });
  const pdf = await convertToPdf(await Packer.toArrayBuffer(doc), 'báo cáo.docx', 'docx');
  // A Word file that names no font uses Times New Roman.
  assertVietnameseIntact(pdf, 'tinos/400Regular/Tinos_400Regular.ttf');
});

test('Markdown to PDF keeps Vietnamese text, including in code blocks', async () => {
  const pdf = await convertToPdf(
    `# ${VIETNAMESE}\n\n${LETTERS}\n\n- ${LOOSE_ACCENTS}\n\n\`\`\`\n\tin("Việt Nam")\n\`\`\`\n`,
    'báo cáo.md',
    'md'
  );
  assertVietnameseIntact(pdf);
  assert.ok(pdf.text.includes('in("Việt Nam")'), pdf.text);
});

test('Excel to PDF keeps Vietnamese text and currency signs', async () => {
  const book = XLSX.utils.book_new();
  const rows = [
    ['Tên', 'Ghi chú'],
    [VIETNAMESE, '1.234.567 ₫'],
    [LETTERS, '€1,234.50'],
    [LOOSE_ACCENTS, '£5 ¥6'],
  ];
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), 'Doanh số');
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Tổng cộng']]), 'Tổng hợp');
  const pdf = await convertToPdf(
    XLSX.write(book, { type: 'array', bookType: 'xlsx' }),
    'báo cáo.xlsx',
    'xlsx'
  );
  assertVietnameseIntact(pdf);
  for (const part of ['báo cáo -- Doanh số', 'Tổng hợp', '1.234.567 ₫', '€1,234.50', '£5 ¥6']) {
    assert.ok(pdf.text.includes(part), `${part} in ${pdf.text}`);
  }
});

test('Protect text stamps keep Vietnamese text', async () => {
  const doc = await PDFDocument.create();
  doc.addPage([1200, 800]);
  const file = new File([new Uint8Array(await doc.save())], 'mẫu.pdf');
  const stamp = { kind: 'text' as const, label: 'Text', aspectRatio: 1, pageNumber: 1, xPct: 0.02, wPct: 0.95, hPct: 0.05, colorHex: '#0F172A' };
  const { blob } = await applyProtectStampsToPdf(
    file,
    [VIETNAMESE, LETTERS, LOOSE_ACCENTS].map((text, i) => ({ ...stamp, id: `${i}`, text, yPct: 0.1 + i * 0.1 }))
  );
  assertVietnameseIntact(await readPdf(blob), 'arimo/700Bold/Arimo_700Bold.ttf');
});

test('Western European documents keep the small built-in fonts', async () => {
  const { text, size } = await convertToPdf('Résumé: “naïve” café — déjà vu', 'note.md', 'md');
  assert.ok(text.includes('Résumé: "naïve" café -- déjà vu'), text);
  assert.ok(size < 5000, `${size} bytes`);
});

test('the bundled fonts have every character the Unicode sanitizer lets through', () => {
  for (const file of [
    'arimo/400Regular/Arimo_400Regular.ttf',
    'arimo/700Bold/Arimo_700Bold.ttf',
    'cousine/400Regular/Cousine_400Regular.ttf',
  ]) {
    const font = openFont(readFileSync(require.resolve(`@expo-google-fonts/${file}`)));
    const missing: string[] = [];
    for (let code = 0x20; code < 0xfffe; code++) {
      if (code >= 0xd800 && code <= 0xdfff) continue;
      const char = String.fromCharCode(code);
      if (sanitizeUnicodePdfText(char) === char && !font.hasGlyphForCodePoint(code)) {
        missing.push(code.toString(16));
      }
    }
    assert.deepEqual(missing, [], file);
  }
});

test('characters outside the bundled fonts still become question marks', () => {
  assert.equal(needsUnicodePdfFont('中文 שלום ไทย 😀'), false);
  assert.equal(sanitizeUnicodePdfText('Việt 中文 😀'), 'Việt ?? ?');
  assert.equal(sanitizeWinAnsiText('one\ntwo\tthree'), 'one two three');
});
