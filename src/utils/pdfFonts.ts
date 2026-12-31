import boldUrl from '@expo-google-fonts/arimo/700Bold/Arimo_700Bold.ttf?url';
import boldItalicUrl from '@expo-google-fonts/arimo/700Bold_Italic/Arimo_700Bold_Italic.ttf?url';
import regularUrl from '@expo-google-fonts/arimo/400Regular/Arimo_400Regular.ttf?url';
import italicUrl from '@expo-google-fonts/arimo/400Regular_Italic/Arimo_400Regular_Italic.ttf?url';
import carlitoUrl from '@expo-google-fonts/carlito/400Regular/Carlito_400Regular.ttf?url';
import carlitoBoldUrl from '@expo-google-fonts/carlito/700Bold/Carlito_700Bold.ttf?url';
import carlitoBoldItalicUrl from '@expo-google-fonts/carlito/700Bold_Italic/Carlito_700Bold_Italic.ttf?url';
import carlitoItalicUrl from '@expo-google-fonts/carlito/400Regular_Italic/Carlito_400Regular_Italic.ttf?url';
import gelasioUrl from '@expo-google-fonts/gelasio/400Regular/Gelasio_400Regular.ttf?url';
import gelasioBoldUrl from '@expo-google-fonts/gelasio/700Bold/Gelasio_700Bold.ttf?url';
import gelasioBoldItalicUrl from '@expo-google-fonts/gelasio/700Bold_Italic/Gelasio_700Bold_Italic.ttf?url';
import gelasioItalicUrl from '@expo-google-fonts/gelasio/400Regular_Italic/Gelasio_400Regular_Italic.ttf?url';
import monoUrl from '@expo-google-fonts/cousine/400Regular/Cousine_400Regular.ttf?url';
import tinosUrl from '@expo-google-fonts/tinos/400Regular/Tinos_400Regular.ttf?url';
import tinosBoldUrl from '@expo-google-fonts/tinos/700Bold/Tinos_700Bold.ttf?url';
import tinosBoldItalicUrl from '@expo-google-fonts/tinos/700Bold_Italic/Tinos_700Bold_Italic.ttf?url';
import tinosItalicUrl from '@expo-google-fonts/tinos/400Regular_Italic/Tinos_400Regular_Italic.ttf?url';
import fontkit from '@pdf-lib/fontkit';
import type { jsPDF } from 'jspdf';
import { type PDFDocument, type PDFFont, StandardFonts } from 'pdf-lib';
import { AppError } from './errorText';
import { t } from './i18n';

// Arimo and Cousine have the same letter widths as Helvetica and Courier, so layouts do not shift.
const FONTS = {
  regular: { standard: StandardFonts.Helvetica, unicodeUrl: regularUrl },
  bold: { standard: StandardFonts.HelveticaBold, unicodeUrl: boldUrl },
  mono: { standard: StandardFonts.Courier, unicodeUrl: monoUrl },
};

interface FontSubset {
  loca: { version?: number };
  _addGlyph(glyphId: number): number;
}

// fontkit 1.1.1 halves the glyph offsets of small subsets, which leaves letters blank on the page
// when a glyph has an odd byte length. Version 1 stores the offsets in full.
const fullOffsetFontkit = {
  create(bytes: Uint8Array) {
    const font = fontkit.create(bytes);
    // In Carlito (for Calibri) and Cousine, an empty letter at the very end of the file, such as the
    // space that does not break, makes fontkit fail. A normal space looks the same.
    const glyphForCodePoint = font.glyphForCodePoint.bind(font);
    font.glyphForCodePoint = (code) => {
      const glyph = glyphForCodePoint(code);
      try {
        return glyph.advanceWidth >= 0 ? glyph : glyphForCodePoint(0x20);
      } catch {
        return glyphForCodePoint(0x20);
      }
    };
    const createSubset = font.createSubset.bind(font);
    font.createSubset = () => {
      const subset = createSubset();
      const internals = subset as unknown as FontSubset;
      const addGlyph = internals._addGlyph.bind(subset);
      internals._addGlyph = (glyphId) => {
        internals.loca.version = 1;
        return addGlyph(glyphId);
      };
      return subset;
    };
    return font;
  },
};

async function loadFontBytes(url: string): Promise<Uint8Array> {
  const response = await fetch(url);
  if (!response.ok) {
    throw new AppError(t('Could not load the PDF font for this text. Check your connection and try again.'));
  }
  return new Uint8Array(await response.arrayBuffer());
}

export async function embedPdfFont(
  pdfDoc: PDFDocument,
  style: keyof typeof FONTS,
  unicode: boolean
): Promise<PDFFont> {
  const { standard, unicodeUrl } = FONTS[style];
  if (!unicode) return pdfDoc.embedFont(standard);
  pdfDoc.registerFontkit(fullOffsetFontkit);
  const font = await pdfDoc.embedFont(await loadFontBytes(unicodeUrl), { subset: true });

  // Line wrapping measures every growing line, and shaping it each time takes 20x longer.
  const measure = font.widthOfTextAtSize.bind(font);
  const charWidths = new Map<string, number>();
  font.widthOfTextAtSize = (text, size) => {
    let width = 0;
    for (const char of text) {
      let charWidth = charWidths.get(char);
      if (charWidth === undefined) {
        charWidth = measure(char, 1);
        charWidths.set(char, charWidth);
      }
      width += charWidth;
    }
    return width * size;
  };
  return font;
}

// Free fonts with the same letter widths as the usual Word and Google Docs fonts, so that lines and
// pages break in the same places. Order: regular, bold, italic, bold italic.
const LOOKALIKES = {
  arial: [regularUrl, boldUrl, italicUrl, boldItalicUrl],
  times: [tinosUrl, tinosBoldUrl, tinosItalicUrl, tinosBoldItalicUrl],
  calibri: [carlitoUrl, carlitoBoldUrl, carlitoItalicUrl, carlitoBoldItalicUrl],
  georgia: [gelasioUrl, gelasioBoldUrl, gelasioItalicUrl, gelasioBoldItalicUrl],
  courier: [monoUrl],
};
export type LookalikeFamily = keyof typeof LOOKALIKES;

export interface FontFace {
  regular?: Uint8Array;
  bold?: Uint8Array;
  italic?: Uint8Array;
  boldItalic?: Uint8Array;
}

/** A font for laying out text: sizes are in ems, one glyph is drawn per character. */
export interface TextFont {
  pdf: PDFFont;
  ascent: number;
  descent: number;
  lineGap: number;
  /** The font has no such style of its own, so it is drawn thicker or slanted. */
  fakeBold: boolean;
  fakeItalic: boolean;
  has(char: string): boolean;
  width(text: string): number;
}

interface FontFile {
  unitsPerEm: number;
  ascent: number;
  descent: number;
  lineGap: number;
  glyphForCodePoint(code: number): { advanceWidth: number };
  hasGlyphForCodePoint(code: number): boolean;
  layout(text: string): { glyphs: { advanceWidth: number }[] };
}

export async function embedTextFont(
  pdfDoc: PDFDocument,
  source: LookalikeFamily | FontFace,
  bold: boolean,
  italic: boolean
): Promise<TextFont> {
  let bytes: Uint8Array;
  let exactBold = bold;
  let exactItalic = italic;
  if (typeof source === 'string') {
    const urls = LOOKALIKES[source];
    const wanted = urls[(bold ? 1 : 0) + (italic ? 2 : 0)];
    if (!wanted) exactBold = exactItalic = false;
    bytes = await loadFontBytes(wanted ?? urls[0]);
  } else {
    const { regular, bold: heavy, italic: slanted, boldItalic } = source;
    const wanted = bold ? (italic ? boldItalic : heavy) : italic ? slanted : regular;
    const found = wanted ?? regular ?? heavy ?? slanted ?? boldItalic;
    if (!found) throw new Error('The document has no usable font file.');
    if (!wanted) exactBold = exactItalic = false;
    bytes = found;
  }
  pdfDoc.registerFontkit(fullOffsetFontkit);
  const pdf = await pdfDoc.embedFont(bytes, { subset: true });
  const file = (pdf as unknown as { embedder: { font: FontFile } }).embedder.font;
  // One glyph per character: joined letters would not have the widths that were measured.
  file.layout = (text) => ({ glyphs: [...text].map((c) => file.glyphForCodePoint(c.codePointAt(0)!)) });
  const widths = new Map<string, number>();
  return {
    pdf,
    ascent: file.ascent / file.unitsPerEm,
    descent: -file.descent / file.unitsPerEm,
    lineGap: file.lineGap / file.unitsPerEm,
    fakeBold: bold && !exactBold,
    fakeItalic: italic && !exactItalic,
    has: (char) => [...char].every((c) => file.hasGlyphForCodePoint(c.codePointAt(0)!)),
    width: (text) => {
      let total = 0;
      for (const char of text) {
        let width = widths.get(char);
        if (width === undefined) {
          width = file.glyphForCodePoint(char.codePointAt(0)!).advanceWidth / file.unitsPerEm;
          widths.set(char, width);
        }
        total += width;
      }
      return total;
    },
  };
}

/** Registers the Unicode font with jsPDF and returns the family name to use. */
export async function addUnicodeFontToJsPdf(doc: jsPDF): Promise<string> {
  const family = 'Arimo';
  for (const [style, url] of [
    ['normal', regularUrl],
    ['bold', boldUrl],
  ]) {
    const bytes = await loadFontBytes(url);
    let binary = '';
    for (let i = 0; i < bytes.length; i += 0x8000) {
      binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
    }
    const fileName = `${family}-${style}.ttf`;
    doc.addFileToVFS(fileName, binary);
    doc.addFont(fileName, family, style);
  }
  return family;
}
