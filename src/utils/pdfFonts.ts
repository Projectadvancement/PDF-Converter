import boldUrl from '@expo-google-fonts/arimo/700Bold/Arimo_700Bold.ttf?url';
import regularUrl from '@expo-google-fonts/arimo/400Regular/Arimo_400Regular.ttf?url';
import monoUrl from '@expo-google-fonts/cousine/400Regular/Cousine_400Regular.ttf?url';
import fontkit from '@pdf-lib/fontkit';
import type { jsPDF } from 'jspdf';
import { type PDFDocument, type PDFFont, StandardFonts } from 'pdf-lib';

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
    throw new Error('Could not load the PDF font for this text. Check your connection and try again.');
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
