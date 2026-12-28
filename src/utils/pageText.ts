import type { PDFPageProxy } from 'pdfjs-dist';
import { OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';

export interface PageTextItem {
  str: string;
  transform: number[];
  width: number;
  height: number;
  dir?: string;
  fontName?: string;
  /** Set for text typed into a form field or text box: the whole box, as [left, bottom, right, top]. */
  box?: number[];
}

const HIDDEN = 2;
const NO_VIEW = 32;

/** Lines of text drawn by annotations, such as "Signed by ..." in a signature, by annotation id. */
async function readDrawnAnnotationText(page: PDFPageProxy): Promise<Map<string, string[]>> {
  const { fnArray, argsArray } = await page.getOperatorList();
  const texts = new Map<string, string[]>();
  let lines: string[] | null = null;
  let baseline = NaN;
  fnArray.forEach((fn, i) => {
    const args = argsArray[i];
    if (fn === OPS.beginAnnotation) {
      lines = [''];
      texts.set(args[0], lines);
    } else if (fn === OPS.endAnnotation) lines = null;
    if (!lines) return;
    if (
      fn === OPS.beginText ||
      fn === OPS.nextLine ||
      ((fn === OPS.moveText || fn === OPS.setLeadingMoveText) && args[1] !== 0) ||
      (fn === OPS.setTextMatrix && args[0][5] !== baseline)
    ) {
      lines.push('');
    }
    if (fn === OPS.setTextMatrix) baseline = args[0][5];
    if (fn !== OPS.showText) return;
    for (const glyph of args[0]) {
      // A big step between two letters is a space that was not written as one.
      const letter = typeof glyph === 'number' ? (glyph < -200 ? ' ' : '') : (glyph?.unicode ?? '');
      lines[lines.length - 1] += letter;
    }
  });
  return texts;
}

/**
 * Text of a page, including what was typed into form fields and text boxes on top of it, and
 * the words in signatures, stamps and buttons. A list shows choices nobody picked too; `allChoices` includes those.
 */
export async function getPageText(page: PDFPageProxy, allChoices = false): Promise<PageTextItem[]> {
  const { items } = await page.getTextContent();
  const texts = items.filter((item): item is typeof item & PageTextItem => 'str' in item) as PageTextItem[];

  const annotations = await page.getAnnotations();
  const isDrawn = (a: (typeof annotations)[number]) =>
    a.hasAppearance && (a.subtype === 'Stamp' || a.fieldType === 'Sig' || a.pushButton);
  const drawnText = annotations.some(isDrawn) ? await readDrawnAnnotationText(page) : null;

  for (const annotation of annotations) {
    const { subtype, fieldType, fieldValue, annotationFlags = 0, textContent, rect } = annotation;
    if (annotationFlags & (HIDDEN | NO_VIEW) || annotation.password || !rect) continue;
    const isTypedField = subtype === 'Widget' && (fieldType === 'Tx' || fieldType === 'Ch');
    const drawn = isDrawn(annotation) ? drawnText?.get(annotation.id) : undefined;
    if (!isTypedField && subtype !== 'FreeText' && !drawn) continue;

    const choices: { displayValue: string }[] =
      allChoices && fieldType === 'Ch' && !annotation.combo ? (annotation.options ?? []) : [];
    const picked = [...new Set([fieldValue, choices.map((choice) => choice.displayValue)].flat())];
    const value = isTypedField ? picked.join('\n') : (annotation.contentsObj?.str ?? '');
    const shown = (drawn ?? (textContent as string[] | undefined))?.filter((line) => line.trim()) ?? [];
    // Boxes for one letter each ("comb" fields) are drawn letter by letter, so use the stored value.
    const lines = (annotation.comb || shown.length === 0 ? value.split(/\r\n?|\n/) : shown).filter(
      (line: string) => line.trim()
    );
    if (lines.length === 0) continue;

    // The box as seen on a page that may be turned: its lower left corner, and which way is right and up.
    const [x1, y1, x2, y2] = rect as number[];
    const [startX, startY, rightX, rightY] = [
      [x1, y1, 1, 0],
      [x2, y1, 0, 1],
      [x2, y2, -1, 0],
      [x1, y2, 0, -1],
    ][(((page.rotate / 90) % 4) + 4) % 4];
    const [width, height] = rightX ? [x2 - x1, y2 - y1] : [y2 - y1, x2 - x1];
    const size =
      annotation.defaultAppearanceData?.fontSize || Math.min(12, (height * 0.7) / lines.length);
    const firstLine =
      lines.length > 1 || annotation.multiLine ? height - 2 - size : height / 2 - size * 0.35;

    lines.forEach((str: string, i: number) => {
      const up = firstLine - i * size * 1.15;
      texts.push({
        str,
        transform: [
          size * rightX,
          size * rightY,
          -size * rightY,
          size * rightX,
          startX + 2 * rightX - up * rightY,
          startY + 2 * rightY + up * rightX,
        ],
        width: Math.min(width, str.length * size * 0.5),
        height: size,
        box: [x1, y1, x2, y2],
      });
    });
  }
  return texts;
}
