import type { PDFPageProxy } from 'pdfjs-dist';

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

/** Text of a page, including what was typed into form fields and text boxes on top of it. */
export async function getPageText(page: PDFPageProxy): Promise<PageTextItem[]> {
  const { items } = await page.getTextContent();
  const texts = items.filter((item): item is typeof item & PageTextItem => 'str' in item) as PageTextItem[];

  for (const annotation of await page.getAnnotations()) {
    const { subtype, fieldType, fieldValue, annotationFlags = 0, textContent, rect } = annotation;
    if (annotationFlags & (HIDDEN | NO_VIEW) || annotation.password || !rect) continue;
    const isTypedField = subtype === 'Widget' && (fieldType === 'Tx' || fieldType === 'Ch');
    if (!isTypedField && subtype !== 'FreeText') continue;

    const value = isTypedField ? [fieldValue].flat().join('\n') : (annotation.contentsObj?.str ?? '');
    const shown = (textContent as string[] | undefined)?.filter((line) => line.trim()) ?? [];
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
