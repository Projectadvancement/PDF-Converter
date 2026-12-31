import type JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { AppError } from './errorText';
import { t } from './i18n';

// Excel's default short date follows the computer's region, so follow the browser's.
export function getShortDateFormat(locale?: string): string {
  return new Intl.DateTimeFormat(locale, {
    year: 'numeric',
    month: 'numeric',
    day: 'numeric',
    calendar: 'gregory',
    numberingSystem: 'latn',
    timeZone: 'UTC',
  })
    .formatToParts(Date.UTC(2001, 1, 3))
    .map(({ type, value }) => {
      if (type === 'year') return 'yyyy';
      if (type === 'month') return 'm'.repeat(value.length);
      if (type === 'day') return 'd'.repeat(value.length);
      return value.replace(/[^\s./-]/g, '');
    })
    .join('')
    .replace(/\W+$/, '');
}

/** Reads CSV as written, without guessing dates and numbers. */
export function readCsvForDisplay(text: string): XLSX.WorkBook {
  // The library takes a first cell such as "<a>" or "TABLE" for another kind of file. A line of its
  // own in front prevents that. Web pages and a "sep=;" line do need to come first.
  const asIs = /^\s*(?:sep=|<(?:[!?]|html|table))/i.test(text);
  const workbook = XLSX.read(asIs ? text : `x\n${text}`, { type: 'string', raw: true });
  if (!asIs) delete workbook.Sheets[workbook.SheetNames[0]].A1;
  return workbook;
}

/**
 * Whether this is a ZIP with parts that cannot be unpacked, as after a download that broke off. The spreadsheet
 * library would unpack such a part forever, which freezes the page. `zip` is null if the file could not be opened as one.
 */
export async function isDamagedZip(data: ArrayBuffer, zip: JSZip | null): Promise<boolean> {
  // Old .xls files are no ZIP, also when they are called .xlsx.
  if (!zip) return new TextDecoder('latin1').decode(data.slice(0, 2)) === 'PK';
  try {
    for (const part of Object.values(zip.files)) await part.async('uint8array');
    return false;
  } catch {
    return true;
  }
}

/** What a workbook holds that its cells do not show. */
export type DisplayWorkbook = XLSX.WorkBook & { emptyFormulas?: number; hasPictures?: boolean };

// Reads a workbook so that sheetToDisplayedRows returns the text Excel shows in each cell.
export function readWorkbookForDisplay(data: ArrayBuffer, locale?: string): DisplayWorkbook {
  const dateNF = getShortDateFormat(locale);
  const options = { type: 'array', cellNF: true, cellStyles: true, dateNF, sheetStubs: true, bookFiles: true } as const;
  const workbook: DisplayWorkbook & {
    keys?: string[];
    files?: Record<string, { content?: Uint8Array }>;
  } = XLSX.read(data, options);
  workbook.hasPictures = (workbook.keys ?? []).some(
    (path) =>
      /^\/?xl\/(media|charts)\/[^/]+$/.test(path) ||
      // Shapes and text boxes. The file can be left behind empty after they are deleted.
      (/^\/?xl\/drawings\/[^/]+\.xml$/.test(path) &&
        new TextDecoder().decode(workbook.files?.[path]?.content).includes(':sp>'))
  );
  delete workbook.files; // Only the names are needed, so free the memory.
  workbook.emptyFormulas = 0;
  // Workbooks that count days from 1904 are 1462 days behind the usual count.
  const dayOffset = workbook.Workbook?.WBProps?.date1904 ? 1462 : 0;

  for (const sheet of Object.values(workbook.Sheets)) {
    for (const [address, cell] of Object.entries(sheet) as [string, XLSX.CellObject][]) {
      if (cell?.t === 'z') {
        // Files made by other programs can hold formulas that were never worked out.
        if (cell.f) workbook.emptyFormulas += 1;
        delete sheet[address];
      } else if (cell?.t === 'e') {
        // sheet_to_json leaves error cells blank; Excel shows #N/A, #DIV/0! and so on.
        cell.t = 's';
        cell.v = cell.w;
      } else if (cell?.t === 'n' && cell.z === 'm/d/yy h:mm') {
        // dateNF covers only the built-in date format, not the built-in date and time format.
        cell.w = XLSX.utils.format_cell({
          t: 'n',
          v: (cell.v as number) + dayOffset,
          z: `${dateNF} h:mm`,
        });
      }
    }
  }
  return workbook;
}

/** Empties hidden rows and columns, which Excel does not print either. Returns whether any held text. */
export function removeHiddenRowsAndColumns(workbook: XLSX.WorkBook): boolean {
  let removed = false;
  for (const sheet of Object.values(workbook.Sheets)) {
    const rows = sheet['!rows'] ?? [];
    const columns = sheet['!cols'] ?? [];
    // Excel shows the text of merged cells as long as any of them is visible, so move it there.
    for (const { s, e } of sheet['!merges'] ?? []) {
      let { r, c } = s;
      while (r < e.r && rows[r]?.hidden) r++;
      while (c < e.c && columns[c]?.hidden) c++;
      const from = XLSX.utils.encode_cell(s);
      const to = XLSX.utils.encode_cell({ r, c });
      if (from === to || !sheet[from]) continue;
      sheet[to] = sheet[from];
      delete sheet[from];
    }
    for (const [address, cell] of Object.entries(sheet)) {
      if (address.startsWith('!')) continue;
      const { r, c } = XLSX.utils.decode_cell(address);
      if (!rows[r]?.hidden && !columns[c]?.hidden) continue;
      removed ||= String(cell.w ?? cell.v ?? '').trim() !== '';
      delete sheet[address];
    }
  }
  return removed;
}

export function sheetToDisplayedRows(sheet: XLSX.WorkSheet): string[][] {
  // A sheet's stated range can reach the last row and column because of one stray formatted cell,
  // which would mean walking billions of empty cells. So measure where the text really ends.
  const end = { r: 0, c: 0 };
  for (const [address, cell] of Object.entries(sheet)) {
    if (address.startsWith('!') || !String(cell.w ?? cell.v ?? '').trim()) continue;
    const { r, c } = XLSX.utils.decode_cell(address);
    end.r = Math.max(end.r, r);
    end.c = Math.max(end.c, c);
  }
  if ((end.r + 1) * (end.c + 1) > 20_000_000) {
    throw new AppError(
      t(
        'This sheet reaches as far as cell {cell}, which is too large to turn into a PDF. If something was typed out there by accident, delete it and try again.',
        { cell: XLSX.utils.encode_cell(end) }
      )
    );
  }
  const rows = XLSX.utils.sheet_to_json<string[]>(sheet, {
    range: { s: { r: 0, c: 0 }, e: end },
    header: 1,
    defval: '',
    blankrows: false,
    raw: false,
  });
  const columns = sheet['!cols'] ?? [];
  return columns.some((column) => column?.hidden)
    ? rows.map((row) => row.filter((_, c) => !columns[c]?.hidden))
    : rows;
}

/**
 * Splits columns that cannot share one page into parts that each fit, as Excel does when printing.
 * The first column is repeated in every part, unless it is wide, so rows can still be followed.
 */
export function splitColumns(widths: number[], available: number): number[][] {
  const repeated = widths[0] <= available / 4 ? [0] : [];
  const parts: number[][] = [[]];
  let used = 0;
  widths.forEach((width, column) => {
    if (used + width > available && used > 0) {
      parts.push([...repeated]);
      used = repeated.length ? widths[0] : 0;
    }
    parts[parts.length - 1].push(column);
    used += width;
  });
  return parts;
}
