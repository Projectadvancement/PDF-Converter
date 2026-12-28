import * as XLSX from 'xlsx';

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

// Reads a workbook so that sheetToDisplayedRows returns the text Excel shows in each cell.
export function readWorkbookForDisplay(data: ArrayBuffer, locale?: string): XLSX.WorkBook {
  const dateNF = getShortDateFormat(locale);
  const workbook = XLSX.read(data, { type: 'array', cellNF: true, cellStyles: true, dateNF });
  // Workbooks that count days from 1904 are 1462 days behind the usual count.
  const dayOffset = workbook.Workbook?.WBProps?.date1904 ? 1462 : 0;

  for (const sheet of Object.values(workbook.Sheets)) {
    for (const cell of Object.values(sheet) as XLSX.CellObject[]) {
      if (cell?.t === 'e') {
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
    throw new Error(
      `This sheet reaches as far as cell ${XLSX.utils.encode_cell(end)}, which is too large to turn into a PDF. If something was typed out there by accident, delete it and try again.`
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
