import { AppError, FileError, errorText, outOfMemoryText } from './errorText';

/** A file that a tool could not use. `cause` is set when it is sure that this very file made the work fail. */
export interface Trouble {
  file: File;
  cause?: unknown;
}

export type Problem =
  | 'damaged-office'
  | 'damaged'
  | 'locked-office'
  | 'locked-pdf'
  | 'empty'
  | 'web-page'
  | 'scan'
  | 'old-office'
  | 'wrong-ending'
  | 'heic'
  | 'unreachable'
  | 'memory';

/** What is wrong with a file. `kind` is what the file really is inside, as a file name ending. */
export interface Finding {
  file: File;
  problem: Problem;
  kind: string;
}

/** The files behind an error. None if the files are fine, as when a watermark has no text yet. */
export function troublesOf(files: File[], err: unknown): Trouble[] {
  if (err instanceof FileError && err.troubles) return err.troubles;
  if (err instanceof AppError && !(err instanceof FileError)) return [];
  const message = errorText(err, '');
  const named = files.filter((file) => message.includes(file.name));
  if (named.length > 0) return named.map((file) => ({ file, cause: err }));
  return files.map((file) => ({ file, cause: files.length === 1 ? err : undefined }));
}

export const endingOf = (name: string) => /\.([^.]+)$/.exec(name.toLowerCase().trim())?.[1] ?? '';

/** Endings that Office gives to each kind of file. Templates and files with macros count too. */
const FITTING: Record<string, RegExp> = {
  pdf: /^pdf$/,
  docx: /^do[ct][xm]$/,
  xlsx: /^xl(s[xmb]|t[xm]|am)$/,
  pptx: /^p(pt|ps|ot)[xm]$/,
  doc: /^(doc|dot)$/,
  xls: /^xl[st]$/,
  ppt: /^(ppt|pps|pot)$/,
};
const OFFICE = /^(doc|dot|xl|pp|pot)/;

const latin1 = new TextDecoder('latin1');
const read = async (part: Blob) => latin1.decode(await part.arrayBuffer());

/** What a file really is, told by its first bytes and not by its name. */
async function kindOf(file: File): Promise<string> {
  const start = await read(file.slice(0, 4096));
  if (/^\s*(\xEF\xBB\xBF)?\s*<(!doctype html|html)/i.test(start)) return 'html';
  if (/^.{4}ftyp(hei[cxms]|hev[cx]|mif1|msf1)/s.test(start)) return 'heic';
  if (start.slice(0, 1024).includes('%PDF-')) return 'pdf';
  if (start.startsWith('PK')) {
    // The list of what is in a ZIP is at its end. A download that broke off has only its beginning.
    const names = start + (await read(file.slice(-100_000)));
    return /word\//.test(names) ? 'docx' : /xl\//.test(names) ? 'xlsx' : /ppt\//.test(names) ? 'pptx' : '';
  }
  if (start.startsWith('\xD0\xCF\x11\xE0')) {
    // shortcut: reads the first 8 KB of the list of parts, enough unless that list is itself scattered over the file.
    const header = new DataView(await file.slice(0, 512).arrayBuffer());
    if (header.byteLength < 512) return '';
    const listAt = (header.getUint32(48, true) + 1) * 2 ** header.getUint16(30, true);
    const parts = (await read(file.slice(listAt, listAt + 8192))).replaceAll('\0', '');
    if (parts.includes('EncryptedPackage')) return 'locked';
    if (parts.includes('WordDocument')) return 'doc';
    if (parts.includes('PowerPoint Document')) return 'ppt';
    if (/Workbook|Book/.test(parts)) return 'xls';
  }
  return '';
}

async function examine({ file, cause }: Trouble): Promise<Finding | undefined> {
  const ending = endingOf(file.name);
  const isOffice = OFFICE.test(ending);
  const found = (problem: Problem, kind = ending) => ({ file, problem, kind });

  if (cause && errorText(cause, '').includes(outOfMemoryText())) return found('memory');
  if (file.size === 0) return found('empty');
  let kind: string;
  try {
    kind = await kindOf(file);
  } catch {
    return found('unreachable');
  }
  if (cause instanceof FileError && cause.problem === 'scan') return found('scan');
  if (kind === 'locked' || (cause instanceof FileError && cause.problem === 'locked')) {
    return found(kind === 'pdf' || !isOffice ? 'locked-pdf' : 'locked-office');
  }
  if (kind === 'html' && !/^html?$/.test(ending)) return found('web-page');
  if (kind === 'heic') return found('heic');
  if (FITTING[kind] && !FITTING[kind].test(ending)) return found('wrong-ending', kind);
  if (kind === 'doc' || kind === 'ppt') return found('old-office');
  // Refused only for its kind: that is no damage.
  if (!cause) return undefined;
  return found(isOffice ? 'damaged-office' : 'damaged');
}

/** The first of these files that the tips can say something about. */
export async function findProblem(troubles: Trouble[]): Promise<Finding | undefined> {
  for (const trouble of troubles) {
    const finding = await examine(trouble);
    if (finding) return finding;
  }
  return undefined;
}
