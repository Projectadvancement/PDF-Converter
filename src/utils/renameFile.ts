import { stripExtension, uniqueFileName } from './formatters';
import type { ConversionOutput } from './pdfEngine';
import { zipFiles } from './zipFiles';

const renamed = new WeakSet<File>();
const typedNames = new Set<string>();

/** Results of a file that was named by hand get exactly that name, without "-compressed" and the like. */
export const isRenamed = (file: File) => renamed.has(file);

/** A typed name, made fit for a file. The ending stays. Undefined if nothing usable was typed. */
export function cleanName(oldName: string, typed: string): string | undefined {
  const base = stripExtension(oldName);
  const ending = oldName.slice(base.length);
  let name = typed;
  if (ending && name.toLowerCase().endsWith(ending.toLowerCase())) name = name.slice(0, -ending.length);
  // Windows refuses these in file names, and drops dots and spaces at the end.
  name = name.replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 150).replace(/[. ]+$/, '');
  if (!name || name === base) return undefined;
  typedNames.add(name);
  return name + ending;
}

/** The same file under a typed name. Undefined if nothing usable was typed. */
export function renameFile(file: File, typed: string): File | undefined {
  const name = cleanName(file.name, typed);
  if (!name) return undefined;
  const result = new File([file], name, { type: file.type, lastModified: file.lastModified });
  renamed.add(result);
  return result;
}

/** A finished PDF as a file for another tool, where a typed name still counts as typed. */
export function resultToFile({ blob, fileName }: { blob: Blob; fileName: string }): File {
  const file = new File([blob], fileName, { type: 'application/pdf' });
  if (typedNames.has(stripExtension(fileName))) renamed.add(file);
  return file;
}

/**
 * Gives a finished result the new name of its file, so that the work need not be done again.
 * Undefined if it cannot be told which part of the result came from that file.
 */
export async function renameResult(
  result: ConversionOutput,
  files: File[],
  index: number,
  newName: string
): Promise<ConversionOutput | undefined> {
  const oldBase = stripExtension(files[index].name);
  const newBase = stripExtension(newName);
  const swap = (name: string) =>
    name.startsWith(oldBase) ? newBase + name.slice(oldBase.length).replace(/^-(compressed|images|extracted|split-pages)(?=\.)/, '') : name;

  if (files.length > 1 && result.batch?.length === files.length) {
    const used = new Set(result.batch.flatMap(({ output }, i) => (output && i !== index ? output.fileName.toLowerCase() : [])));
    const batch = result.batch.map((entry, i) =>
      i !== index
        ? entry
        : {
            ...entry,
            sourceName: newName,
            output: entry.output && { ...entry.output, fileName: uniqueFileName(swap(entry.output.fileName), used) },
          }
    );
    const outputs = batch.flatMap(({ output }) => output ?? []);
    if (!result.isZip) return { ...result, fileName: outputs[0].fileName, batch };
    return { ...result, blob: await zipFiles(outputs), zippedFiles: outputs, batch };
  }

  const pictures = result.individualFiles ?? result.zippedFiles;
  if (files.length > 1 && pictures) {
    const isFromFile = ({ fileIndex }: { fileIndex?: number }) => fileIndex === index;
    const used = new Set(pictures.flatMap((picture) => (isFromFile(picture) ? [] : picture.fileName.toLowerCase())));
    const next = pictures.map((picture) =>
      isFromFile(picture) ? { ...picture, fileName: uniqueFileName(swap(picture.fileName), used) } : picture
    );
    // The batch only lists the files that failed.
    const batch = pictures.some(isFromFile)
      ? result.batch
      : result.batch?.map((entry) => (entry.sourceName === files[index].name ? { ...entry, sourceName: newName } : entry));
    if (!result.isZip) return { ...result, fileName: next[0].fileName, individualFiles: next as typeof result.individualFiles, batch };
    // Only a ZIP of photos is named after the first of them.
    const fileName = index === 0 && !result.batch ? swap(result.fileName) : result.fileName;
    return { ...result, fileName, blob: await zipFiles(next), zippedFiles: next, batch };
  }

  if (files.length > 1) {
    // Several pictures in one PDF, which is named after the first of them.
    if (result.batch || result.mimeType !== 'application/pdf') return undefined;
    return index === 0 ? { ...result, fileName: swap(result.fileName) } : result;
  }

  const swapAll = <T extends { fileName: string }>(list?: T[]) => list?.map((item) => ({ ...item, fileName: swap(item.fileName) }));
  // Split lists the PDFs of its ZIP in both places.
  const batch = result.batch?.map((entry) => ({
    ...entry,
    sourceName: newName,
    output: entry.output && { ...entry.output, fileName: swap(entry.output.fileName) },
  }));
  const zippedFiles = batch?.flatMap(({ output }) => output ?? []) ?? swapAll(result.zippedFiles);
  return {
    ...result,
    fileName: swap(result.fileName),
    blob: result.isZip && zippedFiles ? await zipFiles(zippedFiles) : result.blob,
    zippedFiles,
    individualFiles: swapAll(result.individualFiles),
    batch,
  };
}
