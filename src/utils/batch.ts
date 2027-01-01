import { percentSaved } from './compressionPresets';
import { errorText, FileError } from './errorText';
import { type Trouble, troublesOf } from './fileTrouble';
import { uniqueFileName } from './formatters';
import { t } from './i18n';
import type { CompressionOutput, ConversionOutput } from './pdfEngine';
import { zipFiles } from './zipFiles';

/** One of several files, and what became of it. */
export interface BatchEntry {
  sourceName: string;
  output?: ConversionOutput | CompressionOutput;
  error?: string;
  troubles?: Trouble[];
}

const isPicture = (output: ConversionOutput) => output.mimeType.startsWith('image/');

/**
 * Does the same work on several files, one after the other, so that only one of them needs memory at a time.
 * A file that fails is listed with its reason and does not stop the others.
 */
export async function runBatch(
  files: File[],
  work: (file: File, onProgress: (pct: number, msg: string) => void) => Promise<ConversionOutput | CompressionOutput>,
  { zipName, zipPictures = true }: { zipName: string; zipPictures?: boolean },
  onProgress: (pct: number, msg: string) => void
): Promise<ConversionOutput | CompressionOutput> {
  const usedNames = new Set<string>();
  const entries: BatchEntry[] = [];
  for (const [at, file] of files.entries()) {
    const report = (pct: number, msg: string) =>
      onProgress(Math.round(((at + pct / 100) / files.length) * 97), `${t('File {n} of {total}', { n: at + 1, total: files.length })} · ${msg}`);
    report(0, file.name);
    try {
      const output = await work(file, report);
      entries.push({
        sourceName: file.name,
        output: isPicture(output) ? output : { ...output, fileName: uniqueFileName(output.fileName, usedNames) },
      });
    } catch (err) {
      const reason = errorText(err, t('This file could not be used.'));
      entries.push({ sourceName: file.name, error: reason, troubles: troublesOf([file], err) });
    }
  }

  const outputs = entries.flatMap(({ output }) => output ?? []);
  const failed = entries.filter(({ error }) => error);
  if (outputs.length === 0) {
    throw new FileError(
      failed.map(({ sourceName, error }) => (error!.includes(sourceName) ? error : `${sourceName}: ${error}`)).join('\n'),
      undefined,
      failed.flatMap(({ troubles }) => troubles!)
    );
  }

  if (outputs.every(isPicture)) {
    const pictures = entries.flatMap(({ output }, fileIndex) =>
      (output?.individualFiles ?? (output ? [{ ...output, pageNumber: 1 }] : [])).map(({ blob, fileName, mimeType, pageNumber }) => ({
        blob,
        fileName: uniqueFileName(fileName, usedNames),
        mimeType,
        pageNumber,
        fileIndex,
      }))
    );
    const zip = zipPictures && pictures.length > 1;
    return {
      blob: zip ? await zipFiles(pictures) : pictures[0].blob,
      fileName: zip ? zipName : pictures[0].fileName,
      mimeType: zip ? 'application/zip' : pictures[0].mimeType,
      isZip: zip,
      zippedFiles: zip ? pictures : undefined,
      individualFiles: zip ? undefined : pictures,
      batch: failed,
    };
  }

  if (outputs.length === 1) return { ...outputs[0], batch: entries };
  const zipped = {
    blob: await zipFiles(outputs),
    fileName: zipName,
    mimeType: 'application/zip',
    isZip: true,
    zippedFiles: outputs,
    batch: entries,
  };
  const compressed = outputs.filter((output): output is CompressionOutput => 'originalSize' in output);
  if (compressed.length < outputs.length) return zipped;
  const sum = (key: 'originalSize' | 'compressedSize' | 'savedBytes') => compressed.reduce((total, output) => total + output[key], 0);
  return {
    ...zipped,
    originalSize: sum('originalSize'),
    compressedSize: sum('compressedSize'),
    savedBytes: sum('savedBytes'),
    savedPercent: percentSaved(sum('savedBytes'), sum('originalSize')),
    limitMb: compressed[0].limitMb,
  };
}
