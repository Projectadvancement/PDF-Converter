import { t } from './i18n';

/** Thrown into a job that the person stopped, so that it ends at its next step. */
export class JobStopped extends Error {}

/** An error whose message was written for the person, not for programmers. */
export class AppError extends Error {}

export const outOfMemoryText = () =>
  t('This is too much for the memory of this device. Close other tabs and apps, use fewer or smaller files, or try on a computer.');

/** Browsers report files they cannot open, and full memory, in technical English. This says it plainly. */
export function describeBrowserError(err: unknown): string | undefined {
  if (!(err instanceof Error)) return undefined;
  if (['NotReadableError', 'NotFoundError'].includes(err.name)) {
    return t('This file could not be opened. It was changed or moved after you chose it, or it is too big for this browser. Choose it again.');
  }
  if (/allocat|out of memory|invalid (array|string|typed array) length/i.test(err.message)) {
    return outOfMemoryText();
  }
  return undefined;
}

/** What to tell the person about a failure. */
export const errorText = (err: unknown, fallback: string): string =>
  describeBrowserError(err) ??
  // Libraries report damaged files in programmer language.
  (err instanceof AppError ? err.message : `${fallback} ${t('The file may be damaged. Try opening it in another app and saving it again.')}`);
