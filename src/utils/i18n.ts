import { VIETNAMESE } from './vietnamese';

export type Phrase = keyof typeof VIETNAMESE;

export function prefersVietnamese(language: string | undefined): boolean {
  return /^vi(-|$)/i.test(language ?? '');
}

/** The app follows the browser's own language. Read once, when the page opens. */
export const isVietnamese = prefersVietnamese(globalThis.navigator?.language);

export function fillPhrase(text: string, values: Record<string, string | number>): string {
  return text.replace(/\{(\w+)\}/g, (whole, name: string) => String(values[name] ?? whole));
}

/** The app's own text in the reader's language: the English text itself, or its Vietnamese. */
export function t(phrase: Phrase, values: Record<string, string | number> = {}): string {
  return fillPhrase(isVietnamese ? VIETNAMESE[phrase] : phrase, values);
}
