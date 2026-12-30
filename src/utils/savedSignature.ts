/** Kept only if the person asks for it, in this browser on this device. Nothing else the app opens is ever stored. */
const STORAGE_KEY = 'pdfconverter-signature';

export interface SavedSignature {
  pngBytes: Uint8Array;
  aspectRatio: number;
}

export const toPngUrl = (bytes: Uint8Array) =>
  `data:image/png;base64,${btoa(Array.from(bytes, (byte) => String.fromCharCode(byte)).join(''))}`;

/** False when the browser blocks storage or the picture is too big for it. */
export function saveSignature({ pngBytes, aspectRatio }: SavedSignature): boolean {
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify({ png: toPngUrl(pngBytes), aspectRatio }));
    return true;
  } catch {
    return false;
  }
}

export function loadSignature(): SavedSignature | null {
  try {
    const { png, aspectRatio } = JSON.parse(window.localStorage.getItem(STORAGE_KEY)!);
    const pngBytes = Uint8Array.from(atob(png.split(',')[1]), (char) => char.charCodeAt(0));
    return pngBytes.length > 0 && aspectRatio > 0 ? { pngBytes, aspectRatio } : null;
  } catch {
    // Nothing saved, storage blocked, or not readable: draw a new one.
    return null;
  }
}

export function forgetSignature() {
  try {
    window.localStorage.removeItem(STORAGE_KEY);
  } catch {
    // Blocked storage holds nothing to forget.
  }
}
