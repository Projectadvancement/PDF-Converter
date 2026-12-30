const STORAGE_KEY = 'pdfconverter-update-notice-off';

// Browsers can block storage. The notice then simply comes back the next time the app opens.
export function isUpdateNoticeOff(): boolean {
  try {
    return window.localStorage.getItem(STORAGE_KEY) === '1';
  } catch {
    return false;
  }
}

export function setUpdateNoticeOff(off: boolean) {
  try {
    if (off) window.localStorage.setItem(STORAGE_KEY, '1');
    else window.localStorage.removeItem(STORAGE_KEY);
  } catch {
    // See above.
  }
}
