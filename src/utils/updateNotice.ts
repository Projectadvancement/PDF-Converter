export type NoticePlace = 'app' | 'website';

// The installed app and the website share one storage, so each needs its own name for this choice.
const STORAGE_KEYS: Record<NoticePlace, string> = {
  app: 'pdfconverter-update-notice-off',
  website: 'pdfconverter-update-notice-off-website',
};

// Browsers can block storage. The notice then simply comes back the next time the app opens.
export function isUpdateNoticeOff(place: NoticePlace): boolean {
  try {
    return window.localStorage.getItem(STORAGE_KEYS[place]) === '1';
  } catch {
    return false;
  }
}

export function setUpdateNoticeOff(place: NoticePlace, off: boolean) {
  try {
    if (off) window.localStorage.setItem(STORAGE_KEYS[place], '1');
    else window.localStorage.removeItem(STORAGE_KEYS[place]);
  } catch {
    // See above.
  }
}
