import { useEffect, useRef } from 'react';
import { t } from './i18n';

export const TEXT_BOX = 'textarea, input:not([type=file], [type=checkbox], [type=radio], [type=range])';

/**
 * Pictures and files that were copied somewhere and pasted with Ctrl + V go to the file input with this id.
 * Without an id, they go to the page itself. Null switches it off.
 */
export function usePaste(inputId: string | null, onFiles: ((files: File[]) => void) | null) {
  const latest = useRef(onFiles);
  latest.current = onFiles;

  useEffect(() => {
    const onPaste = (event: ClipboardEvent) => {
      // Already taken by the drop box, which has just made room for the list.
      if (event.defaultPrevented || !latest.current) return;
      const input = inputId && document.getElementById(inputId);
      // Disabled also while a tool is busy, through the fieldset around it.
      if (inputId && (!input || input.matches(':disabled'))) return;
      if (document.querySelector('dialog[open], [aria-modal=true]')) return;
      if (event.target instanceof Element && event.target.closest(TEXT_BOX)) return;
      const files = Array.from(event.clipboardData?.files ?? []);
      if (files.length === 0) return;
      // Browsers call every copied picture "image.png". Word and Excel add such a picture to copied text.
      const isPicture = files.every((file) => file.name === 'image.png');
      if (isPicture && event.clipboardData!.types.includes('text/plain')) return;
      event.preventDefault();
      const time = new Date().toTimeString().slice(0, 8).replaceAll(':', '-');
      latest.current(
        isPicture
          ? files.map((file) => new File([file], `${t('Pasted picture {time}', { time })}.png`, { type: file.type }))
          : files
      );
    };
    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, [inputId]);
}
