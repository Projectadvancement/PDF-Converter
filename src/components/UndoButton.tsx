import React, { useEffect, useRef } from 'react';
import { Undo2 } from 'lucide-react';
import { t } from '../utils/i18n';
import { TEXT_BOX } from '../utils/usePaste';

interface UndoButtonProps {
  onUndo: () => void;
  disabled: boolean;
}

/** Undo by button, and with Ctrl + Z for as long as the button is on the page. */
export const UndoButton: React.FC<UndoButtonProps> = ({ onUndo, disabled }) => {
  const latest = useRef<(() => void) | null>(null);
  latest.current = disabled ? null : onUndo;
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey || e.key.toLowerCase() !== 'z') return;
      // In a text box, the browser takes back the typing itself.
      if (e.target instanceof Element && e.target.closest(TEXT_BOX)) return;
      if (document.querySelector('dialog[open], [aria-modal=true]')) return;
      e.preventDefault();
      latest.current?.();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  return (
    <button
      type="button"
      onClick={onUndo}
      disabled={disabled}
      title="Ctrl + Z"
      aria-keyshortcuts="Control+Z Meta+Z"
      className="inline-flex shrink-0 items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
    >
      <Undo2 className="h-3.5 w-3.5" aria-hidden="true" />
      {t('Undo')}
    </button>
  );
};
