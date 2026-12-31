import React, { useRef, useState } from 'react';
import { Check, Pencil } from 'lucide-react';
import { stripExtension } from '../utils/formatters';
import { t } from '../utils/i18n';

interface FileNameProps {
  name: string;
  /** Gets the name as it was typed. */
  onRename: (typed: string) => void;
  disabled?: boolean;
  /** Places the two parts. Without it, the pencil follows the name. */
  children?: (parts: { name: React.ReactNode; pencil: React.ReactNode; isRenaming: boolean }) => React.ReactNode;
}

/** The name of a file, with a pencil that turns it into a text box. The ending cannot be changed. */
export const FileName: React.FC<FileNameProps> = ({ name, onRename, disabled, children }) => {
  const [text, setText] = useState<string | null>(null);
  const escaped = useRef(false);
  const pencilRef = useRef<HTMLButtonElement | null>(null);
  const isRenaming = text !== null;

  const nameNode = isRenaming ? (
    <div className="flex min-w-0 max-w-md flex-1 items-center gap-1">
      <input
        type="text"
        autoFocus
        maxLength={150}
        value={text}
        aria-label={t('New name for {name}', { name })}
        onFocus={(e) => e.target.select()}
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          // Vietnamese typing also uses Enter, to finish a word.
          if (e.nativeEvent.isComposing) return;
          escaped.current = e.key === 'Escape';
          if (e.key !== 'Enter' && e.key !== 'Escape') return;
          // Or Enter would go on to press the pencil, which has the keyboard now.
          e.preventDefault();
          pencilRef.current?.focus();
        }}
        onBlur={() => {
          if (!escaped.current) onRename(text);
          escaped.current = false;
          setText(null);
        }}
        className="h-8 w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900"
      />
      <span className="shrink-0">{name.slice(stripExtension(name).length)}</span>
    </div>
  ) : (
    <div className="min-w-0 truncate">{name}</div>
  );

  const pencil = (
    <button
      type="button"
      ref={pencilRef}
      disabled={disabled}
      // Without this, pressing the check mark would leave the box first and then open it again.
      onMouseDown={(e) => isRenaming && e.preventDefault()}
      onClick={(e) => (isRenaming ? e.currentTarget.focus() : setText(stripExtension(name)))}
      aria-label={t(isRenaming ? 'Save the name' : 'Rename {name}', { name })}
      title={t(isRenaming ? 'Save the name' : 'Name the new file')}
      className="shrink-0 rounded-lg p-1.5 text-slate-400 hover:bg-indigo-50 hover:text-indigo-600 disabled:opacity-45 dark:hover:bg-indigo-950/60 dark:hover:text-indigo-400"
    >
      {isRenaming ? <Check className="h-4 w-4" aria-hidden="true" /> : <Pencil className="h-4 w-4" aria-hidden="true" />}
    </button>
  );

  if (children) return children({ name: nameNode, pencil, isRenaming });
  return (
    <div className="flex min-w-0 items-center gap-1">
      {nameNode}
      {pencil}
    </div>
  );
};
