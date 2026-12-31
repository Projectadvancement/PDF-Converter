import React, { useId, useRef, useState } from 'react';
import { Check, Eye, FileText, Pencil, Plus, Trash2 } from 'lucide-react';
import { formatFileSize, stripExtension } from '../utils/formatters';
import { usePaste } from '../utils/usePaste';
import { t } from '../utils/i18n';
import { FilePreview } from './FilePreview';

interface SelectedFilesProps {
  files: File[];
  subtitle: string;
  accept: string;
  pageCounts?: Map<File, number>;
  skippedNote: string;
  onAdd: (files: File[]) => void;
  onRemove: (index: number) => void;
  /** Gets the name as it was typed. */
  onRename: (index: number, typed: string) => void;
  onReset: () => void;
}

/** The chosen files of a tool that takes several at once. */
export const SelectedFiles: React.FC<SelectedFilesProps> = ({
  files,
  subtitle,
  accept,
  pageCounts,
  skippedNote,
  onAdd,
  onRemove,
  onRename,
  onReset,
}) => {
  const addMoreId = useId();
  usePaste(addMoreId, onAdd);
  const [previewed, setPreviewed] = useState<File | null>(null);
  // What is being typed. Leaving the box keeps it, Escape does not.
  const [renaming, setRenaming] = useState<{ file: File; text: string } | null>(null);
  const escaped = useRef(false);
  const pencils = useRef<(HTMLButtonElement | null)[]>([]);
  return (
    <>
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4 dark:border-slate-800">
        <div className="min-w-0">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            {files.length === 1 ? t('Selected File') : t('Selected {n} Files', { n: files.length })}
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">{subtitle}</p>
        </div>
        <div className="flex items-center gap-2">
          <label
            htmlFor={addMoreId}
            className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden="true" />
            {t('Add More Files')}
          </label>
          <input
            id={addMoreId}
            type="file"
            accept={accept}
            multiple
            className="sr-only"
            onChange={(e) => {
              const list = e.target.files ? Array.from(e.target.files) : [];
              if (list.length > 0) onAdd(list);
              e.target.value = '';
            }}
          />
          <button
            type="button"
            onClick={onReset}
            className="rounded-lg px-3 py-2 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800"
          >
            {files.length === 1 ? t('Change File') : t('Clear All')}
          </button>
        </div>
      </div>

      <ul className="mt-3 max-h-80 divide-y divide-slate-100 overflow-y-auto dark:divide-slate-800">
        {files.map((file, idx) => {
          const pages = pageCounts?.get(file);
          // On a phone the other buttons step aside, or the box would be too narrow to type in.
          const roomForBox = renaming?.file === file ? 'hidden sm:flex' : 'flex';
          return (
            <li key={idx} className="flex items-center justify-between gap-3 py-2.5">
              <div className="flex min-w-0 flex-1 items-center gap-3">
                <div className={`${roomForBox} h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-indigo-50 text-indigo-600 dark:bg-indigo-950/60 dark:text-indigo-400`}>
                  <FileText className="h-4 w-4" aria-hidden="true" />
                </div>
                <div className="min-w-0 flex-1">
                  {renaming?.file === file ? (
                    <div className="flex items-center gap-1 text-sm font-semibold text-slate-900 dark:text-white">
                      <input
                        type="text"
                        autoFocus
                        maxLength={150}
                        value={renaming.text}
                        aria-label={t('New name for {name}', { name: file.name })}
                        onFocus={(e) => e.target.select()}
                        onChange={(e) => setRenaming({ file, text: e.target.value })}
                        onKeyDown={(e) => {
                          // Vietnamese typing also uses Enter, to finish a word.
                          if (e.nativeEvent.isComposing) return;
                          escaped.current = e.key === 'Escape';
                          if (e.key !== 'Enter' && e.key !== 'Escape') return;
                          // Or Enter would go on to press the pencil, which has the keyboard now.
                          e.preventDefault();
                          pencils.current[idx]?.focus();
                        }}
                        onBlur={() => {
                          if (!escaped.current) onRename(idx, renaming.text);
                          escaped.current = false;
                          setRenaming(null);
                        }}
                        className="h-8 w-full min-w-0 max-w-sm rounded-md border border-slate-300 bg-white px-2 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900"
                      />
                      <span className="shrink-0">{file.name.slice(stripExtension(file.name).length)}</span>
                    </div>
                  ) : (
                    <div className="truncate text-sm font-semibold text-slate-900 dark:text-white">{file.name}</div>
                  )}
                  <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                    {formatFileSize(file.size)}
                    {pages !== undefined && ` · ${t(pages === 1 ? '{n} page' : '{n} pages', { n: pages })}`}
                  </div>
                </div>
              </div>
              <div className="flex shrink-0 items-center gap-1">
                <button
                  type="button"
                  ref={(button) => {
                    pencils.current[idx] = button;
                  }}
                  // Without this, pressing the check mark would leave the box first and then open it again.
                  onMouseDown={(e) => renaming?.file === file && e.preventDefault()}
                  onClick={(e) =>
                    renaming?.file === file
                      ? e.currentTarget.focus()
                      : setRenaming({ file, text: stripExtension(file.name) })
                  }
                  aria-label={t(renaming?.file === file ? 'Save the name' : 'Rename {name}', { name: file.name })}
                  title={t(renaming?.file === file ? 'Save the name' : 'Name the new file')}
                  className="rounded-lg p-1.5 text-slate-400 hover:bg-indigo-50 hover:text-indigo-600 dark:hover:bg-indigo-950/60 dark:hover:text-indigo-400"
                >
                  {renaming?.file === file ? (
                    <Check className="h-4 w-4" aria-hidden="true" />
                  ) : (
                    <Pencil className="h-4 w-4" aria-hidden="true" />
                  )}
                </button>
                <button
                  type="button"
                  onClick={() => setPreviewed(file)}
                  aria-label={t('Preview {name}', { name: file.name })}
                  title={t('Show Preview')}
                  className={`${roomForBox} rounded-lg p-1.5 text-slate-400 hover:bg-indigo-50 hover:text-indigo-600 dark:hover:bg-indigo-950/60 dark:hover:text-indigo-400`}
                >
                  <Eye className="h-4 w-4" aria-hidden="true" />
                </button>
                {files.length > 1 && (
                  <button
                    type="button"
                    onClick={() => onRemove(idx)}
                    aria-label={t('Remove {name}', { name: file.name })}
                    className={`${roomForBox} rounded-lg p-1.5 text-slate-400 hover:bg-rose-50 hover:text-rose-600 dark:hover:bg-rose-950/40 dark:hover:text-rose-400`}
                  >
                    <Trash2 className="h-4 w-4" />
                  </button>
                )}
              </div>
            </li>
          );
        })}
      </ul>
      {previewed && <FilePreview file={previewed} onClose={() => setPreviewed(null)} />}
      {skippedNote && (
        <p role="status" className="mt-2 break-words text-xs text-amber-700 dark:text-amber-300">
          {skippedNote}
        </p>
      )}
    </>
  );
};
