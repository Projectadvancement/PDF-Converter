import React, { useId, useState } from 'react';
import { FileUp, Sparkles } from 'lucide-react';
import { usePaste } from '../utils/usePaste';
import { t } from '../utils/i18n';

interface DropZoneProps {
  accept: string;
  multiple?: boolean;
  title: string;
  subtitle: string;
  onFilesSelected: (files: File[]) => void;
  sampleLabel?: string;
  onUseSample?: () => void;
  disabled?: boolean;
}

export const DropZone: React.FC<DropZoneProps> = ({
  accept,
  multiple = false,
  title,
  subtitle,
  onFilesSelected,
  sampleLabel,
  onUseSample,
  disabled = false,
}) => {
  const inputId = useId();
  const [dragging, setDragging] = useState(false);
  usePaste(inputId, (list) => onFilesSelected(multiple ? list : [list[0]]));

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setDragging(false);
    if (disabled) return;
    const list = Array.from(e.dataTransfer.files);
    if (list.length > 0) {
      onFilesSelected(multiple ? list : [list[0]]);
    }
  };

  const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const list = e.target.files ? Array.from(e.target.files) : [];
    if (list.length > 0) {
      onFilesSelected(multiple ? list : [list[0]]);
    }
    e.target.value = '';
  };

  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        if (!disabled) setDragging(true);
      }}
      onDragLeave={() => setDragging(false)}
      onDrop={handleDrop}
      className={`rounded-xl border-2 border-dashed p-8 text-center transition-colors ${
        dragging
          ? 'border-rose-500 bg-rose-50/70 dark:border-rose-400 dark:bg-rose-950/30'
          : 'border-slate-300 bg-white hover:border-slate-400 dark:border-slate-700 dark:bg-[#131A26] dark:hover:border-slate-600'
      }`}
    >
      <div className="mx-auto flex h-14 w-14 items-center justify-center rounded-xl bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400">
        <FileUp className="h-7 w-7" aria-hidden="true" />
      </div>

      <h3 className="mt-4 text-lg font-bold text-slate-900 dark:text-white">{title}</h3>
      <p className="mt-1 text-sm text-slate-500 dark:text-slate-400">{subtitle}</p>

      <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
        <label
          htmlFor={inputId}
          className={`inline-flex cursor-pointer items-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white shadow-xs hover:bg-rose-700 transition-colors ${
            disabled ? 'pointer-events-none opacity-60' : ''
          }`}
        >
          <FileUp className="h-4 w-4" aria-hidden="true" />
          {multiple ? t('Select Files') : t('Select File')}
        </label>
        <input
          id={inputId}
          type="file"
          accept={accept}
          multiple={multiple}
          disabled={disabled}
          onChange={handleChange}
          className="sr-only"
        />

        {onUseSample && sampleLabel && (
          <button
            type="button"
            disabled={disabled}
            onClick={onUseSample}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-4 py-3 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors"
          >
            <Sparkles className="h-4 w-4 text-rose-600 dark:text-rose-400" aria-hidden="true" />
            {sampleLabel}
          </button>
        )}
      </div>

      {/* Phones have no Ctrl key. */}
      <p className="mt-4 hidden text-xs font-medium text-slate-500 dark:text-slate-400 sm:block">
        {accept.includes('image/')
          ? t('Or copy a picture or PDF and press Ctrl + V')
          : t('Or copy a PDF and press Ctrl + V')}
      </p>
      <p className="mt-4 text-xs text-slate-400 dark:text-slate-500">
        {t('100% local processing — your files never leave your computer')}
      </p>
    </div>
  );
};
