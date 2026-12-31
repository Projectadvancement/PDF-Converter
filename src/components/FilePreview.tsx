import React, { useEffect, useId, useRef, useState } from 'react';
import { Loader2, X } from 'lucide-react';
import { errorText } from '../utils/errorText';
import { detectSourceFormat, isImageFormat } from '../utils/formatters';
import { t } from '../utils/i18n';
import { type ConversionOutput, convertFiles } from '../utils/pdfEngine';
import { JobStopped } from '../utils/errorText';
import { ConvertResultPreview } from './ConvertResultPreview';

/** Longer text files would freeze the page for seconds, only for a quick look. */
const MAX_TEXT_BYTES = 300_000;

interface FilePreviewProps {
  /** A file whose format is known. */
  file: File;
  /** The page to open first, and how far pages were turned in the tool. */
  startPage?: number;
  rotations?: Record<number, number>;
  onClose: () => void;
}

/** A window that shows what is in a chosen file, before anything is done with it. */
export const FilePreview: React.FC<FilePreviewProps> = ({ file, startPage, rotations, onClose }) => {
  const titleId = useId();
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [shown, setShown] = useState<ConversionOutput | null>(null);
  const [error, setError] = useState('');
  const [zoom, setZoom] = useState(100);
  const format = detectSourceFormat(file.name, file.type)!;
  const isCut = file.size > MAX_TEXT_BYTES && ['csv', 'txt', 'md'].includes(format);

  useEffect(() => {
    if (!dialogRef.current?.open) dialogRef.current?.showModal();
    let cancelled = false;
    // PDFs and pictures show as they are. The app's own PDF of any other file shows its pages.
    const prepared =
      format === 'pdf' || isImageFormat(format)
        ? Promise.resolve({ blob: file, fileName: file.name, mimeType: format === 'pdf' ? 'application/pdf' : `image/${format}` })
        : convertFiles([isCut ? new File([file.slice(0, MAX_TEXT_BYTES)], file.name) : file], format, 'pdf', {}, () => {
            // Closed before it was ready.
            if (cancelled) throw new JobStopped();
          });
    prepared
      .then((output) => !cancelled && setShown(output))
      .catch((err) => !cancelled && setError(errorText(err, t('Unable to generate preview.'))));
    return () => {
      cancelled = true;
    };
  }, [file]);

  // Closing goes through the dialog, which then puts the keyboard back on the eye button.
  const close = () => dialogRef.current?.close();

  return (
    <dialog
      ref={dialogRef}
      aria-labelledby={titleId}
      data-testid="file-preview"
      onClose={onClose}
      // Not on click: that also fires when someone drags the slider and lets go outside the window.
      onMouseDown={(e) => e.target === e.currentTarget && close()}
      className="group m-auto max-h-[calc(100dvh-1.5rem)] flex-col open:flex w-[calc(100%-1.5rem)] max-w-3xl rounded-xl border border-slate-200 bg-white text-slate-900 shadow-xl backdrop:bg-slate-950/60 dark:border-slate-800 dark:bg-slate-900 dark:text-white"
    >
      <div className="flex min-h-0 flex-col p-4 sm:p-5">
        <div className="flex items-center gap-3">
          <h2 id={titleId} className="min-w-0 flex-1 truncate text-base font-bold" title={file.name}>
            {file.name}
          </h2>
          <div className="hidden shrink-0 items-center gap-2 group-has-[canvas,img]:flex">
            <input
              type="range"
              min={50}
              max={200}
              value={zoom}
              onChange={(e) => setZoom(Number(e.target.value))}
              aria-label={t('Zoom')}
              className="h-2 w-16 sm:w-[90px] cursor-pointer accent-rose-600"
            />
            <button
              type="button"
              onClick={() => setZoom(100)}
              aria-label={`${zoom}%, ${t('Reset zoom to fit width')}`}
              title={t('Reset zoom to fit width')}
              className="w-10 rounded-md text-right text-xs font-semibold text-slate-600 tabular-nums hover:text-rose-600 dark:text-slate-300 dark:hover:text-rose-400"
            >
              {zoom}%
            </button>
          </div>
          <button
            type="button"
            onClick={close}
            aria-label={t('Close')}
            className="shrink-0 rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
        {shown ? (
          <>
            {isCut && (
              <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">
                {t('This file is long, so only its beginning is shown here.')}
              </p>
            )}
            <ConvertResultPreview result={shown} zoom={zoom / 100} startPage={startPage} rotations={rotations} />
          </>
        ) : (
          <p
            role={error ? 'alert' : 'status'}
            className={`flex min-h-40 items-center justify-center gap-1.5 text-center text-sm ${
              error ? 'text-rose-600 dark:text-rose-400' : 'text-slate-500 dark:text-slate-400'
            }`}
          >
            {!error && <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />}
            {error || t('Loading document preview...')}
          </p>
        )}
      </div>
    </dialog>
  );
};
