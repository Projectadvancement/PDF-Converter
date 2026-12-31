import React, { useEffect, useRef, useState } from 'react';
import { Loader2, Printer } from 'lucide-react';
import { describeBrowserError } from '../utils/errorText';
import { t } from '../utils/i18n';
import { mergePdfFiles } from '../utils/pdfEngine';

interface FinishedFile {
  blob: Blob;
  fileName: string;
}

/** Opens the computer's own print window with the finished PDF, or with all PDFs of a ZIP one after the other. */
export const PrintButton: React.FC<{ result: FinishedFile & { zippedFiles?: FinishedFile[] } }> = ({ result }) => {
  const [preparing, setPreparing] = useState(false);
  const [error, setError] = useState('');
  const frame = useRef<HTMLIFrameElement | null>(null);
  const finished = result.zippedFiles ?? [result];
  // The browser's own PDF viewer does the printing. Phones have none, and would download the file instead.
  const canPrint =
    navigator.pdfViewerEnabled && finished.every(({ fileName }) => fileName.toLowerCase().endsWith('.pdf'));

  const removeFrame = () => {
    if (!frame.current) return;
    URL.revokeObjectURL(frame.current.src);
    frame.current.remove();
    frame.current = null;
  };
  // Another result makes the prepared one out of date.
  const current = useRef(result);
  current.current = result;
  useEffect(() => {
    setPreparing(false);
    setError('');
    return removeFrame;
  }, [result]);

  const print = async () => {
    if (preparing) return;
    setPreparing(true);
    setError('');
    removeFrame();
    try {
      const { blob } =
        finished.length > 1
          ? await mergePdfFiles(finished.map((file) => new File([file.blob], file.fileName, { type: 'application/pdf' })))
          : finished[0];
      if (current.current !== result) return;
      const viewer = document.createElement('iframe');
      frame.current = viewer;
      viewer.title = t('Print');
      viewer.tabIndex = -1;
      viewer.setAttribute('aria-hidden', 'true');
      // Not display: none, because the viewer would then stay empty.
      viewer.style.cssText = 'position:fixed;width:0;height:0;border:0;visibility:hidden';
      viewer.onload = () => {
        setPreparing(false);
        viewer.contentWindow?.print();
      };
      viewer.src = URL.createObjectURL(new Blob([blob], { type: 'application/pdf' }));
      document.body.append(viewer);
    } catch (err) {
      setPreparing(false);
      setError(describeBrowserError(err) ?? t('This file could not be printed. Download it and print it from there.'));
    }
  };
  const latest = useRef(print);
  latest.current = print;

  useEffect(() => {
    if (!canPrint) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey || e.key.toLowerCase() !== 'p') return;
      if (document.querySelector('dialog[open], [aria-modal=true]')) return;
      // Or the browser would print this page of the app.
      e.preventDefault();
      if (!e.repeat) void latest.current();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [canPrint]);

  if (!canPrint) return null;
  const Icon = preparing ? Loader2 : Printer;
  return (
    <>
      <button
        type="button"
        onClick={() => void print()}
        disabled={preparing}
        title="Ctrl + P"
        aria-keyshortcuts="Control+P Meta+P"
        className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
      >
        <Icon className={`h-4 w-4 ${preparing ? 'animate-spin' : ''}`} aria-hidden="true" />
        {finished.length > 1 ? t('Print All {n}', { n: finished.length }) : t('Print')}
      </button>
      {error && (
        <p role="alert" className="w-full text-xs text-rose-700 dark:text-rose-300">
          {error}
        </p>
      )}
    </>
  );
};
