import React, { useId, useState } from 'react';
import { ArrowDown, ArrowUp, FileText, GripVertical, Layers, Plus, Trash2 } from 'lucide-react';
import { formatFileSize } from '../utils/formatters';
import { type ConversionOutput, getPdfPageCount, mergePdfFiles } from '../utils/pdfEngine';
import { createSamplePdf, createSecondSamplePdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { ResultCard } from './ResultCard';
import { StepHeader } from './StepHeader';
import { errorText } from '../utils/errorText';
import { t } from '../utils/i18n';

interface QueuedPdf {
  id: string;
  file: File;
  pageCount: number | null;
}

interface MergeToolProps {
  onBack: () => void;
}

export const MergeTool: React.FC<MergeToolProps> = ({ onBack }) => {
  const addMoreId = useId();
  const [items, setItems] = useState<QueuedPdf[]>([]);
  const [dragIndex, setDragIndex] = useState<number | null>(null);
  const [processing, setProcessing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [statusMsg, setStatusMsg] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [skippedNote, setSkippedNote] = useState('');
  const [result, setResult] = useState<ConversionOutput | null>(null);

  const addFiles = async (files: File[]) => {
    setError(null);
    setResult(null);
    const pdfs = files.filter(
      (f) => f.type === 'application/pdf' || f.name.toLowerCase().endsWith('.pdf')
    );
    if (pdfs.length === 0) {
      setError(t('Please select valid PDF (.pdf) files.'));
      return;
    }
    const skipped = files.filter((file) => !pdfs.includes(file)).map((file) => file.name);
    setSkippedNote(
      skipped.length > 0
        ? t(
            'Not added, because only PDF files can be merged: {names}. Convert can turn many other files into PDF first.',
            { names: skipped.join(', ') }
          )
        : ''
    );

    const newEntries: QueuedPdf[] = pdfs.map((file) => ({
      id: `${file.name}-${file.size}-${Math.random().toString(36).slice(2, 8)}`,
      file,
      pageCount: null,
    }));

    setItems((prev) => [...prev, ...newEntries]);

    // Read page counts lazily without blocking UI
    for (const entry of newEntries) {
      try {
        const count = await getPdfPageCount(entry.file);
        setItems((prev) =>
          prev.map((item) => (item.id === entry.id ? { ...item, pageCount: count } : item))
        );
      } catch {
        // Ignore preview page count error; merge will report if corrupt
      }
    }
  };

  const handleLoadSamples = async () => {
    const [f1, f2] = await Promise.all([
      createSamplePdf('Quarterly Operations Brief', 2),
      createSecondSamplePdf(),
    ]);
    await addFiles([f1, f2]);
  };

  const moveItem = (index: number, delta: -1 | 1) => {
    const target = index + delta;
    if (target < 0 || target >= items.length) return;
    setResult(null);
    setItems((prev) => {
      const next = [...prev];
      const [moved] = next.splice(index, 1);
      next.splice(target, 0, moved);
      return next;
    });
  };

  const removeItem = (id: string) => {
    setItems((prev) => prev.filter((item) => item.id !== id));
    setResult(null);
    setError(null);
  };

  const handleMerge = async () => {
    if (items.length < 2) {
      setError(t('Add at least 2 PDF files to merge them together.'));
      return;
    }
    setProcessing(true);
    setProgress(5);
    setStatusMsg(t('Starting merge...'));
    setError(null);
    setResult(null);

    try {
      const output = await mergePdfFiles(
        items.map((i) => i.file),
        (pct, msg) => {
          setProgress(pct);
          setStatusMsg(msg);
        }
      );
      setResult(output);
    } catch (err) {
      setError(errorText(err, t('Failed to merge PDF files.')));
    } finally {
      setProcessing(false);
    }
  };

  const handleReset = () => {
    setItems([]);
    setSkippedNote('');
    setResult(null);
    setError(null);
    setProgress(0);
    setStatusMsg('');
  };

  const currentStep: 1 | 2 | 3 = result ? 3 : items.length > 0 ? 2 : 1;

  return (
    <section className="mx-auto max-w-4xl px-4 py-8 sm:px-6">
      <StepHeader
        title={t('Merge PDF')}
        description={t('Combine multiple PDFs into one document. Reorder files using the arrows or drag rows.')}
        currentStep={currentStep}
        step2Label={t('Reorder & Merge')}
        onBack={onBack}
      />

      <div className="space-y-6">
        {items.length === 0 ? (
          <DropZone
            accept=".pdf,application/pdf"
            multiple
            title={t('Drop PDF files here')}
            subtitle={t('Select 2 or more PDF files to combine into a single document')}
            onFilesSelected={addFiles}
            sampleLabel={t('Try with 2 Sample PDFs')}
            onUseSample={handleLoadSamples}
          />
        ) : (
          <fieldset
            disabled={processing}
            className="min-w-0 rounded-xl border border-slate-200 bg-white p-6 dark:border-slate-800 dark:bg-[#131A26]"
          >
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4 dark:border-slate-800">
              <div>
                <h2 className="text-base font-bold text-slate-900 dark:text-white">
                  {t('Files to Merge ({n})', { n: items.length })}
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  {t('Top-to-bottom order determines page order in the merged PDF.')}
                </p>
              </div>

              <div className="flex items-center gap-2">
                <label
                  htmlFor={addMoreId}
                  className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  {t('Add More PDFs')}
                </label>
                <input
                  id={addMoreId}
                  type="file"
                  accept=".pdf,application/pdf"
                  multiple
                  className="sr-only"
                  onChange={(e) => {
                    const list = e.target.files ? Array.from(e.target.files) : [];
                    if (list.length > 0) void addFiles(list);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  onClick={handleReset}
                  className="rounded-lg px-3 py-2 text-xs font-medium text-slate-500 hover:bg-slate-100 hover:text-slate-800 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-slate-200 transition-colors"
                >
                  {t('Clear All')}
                </button>
              </div>
            </div>

            {skippedNote && (
              <p role="status" className="mt-3 break-words text-xs text-amber-700 dark:text-amber-300">
                {skippedNote}
              </p>
            )}

            <ul className="mt-4 divide-y divide-slate-100 dark:divide-slate-800">
              {items.map((item, idx) => (
                <li
                  key={item.id}
                  draggable={!processing}
                  onDragStart={() => setDragIndex(idx)}
                  onDragOver={(e) => {
                    if (dragIndex !== null) e.preventDefault();
                  }}
                  onDragEnd={() => setDragIndex(null)}
                  onDrop={() => {
                    if (dragIndex === null || dragIndex === idx) return;
                    setResult(null);
                    setItems((prev) => {
                      const next = [...prev];
                      const [moved] = next.splice(dragIndex, 1);
                      next.splice(idx, 0, moved);
                      return next;
                    });
                    setDragIndex(null);
                  }}
                  className="flex items-center justify-between gap-3 py-3"
                >
                  <div className="flex min-w-0 items-center gap-3">
                    <span
                      className="cursor-grab text-slate-400 dark:text-slate-500"
                      aria-hidden="true"
                    >
                      <GripVertical className="h-4 w-4" />
                    </span>
                    <span className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-rose-50 text-rose-600 dark:bg-rose-950/50 dark:text-rose-400">
                      <FileText className="h-4 w-4" aria-hidden="true" />
                    </span>
                    <div className="min-w-0">
                      <div className="truncate text-sm font-semibold text-slate-900 dark:text-white">
                        {item.file.name}
                      </div>
                      <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                        {formatFileSize(item.file.size)}
                        {item.pageCount !== null && (
                          <>
                            <span className="mx-1.5" aria-hidden="true">
                              ·
                            </span>
                            {t(item.pageCount === 1 ? '{n} page' : '{n} pages', { n: item.pageCount })}
                          </>
                        )}
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => moveItem(idx, -1)}
                      disabled={idx === 0 || processing}
                      aria-label={t('Move {name} up', { name: item.file.name })}
                      className="rounded-lg p-2 text-slate-500 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-30 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-white"
                    >
                      <ArrowUp className="h-4 w-4" />
                    </button>
                    <button
                      type="button"
                      onClick={() => moveItem(idx, 1)}
                      disabled={idx === items.length - 1 || processing}
                      aria-label={t('Move {name} down', { name: item.file.name })}
                      className="rounded-lg p-2 text-slate-500 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-30 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-white"
                    >
                      <ArrowDown className="h-4 w-4" />
                    </button>
                    <button
                      type="button"
                      onClick={() => removeItem(item.id)}
                      disabled={processing}
                      aria-label={t('Remove {name}', { name: item.file.name })}
                      className="rounded-lg p-2 text-slate-500 hover:bg-rose-50 hover:text-rose-600 disabled:opacity-30 dark:text-slate-400 dark:hover:bg-rose-950/40 dark:hover:text-rose-400"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  </div>
                </li>
              ))}
            </ul>

            <div className="mt-6 flex flex-wrap items-center justify-between gap-4 border-t border-slate-100 pt-5 dark:border-slate-800">
              <div className="text-xs text-slate-500 dark:text-slate-400">
                {items.length < 2
                  ? t('Add at least 1 more PDF file to enable merging.')
                  : t('Ready to combine {n} PDF files.', { n: items.length })}
              </div>
              <button
                type="button"
                onClick={handleMerge}
                disabled={items.length < 2 || processing}
                className="inline-flex items-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white hover:bg-rose-700 disabled:cursor-not-allowed disabled:opacity-50 transition-colors shadow-xs"
              >
                <Layers className="h-4 w-4" aria-hidden="true" />
                {t('Merge PDFs')}
              </button>
            </div>
          </fieldset>
        )}

        <ResultCard
          processing={processing}
          progress={progress}
          statusMessage={statusMsg}
          error={error}
          result={result}
          onReset={handleReset}
          enableRichPreview
        />
      </div>
    </section>
  );
};
