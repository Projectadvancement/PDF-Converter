import React, { useEffect, useId, useRef, useState } from 'react';
import { ArrowDown, ArrowUp, Eye, FileText, GripVertical, Layers, Plus, Trash2 } from 'lucide-react';
import { detectSourceFormat, FORMAT_META, formatFileSize, MERGEABLE, stripExtension } from '../utils/formatters';
import { type ConversionOutput, convertFiles, mergePdfFiles, readPdfCover } from '../utils/pdfEngine';
import { createSamplePdf, createSecondSamplePdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { FileName } from './FileName';
import { FilePreview } from './FilePreview';
import { FileTips } from './FileTips';
import { ResultCard } from './ResultCard';
import { StepHeader } from './StepHeader';
import { UndoButton } from './UndoButton';
import { errorText } from '../utils/errorText';
import { type Trouble, troublesOf } from '../utils/fileTrouble';
import { useError } from '../utils/useError';
import { useJob } from '../utils/useJob';
import { useUndo } from '../utils/useUndo';
import { cleanName } from '../utils/renameFile';
import { usePaste } from '../utils/usePaste';
import { t } from '../utils/i18n';

interface QueuedFile {
  id: string;
  file: File;
}

/** What the app found out about a file. Kept apart from the list, so that it is still there after Undo. */
interface FileDetails {
  /** The file itself, or the PDF made from a photo or Word file. Missing while that is being made. */
  pdf?: File;
  pageCount?: number;
  picture?: string;
  note?: string;
}

const ACCEPT = MERGEABLE.map((format) => FORMAT_META[format].accept).join(',');

interface MergeToolProps {
  /** Finished PDFs passed on by another tool. */
  initialFiles?: File[];
  onBack: () => void;
}

export const MergeTool: React.FC<MergeToolProps> = ({ initialFiles, onBack }) => {
  const addMoreId = useId();
  const {
    list: queue,
    canUndo,
    change: changeQueue,
    changeAll: changeQueueAndSteps,
    reset: resetQueue,
    undo,
  } = useUndo<QueuedFile>();
  const [details, setDetails] = useState<Record<string, FileDetails>>({});
  const items = queue.map((item) => ({ ...item, ...details[item.id] }));
  const [dragIndex, setDragIndex] = useState<number | null>(null);
  const [error, setError, troubles, addError] = useError();
  const { processing, progress, statusMsg, run, cancel } = useJob(setError, items.map(({ file }) => file));
  const [skippedNote, setSkippedNote] = useState('');
  const [skippedTroubles, setSkippedTroubles] = useState<Trouble[]>([]);
  const [result, setResult] = useState<ConversionOutput | null>(null);
  const [previewed, setPreviewed] = useState<File | null>(null);
  const [typedName, setTypedName] = useState<string>();

  const addFiles = async (files: File[]) => {
    setError(null);
    setResult(null);
    const usable = files.filter((file) => {
      const format = detectSourceFormat(file.name, file.type);
      return format && MERGEABLE.includes(format);
    });
    if (usable.length === 0) {
      setError(t('Please choose PDF, Word (.docx) or picture files (PNG, JPG, WebP).'), files.map((file) => ({ file })));
      return;
    }
    const skipped = files.filter((file) => !usable.includes(file));
    setSkippedTroubles(skipped.map((file) => ({ file })));
    setSkippedNote(
      skipped.length > 0
        ? t(
            'Not added, because only PDF, Word (.docx) and picture files can be merged: {names}. Convert can turn many other files into PDF first.',
            { names: skipped.map(({ name }) => name).join(', ') }
          )
        : ''
    );

    const newEntries = usable.map((file) => ({
      id: `${file.name}-${file.size}-${Math.random().toString(36).slice(2, 8)}`,
      file,
      pdf: detectSourceFormat(file.name, file.type) === 'pdf' ? file : undefined,
    }));
    const update = (id: string, found: FileDetails) =>
      setDetails((prev) => ({ ...prev, [id]: { ...prev[id], ...found } }));

    for (const { id, pdf } of newEntries) update(id, { pdf });
    const added = newEntries.map(({ id, file }) => ({ id, file }));
    // The first files are the start, not a step: Undo must not empty the list.
    if (queue.length === 0 && !canUndo) resetQueue(added);
    else changeQueue((prev) => [...prev, ...added]);

    // Read page counts and first pages lazily without blocking UI
    for (const { id, file, pdf: ownPdf } of newEntries) {
      let pdf = ownPdf;
      if (!pdf) {
        try {
          const { blob, fileName, note } = await convertFiles([file], detectSourceFormat(file.name, file.type)!, 'pdf');
          pdf = new File([blob], fileName, { type: 'application/pdf' });
          update(id, { pdf, note });
        } catch (err) {
          const reason = errorText(err, t('"{name}" could not be turned into PDF.', { name: file.name }));
          changeQueueAndSteps((prev) => prev.filter((item) => item.id !== id));
          addError(reason, troublesOf([file], err));
          continue;
        }
      }
      try {
        update(id, await readPdfCover(pdf));
      } catch {
        // Ignore preview error; merge will report if corrupt
      }
    }
  };

  usePaste(addMoreId, (files) => void addFiles(files));

  useEffect(() => {
    if (initialFiles) void addFiles(initialFiles);
  }, []);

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
    changeQueue((prev) => {
      const next = [...prev];
      const [moved] = next.splice(index, 1);
      next.splice(target, 0, moved);
      return next;
    });
  };

  // The typed name goes with the last file, and comes back with it.
  const nameOf = useRef(new WeakMap<QueuedFile[], string>());
  const forgetName = () => {
    if (typedName) nameOf.current.set(queue, typedName);
    setTypedName(undefined);
  };

  const removeItem = (id: string) => {
    if (items.length === 1) forgetName();
    changeQueue((prev) => prev.filter((item) => item.id !== id));
    setResult(null);
    setError(null);
  };

  const newFileName = typedName ?? `${stripExtension(items[0]?.file.name ?? '')}-merged.pdf`;
  const handleRename = (typed: string) => {
    const fileName = cleanName(newFileName, typed);
    if (!fileName) return;
    setTypedName(fileName);
    setResult((now) => now && { ...now, fileName });
  };

  const handleMerge = async () => {
    if (items.length < 2) {
      setError(t('Add at least 2 files to merge them together.'));
      return;
    }
    setResult(null);
    await run(
      t('Starting merge...'),
      (report) => mergePdfFiles(items.flatMap((i) => i.pdf ?? []), report),
      (output) => setResult({ ...output, fileName: newFileName }),
      t('Failed to merge PDF files.')
    );
  };

  const handleReset = () => {
    if (queue.length > 0) changeQueue(() => []);
    forgetName();
    setSkippedNote('');
    setResult(null);
    setError(null);
  };

  const handleUndo = () => {
    const step = undo();
    if (step && queue.length === 0) setTypedName(nameOf.current.get(step));
    setResult(null);
    setError(null);
  };

  const preparing = items.some(({ pdf }) => !pdf);

  const currentStep: 1 | 2 | 3 = result ? 3 : items.length > 0 ? 2 : 1;

  return (
    <section className="mx-auto max-w-4xl px-4 py-8 sm:px-6">
      <StepHeader
        title={t('Merge PDF')}
        description={t('Combine PDFs, Word files and pictures into one PDF. Reorder files using the arrows or drag rows.')}
        currentStep={currentStep}
        step2Label={t('Reorder & Merge')}
        onBack={onBack}
      />

      <div className="space-y-6">
        {items.length === 0 ? (
          <>
          <DropZone
            accept={ACCEPT}
            multiple
            title={t('Drop PDF, Word or picture files here')}
            subtitle={t('Select 2 or more files to combine into a single PDF')}
            onFilesSelected={addFiles}
            sampleLabel={t('Try with 2 Sample PDFs')}
            onUseSample={handleLoadSamples}
          />
          {canUndo && (
            <div className="flex flex-wrap items-center justify-center gap-3 text-xs text-slate-600 dark:text-slate-300">
              {t('Removed by mistake?')}
              <UndoButton onUndo={handleUndo} disabled={false} />
            </div>
          )}
          </>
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

              <div className="flex flex-wrap items-center gap-2">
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
                  accept={ACCEPT}
                  multiple
                  className="sr-only"
                  onChange={(e) => {
                    const list = e.target.files ? Array.from(e.target.files) : [];
                    if (list.length > 0) void addFiles(list);
                    e.target.value = '';
                  }}
                />
                <UndoButton onUndo={handleUndo} disabled={!canUndo || processing} />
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
            {skippedNote && <FileTips troubles={skippedTroubles} />}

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
                    changeQueue((prev) => {
                      const next = [...prev];
                      const [moved] = next.splice(dragIndex, 1);
                      next.splice(idx, 0, moved);
                      return next;
                    });
                    setDragIndex(null);
                  }}
                  className="flex flex-wrap items-center justify-end gap-x-3 gap-y-1 py-3"
                >
                  <div className="flex min-w-0 flex-1 basis-56 items-center gap-3">
                    <span
                      className="cursor-grab text-slate-400 dark:text-slate-500"
                      aria-hidden="true"
                    >
                      <GripVertical className="h-4 w-4" />
                    </span>
                    <span className="flex h-20 w-16 shrink-0 items-center justify-center rounded-md border border-slate-200 bg-slate-50 p-0.5 text-rose-600 dark:border-slate-700 dark:bg-slate-900 dark:text-rose-400">
                      {item.picture ? (
                        <img
                          src={item.picture}
                          alt={t('First page of {name}', { name: item.file.name })}
                          draggable={false}
                          className="max-h-full max-w-full"
                        />
                      ) : (
                        <FileText className={`h-5 w-5 ${item.pdf ? '' : 'animate-pulse'}`} aria-hidden="true" />
                      )}
                    </span>
                    <div className="min-w-0">
                      <div className="truncate text-sm font-semibold text-slate-900 dark:text-white">
                        {item.file.name}
                      </div>
                      <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                        {formatFileSize(item.file.size)}
                        {item.pageCount !== undefined && (
                          <>
                            <span className="mx-1.5" aria-hidden="true">
                              ·
                            </span>
                            {t(item.pageCount === 1 ? '{n} page' : '{n} pages', { n: item.pageCount })}
                          </>
                        )}
                        {!item.pdf && ` · ${t('Turning it into PDF...')}`}
                      </div>
                      {item.note && <p className="mt-0.5 text-xs text-amber-700 dark:text-amber-300">{item.note}</p>}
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
                      onClick={() => setPreviewed(item.file)}
                      aria-label={t('Preview {name}', { name: item.file.name })}
                      title={t('Show Preview')}
                      className="rounded-lg p-2 text-slate-500 hover:bg-indigo-50 hover:text-indigo-600 dark:text-slate-400 dark:hover:bg-indigo-950/60 dark:hover:text-indigo-400"
                    >
                      <Eye className="h-4 w-4" aria-hidden="true" />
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
            {previewed && <FilePreview file={previewed} onClose={() => setPreviewed(null)} />}

            <div className="mt-6 flex flex-wrap items-center justify-between gap-4 border-t border-slate-100 pt-5 dark:border-slate-800">
              <div className="min-w-0 flex-1 basis-56">
                <div className="flex min-w-0 items-center gap-1.5 text-sm font-semibold text-slate-900 dark:text-white">
                  <span className="shrink-0 font-normal text-slate-500 dark:text-slate-400">{t('New file:')}</span>
                  <div className="min-w-0 flex-1">
                    <FileName name={newFileName} onRename={handleRename} />
                  </div>
                </div>
                <div className="text-xs text-slate-500 dark:text-slate-400">
                  {items.length < 2
                    ? t('Add at least 1 more file to enable merging.')
                    : preparing
                      ? t('Turning your files into PDF...')
                      : t('Ready to combine {n} files.', { n: items.length })}
                </div>
              </div>
              <button
                type="button"
                onClick={handleMerge}
                disabled={items.length < 2 || preparing || processing}
                className="inline-flex items-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white hover:bg-rose-700 disabled:cursor-not-allowed disabled:opacity-50 transition-colors shadow-xs"
              >
                <Layers className="h-4 w-4" aria-hidden="true" />
                {t('Merge into One PDF')}
              </button>
            </div>
          </fieldset>
        )}

        <ResultCard
          processing={processing}
          progress={progress}
          statusMessage={statusMsg}
          error={error}
          troubles={troubles}
          result={result}
          onReset={handleReset}
          onCancel={cancel}
          enableRichPreview
        />
      </div>
    </section>
  );
};
