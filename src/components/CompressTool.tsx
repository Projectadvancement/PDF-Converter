import React, { useState } from 'react';
import { FileText, Minimize2 } from 'lucide-react';
import { formatFileSize } from '../utils/formatters';
import {
  type CompressionLevel,
  type CompressionOutput,
  compressPdfFile,
  getPdfPageCount,
} from '../utils/pdfEngine';
import { createSampleScannedPdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { ResultCard } from './ResultCard';
import { StepHeader } from './StepHeader';

interface CompressToolProps {
  onBack: () => void;
}

const LEVELS: Array<{ id: CompressionLevel; title: string; detail: string }> = [
  {
    id: 'low',
    title: 'Low Compression',
    detail: 'Lossless stream re-packing. Keeps crisp vector text & fonts.',
  },
  {
    id: 'medium',
    title: 'Medium Compression',
    detail: 'Recommended balance. Optimizes embedded page graphics (~100 DPI).',
  },
  {
    id: 'high',
    title: 'High Compression',
    detail: 'Smallest file size for email and sharing (~72 DPI).',
  },
];

export const CompressTool: React.FC<CompressToolProps> = ({ onBack }) => {
  const [file, setFile] = useState<File | null>(null);
  const [pageCount, setPageCount] = useState<number | null>(null);
  const [level, setLevel] = useState<CompressionLevel>('medium');
  const [processing, setProcessing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [statusMsg, setStatusMsg] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<CompressionOutput | null>(null);

  const handleFile = async (files: File[]) => {
    const picked = files[0];
    if (!picked) return;
    if (picked.type !== 'application/pdf' && !picked.name.toLowerCase().endsWith('.pdf')) {
      setError('Please select a valid PDF (.pdf) file.');
      return;
    }
    setFile(picked);
    setResult(null);
    setError(null);
    setPageCount(null);
    try {
      const count = await getPdfPageCount(picked);
      setPageCount(count);
    } catch {
      // Ignore preview count error
    }
  };

  const handleSample = async () => {
    const sample = await createSampleScannedPdf();
    await handleFile([sample]);
  };

  const handleCompress = async () => {
    if (!file) return;
    setProcessing(true);
    setProgress(5);
    setStatusMsg('Starting compression...');
    setError(null);
    setResult(null);

    try {
      const out = await compressPdfFile(file, level, (pct, msg) => {
        setProgress(pct);
        setStatusMsg(msg);
      });
      setResult(out);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to compress PDF.');
    } finally {
      setProcessing(false);
    }
  };

  const handleReset = () => {
    setFile(null);
    setPageCount(null);
    setResult(null);
    setError(null);
    setProgress(0);
    setStatusMsg('');
  };

  const currentStep: 1 | 2 | 3 = result ? 3 : file ? 2 : 1;

  return (
    <section className="mx-auto max-w-4xl px-4 py-8 sm:px-6">
      <StepHeader
        title="Compress PDF"
        description="Reduce PDF file size locally on your device. See original vs. compressed size before downloading."
        currentStep={currentStep}
        step2Label="Pick Compression Level"
        onBack={onBack}
      />

      <div className="space-y-6">
        {!file ? (
          <DropZone
            accept=".pdf,application/pdf"
            title="Drop a PDF file to compress"
            subtitle="Choose Low, Medium, or High compression with instant size comparison"
            onFilesSelected={handleFile}
            sampleLabel="Try with Sample Image PDF"
            onUseSample={handleSample}
          />
        ) : (
          <div className="rounded-xl border border-slate-200 bg-white p-6 dark:border-slate-800 dark:bg-[#131A26]">
            <div className="flex items-center justify-between gap-4 border-b border-slate-100 pb-4 dark:border-slate-800">
              <div className="flex items-center gap-3 min-w-0">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-emerald-50 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400">
                  <FileText className="h-5 w-5" aria-hidden="true" />
                </div>
                <div className="min-w-0">
                  <div className="truncate text-sm font-bold text-slate-900 dark:text-white">
                    {file.name}
                  </div>
                  <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                    Original size: {formatFileSize(file.size)}
                    {pageCount !== null && (
                      <>
                        <span className="mx-1.5" aria-hidden="true">
                          ·
                        </span>
                        {pageCount} {pageCount === 1 ? 'page' : 'pages'}
                      </>
                    )}
                  </div>
                </div>
              </div>

              <button
                type="button"
                onClick={handleReset}
                className="rounded-lg px-3 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800"
              >
                Change File
              </button>
            </div>

            <div className="mt-5">
              <h2 className="text-sm font-semibold text-slate-800 dark:text-slate-200">
                Compression Level
              </h2>
              <div className="mt-3 grid gap-3 sm:grid-cols-3">
                {LEVELS.map((opt) => {
                  const active = level === opt.id;
                  return (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() => {
                        setLevel(opt.id);
                        setResult(null);
                      }}
                      className={`rounded-xl border p-4 text-left transition-colors ${
                        active
                          ? 'border-rose-500 bg-rose-50/60 dark:border-rose-500 dark:bg-rose-950/30'
                          : 'border-slate-200 bg-white hover:border-slate-300 dark:border-slate-800 dark:bg-slate-900/60 dark:hover:border-slate-700'
                      }`}
                    >
                      <div className="text-sm font-bold text-slate-900 dark:text-white">
                        {opt.title}
                      </div>
                      <p className="mt-1 text-xs leading-relaxed text-slate-600 dark:text-slate-400">
                        {opt.detail}
                      </p>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="mt-6 flex justify-end border-t border-slate-100 pt-5 dark:border-slate-800">
              <button
                type="button"
                onClick={handleCompress}
                disabled={processing}
                className="inline-flex items-center gap-2 rounded-lg bg-rose-600 px-6 py-3 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
              >
                <Minimize2 className="h-4 w-4" aria-hidden="true" />
                Compress PDF
              </button>
            </div>
          </div>
        )}

        <ResultCard
          processing={processing}
          progress={progress}
          statusMessage={statusMsg}
          error={error}
          result={result}
          onReset={handleReset}
        />
      </div>
    </section>
  );
};
