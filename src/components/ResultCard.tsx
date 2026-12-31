import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileArchive,
  RotateCcw,
} from 'lucide-react';
import type { BatchEntry } from '../utils/batch';
import { fitsLimit } from '../utils/compressionPresets';
import { formatFileSize } from '../utils/formatters';
import type { CompressionOutput, ConversionOutput } from '../utils/pdfEngine';
import { BatchList } from './BatchList';
import { ContinueWith } from './ContinueWith';
import { ConvertResultPreview } from './ConvertResultPreview';
import { PrintButton } from './PrintButton';
import { t } from '../utils/i18n';

interface ResultCardProps {
  processing: boolean;
  progress: number;
  statusMessage: string;
  error: string | null;
  result: ConversionOutput | CompressionOutput | null;
  onReset: () => void;
  enableRichPreview?: boolean;
}

function triggerCleanDownload(blob: Blob, fileName: string) {
  const tempUrl = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = tempUrl;
  link.download = fileName;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  // Phones ask before saving, and the file must still be there when the person answers.
  window.setTimeout(() => URL.revokeObjectURL(tempUrl), 60_000);
}

export const ResultCard: React.FC<ResultCardProps> = ({
  processing,
  progress,
  statusMessage,
  error,
  result,
  onReset,
  enableRichPreview = false,
}) => {
  const [chosen, setChosen] = useState<BatchEntry | null>(null);
  const downloadUrl = useMemo(() => {
    if (!result) return null;
    return URL.createObjectURL(result.blob);
  }, [result]);

  const individualItems = useMemo(() => {
    if (!result?.individualFiles || result.individualFiles.length <= 1) {
      return [];
    }
    return result.individualFiles.map((file) => ({
      ...file,
      url: URL.createObjectURL(file.blob),
    }));
  }, [result]);

  useEffect(() => {
    return () => {
      if (downloadUrl) URL.revokeObjectURL(downloadUrl);
    };
  }, [downloadUrl]);

  useEffect(() => {
    return () => {
      individualItems.forEach((item) => URL.revokeObjectURL(item.url));
    };
  }, [individualItems]);

  useEffect(() => {
    return () => {
      if (result?.previewImageUrls) {
        result.previewImageUrls.forEach((url) => URL.revokeObjectURL(url));
      }
    };
  }, [result]);

  if (!processing && !error && !result) {
    return null;
  }

  if (processing) {
    return (
      <div
        className="rounded-xl border border-slate-200 bg-white p-6 dark:border-slate-800 dark:bg-[#131A26]"
        role="status"
        aria-live="polite"
      >
        <div className="flex items-center justify-between text-sm font-medium text-slate-700 dark:text-slate-200">
          <span>{statusMessage || t('Processing locally...')}</span>
          <span className="font-mono tabular-nums text-rose-600 dark:text-rose-400">
            {progress}%
          </span>
        </div>
        <div className="mt-3 h-2.5 w-full overflow-hidden rounded-full bg-slate-100 dark:bg-slate-800">
          <div
            className="h-full rounded-full bg-rose-600 transition-all duration-150"
            style={{ width: `${Math.max(4, progress)}%` }}
          />
        </div>
      </div>
    );
  }

  if (error) {
    return (
      <div
        role="alert"
        className="rounded-xl border border-rose-200 bg-rose-50 p-6 dark:border-rose-900/80 dark:bg-rose-950/40"
      >
        <div className="flex items-start gap-3">
          <AlertTriangle
            className="mt-0.5 h-5 w-5 shrink-0 text-rose-600 dark:text-rose-400"
            aria-hidden="true"
          />
          <div className="flex-1">
            <h3 className="text-base font-bold text-rose-900 dark:text-rose-200">
              {t('Could not complete operation')}
            </h3>
            <p className="mt-1 whitespace-pre-line break-words text-sm text-rose-800 dark:text-rose-300">{error}</p>
            <div className="mt-4">
              <button
                type="button"
                onClick={onReset}
                className="inline-flex items-center gap-1.5 rounded-lg border border-rose-300 bg-white px-4 py-2 text-sm font-semibold text-rose-700 hover:bg-rose-50 dark:border-rose-800 dark:bg-slate-900 dark:text-rose-300 dark:hover:bg-slate-800 transition-colors"
              >
                <RotateCcw className="h-4 w-4" aria-hidden="true" />
                {t('Clear / Try Another File')}
              </button>
            </div>
          </div>
        </div>
      </div>
    );
  }

  if (!result || !downloadUrl) return null;

  const isCompression = 'originalSize' in result;
  // Of several files, the preview shows the one that was clicked, or else the first.
  const finishedEntries = result.batch?.filter(({ output }) => output) ?? [];
  const chosenEntry = finishedEntries.find((entry) => entry === chosen);
  const shownEntry = chosenEntry ?? finishedEntries[0];
  const shownResult = shownEntry?.output ?? result;
  const limitChecks = (finishedEntries.length > 0 ? finishedEntries.map(({ output }) => output) : [result]).flatMap(
    (output) => (output && 'limitMb' in output && output.limitMb ? [fitsLimit(output.compressedSize, output.limitMb)] : [])
  );
  const fitting = limitChecks.filter(Boolean).length;
  const hasMultipleDirectFiles = individualItems.length > 1;
  const totalDirectSize = individualItems.reduce((sum, item) => sum + item.blob.size, 0);

  const handleDownloadAllDirect = () => {
    individualItems.forEach((item, index) => {
      window.setTimeout(() => {
        triggerCleanDownload(item.blob, item.fileName);
      }, index * 180);
    });
  };

  return (
    <div
      data-testid="result-card"
      className="rounded-xl border border-emerald-200 bg-white p-6 dark:border-emerald-900/70 dark:bg-[#131A26]"
    >
      <div className="flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
        <div className="flex min-w-0 flex-1 items-start gap-3">
          <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-emerald-50 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400">
            <CheckCircle2 className="h-6 w-6" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h3 className="text-base font-bold text-slate-900 dark:text-white">
              {t('Ready to Download')}
            </h3>
            {hasMultipleDirectFiles ? (
              <p className="mt-0.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-sm text-slate-600 dark:text-slate-300">
                <span className="font-medium tabular-nums">
                  {t('{n} direct image files (no ZIP)', { n: individualItems.length })}
                </span>
                <span className="text-slate-400" aria-hidden="true">
                  ·
                </span>
                <span className="font-mono tabular-nums whitespace-nowrap">
                  {t('{size} total', { size: formatFileSize(totalDirectSize) })}
                </span>
              </p>
            ) : (
              <p className="mt-0.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-sm text-slate-600 dark:text-slate-300">
                <span className="truncate max-w-xs sm:max-w-sm font-mono font-medium">
                  {result.fileName}
                </span>
                <span className="text-slate-400" aria-hidden="true">
                  ·
                </span>
                <span className="font-mono tabular-nums whitespace-nowrap">
                  {formatFileSize(result.blob.size)}
                </span>
                {result.pageCount ? (
                  <>
                    <span className="text-slate-400" aria-hidden="true">
                      ·
                    </span>
                    <span className="tabular-nums whitespace-nowrap">
                      {t(result.pageCount === 1 ? '{n} page' : '{n} pages', { n: result.pageCount })}
                    </span>
                  </>
                ) : null}
              </p>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          {hasMultipleDirectFiles ? (
            <button
              type="button"
              onClick={handleDownloadAllDirect}
              className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700 transition-colors whitespace-nowrap shrink-0 shadow-xs"
            >
              <Download className="h-4 w-4" aria-hidden="true" />
              {t('Download All {n} Images', { n: individualItems.length })}
            </button>
          ) : (
            <a
              href={downloadUrl}
              download={result.fileName}
              onClick={(e) => {
                e.preventDefault();
                triggerCleanDownload(result.blob, result.fileName);
              }}
              className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700 transition-colors whitespace-nowrap shrink-0 shadow-xs"
            >
              {result.isZip ? (
                <FileArchive className="h-4 w-4" aria-hidden="true" />
              ) : (
                <Download className="h-4 w-4" aria-hidden="true" />
              )}
              {result.isZip ? t('Download ZIP') : t('Download Result')}
            </a>
          )}

          <PrintButton result={result} />

          <button
            type="button"
            onClick={onReset}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="h-4 w-4" aria-hidden="true" />
            {t('Clear / Convert Another File')}
          </button>
        </div>
      </div>

      {isCompression && (
        <div
          className={`mt-5 grid gap-4 border-t border-slate-100 pt-4 dark:border-slate-800 ${
            result.limitMb ? 'grid-cols-2 sm:grid-cols-4' : 'grid-cols-3'
          }`}
        >
          <div>
            <div className="text-xs text-slate-500 dark:text-slate-400">{t('Original Size')}</div>
            <div className="mt-0.5 font-mono text-base font-semibold tabular-nums text-slate-900 dark:text-white">
              {formatFileSize(result.originalSize)}
            </div>
          </div>
          <div>
            <div className="text-xs text-slate-500 dark:text-slate-400">{t('New Size')}</div>
            <div className="mt-0.5 font-mono text-base font-semibold tabular-nums text-slate-900 dark:text-white">
              {formatFileSize(result.compressedSize)}
            </div>
          </div>
          <div>
            <div className="text-xs text-slate-500 dark:text-slate-400">{t('Space Saved')}</div>
            <div
              className={`mt-0.5 font-mono text-base font-bold tabular-nums ${
                result.savedPercent > 0
                  ? 'text-emerald-600 dark:text-emerald-400'
                  : 'text-amber-600 dark:text-amber-400'
              }`}
            >
              {result.savedPercent > 0
                ? `${result.savedPercent}% (${formatFileSize(result.savedBytes)})`
                : t('0% (Already minimal)')}
            </div>
          </div>
          {result.limitMb !== undefined && (
            <div data-testid="limit-result">
              <div className="text-xs text-slate-500 dark:text-slate-400">{t('Your Limit')}</div>
              <div
                className={`mt-0.5 text-base font-bold ${
                  fitting === limitChecks.length
                    ? 'text-emerald-600 dark:text-emerald-400'
                    : 'text-amber-600 dark:text-amber-400'
                }`}
              >
                {limitChecks.length > 1
                  ? t('{n} of {total} fit', { n: fitting, total: limitChecks.length })
                  : fitting
                    ? t('Fits')
                    : t('Still too big')}
              </div>
            </div>
          )}
        </div>
      )}

      {result.batch && result.batch.length > 0 && (
        <BatchList entries={result.batch} shown={shownEntry} onShow={setChosen} onDownload={triggerCleanDownload} />
      )}

      {result.note && <p className="mt-3 text-xs text-amber-700 dark:text-amber-300">{result.note}</p>}
      {shownResult.note && shownResult.note !== result.note && (
        <p className="mt-3 text-xs text-amber-700 dark:text-amber-300">
          <strong>{shownResult.fileName}: </strong>
          {shownResult.note}
        </p>
      )}

      <ContinueWith result={result} />

      {enableRichPreview && <ConvertResultPreview result={shownResult} openNow={Boolean(chosenEntry)} />}

      {hasMultipleDirectFiles && (
        <div className="mt-5 border-t border-slate-100 pt-4 dark:border-slate-800">
          <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            {t('Converted Images — Download Directly')}
          </div>
          <div className="mt-3 grid grid-cols-1 gap-3 sm:grid-cols-2 md:grid-cols-3">
            {individualItems.map((item) => {
              const extLabel = item.mimeType === 'image/png' ? 'PNG' : 'JPG';
              return (
                <div
                  key={item.fileName}
                  className="flex flex-col overflow-hidden rounded-lg border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-900"
                >
                  {!enableRichPreview && (
                    <div className="flex h-36 items-center justify-center bg-white p-2 dark:bg-slate-950">
                      <img
                        src={item.url}
                        alt={t('{name} preview', { name: item.fileName })}
                        className="max-h-full max-w-full object-contain"
                      />
                    </div>
                  )}
                  <div className="flex flex-1 flex-col justify-between gap-2 p-3">
                    <div className="min-w-0">
                      <div className="truncate font-mono text-xs font-semibold text-slate-900 dark:text-white">
                        {item.fileName}
                      </div>
                      <div className="mt-0.5 text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                        #{item.pageNumber} · {formatFileSize(item.blob.size)}
                      </div>
                    </div>
                    <a
                      href={item.url}
                      download={item.fileName}
                      onClick={(e) => {
                        e.preventDefault();
                        triggerCleanDownload(item.blob, item.fileName);
                      }}
                      className="inline-flex w-full items-center justify-center gap-1.5 rounded-md bg-emerald-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-emerald-700 transition-colors whitespace-nowrap"
                    >
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                      {t('Download {type}', { type: extLabel })}
                    </a>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {!enableRichPreview && result.previewText && (
        <div className="mt-4 border-t border-slate-100 pt-4 dark:border-slate-800">
          <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            {t('Extracted Output Preview')}
          </div>
          <pre className="mt-2 max-h-40 overflow-y-auto whitespace-pre-wrap rounded-lg bg-slate-50 p-3 font-mono text-xs text-slate-700 dark:bg-slate-900 dark:text-slate-300">
            {result.previewText}
            {result.previewText.length >= 600 ? '…' : ''}
          </pre>
        </div>
      )}

      {!enableRichPreview && !hasMultipleDirectFiles && result.previewImageUrls && result.previewImageUrls.length > 0 && (
        <div className="mt-4 border-t border-slate-100 pt-4 dark:border-slate-800">
          <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            {t('Rendered Image Preview')}
          </div>
          <div className="mt-2 grid grid-cols-2 gap-3 sm:grid-cols-4">
            {result.previewImageUrls.map((url, idx) => (
              <div
                key={url}
                className="overflow-hidden rounded-lg border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-900"
              >
                <img
                  src={url}
                  alt={t('Rendered page {page}', { page: idx + 1 })}
                  className="h-32 w-full object-contain"
                />
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};

