import React from 'react';
import { AlertTriangle, Download, Eye, FileText } from 'lucide-react';
import type { BatchEntry } from '../utils/batch';
import { fitsLimit } from '../utils/compressionPresets';
import { formatFileSize } from '../utils/formatters';
import { t } from '../utils/i18n';
import { FileTips } from './FileTips';

interface BatchListProps {
  entries: BatchEntry[];
  /** The one that the preview below shows. */
  shown?: BatchEntry;
  onShow: (entry: BatchEntry) => void;
  onDownload: (blob: Blob, fileName: string) => void;
}

/** What became of each of several files, with its own preview and download. */
export const BatchList: React.FC<BatchListProps> = ({ entries, shown, onShow, onDownload }) => (
  <ul
    data-testid="batch-list"
    className="mt-5 max-h-96 divide-y divide-slate-100 overflow-y-auto rounded-lg border border-slate-200 dark:divide-slate-800 dark:border-slate-700"
  >
    {entries.map((entry, idx) => {
      const { output, error, troubles, sourceName } = entry;
      if (!output) {
        return (
          <li key={idx} className="flex items-start gap-3 bg-rose-50/60 px-3 py-2.5 dark:bg-rose-950/20">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600 dark:text-rose-400" aria-hidden="true" />
            <div className="min-w-0 text-xs">
              <div className="truncate font-semibold text-slate-900 dark:text-white">{sourceName}</div>
              <p className="mt-0.5 text-rose-700 dark:text-rose-300">{error}</p>
              {troubles && <FileTips troubles={troubles} opensItself={entry === entries.find((other) => other.error)} />}
            </div>
          </li>
        );
      }
      const active = entry === shown;
      const compressed = 'originalSize' in output ? output : undefined;
      return (
        <li
          key={idx}
          className={`flex items-center gap-2 px-3 py-2 ${active ? 'bg-emerald-50/60 dark:bg-emerald-950/20' : ''}`}
        >
          <button
            type="button"
            aria-pressed={active}
            aria-label={t('Preview {name}', { name: output.fileName })}
            onClick={() => onShow(entry)}
            className="flex min-w-0 flex-1 items-center gap-3 rounded-md py-1 text-left"
          >
            {active ? (
              <Eye className="h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
            ) : (
              <FileText className="h-4 w-4 shrink-0 text-slate-400" aria-hidden="true" />
            )}
            <span className="min-w-0">
              <span className="block truncate text-xs font-semibold text-slate-900 dark:text-white">
                {output.fileName}
              </span>
              <span className="mt-0.5 block text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                {compressed && compressed.savedPercent > 0 && `${formatFileSize(compressed.originalSize)} → `}
                {formatFileSize(output.blob.size)}
                {compressed && compressed.savedPercent > 0 && ` (−${compressed.savedPercent}%)`}
                {compressed?.limitMb !== undefined && (
                  <span
                    className={
                      fitsLimit(compressed.compressedSize, compressed.limitMb)
                        ? 'font-semibold text-emerald-600 dark:text-emerald-400'
                        : 'font-semibold text-amber-600 dark:text-amber-400'
                    }
                  >
                    {' · '}
                    {fitsLimit(compressed.compressedSize, compressed.limitMb) ? t('Fits') : t('Still too big')}
                  </span>
                )}
                {!compressed && output.pageCount
                  ? ` · ${t(output.pageCount === 1 ? '{n} page' : '{n} pages', { n: output.pageCount })}`
                  : ''}
              </span>
            </span>
          </button>
          <button
            type="button"
            onClick={() => onDownload(output.blob, output.fileName)}
            aria-label={t('Download {name}', { name: output.fileName })}
            title={t('Download {name}', { name: output.fileName })}
            className="shrink-0 rounded-lg p-2 text-emerald-600 hover:bg-emerald-100 dark:text-emerald-400 dark:hover:bg-emerald-950/60"
          >
            <Download className="h-4 w-4" aria-hidden="true" />
          </button>
        </li>
      );
    })}
  </ul>
);
