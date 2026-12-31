import React, { useLayoutEffect, useRef } from 'react';
import { X } from 'lucide-react';
import { t } from '../utils/i18n';

interface JobProgressProps {
  message: string;
  progress: number;
  onCancel: () => void;
  big?: boolean;
}

/** How far a job is, with the button that stops it. */
export const JobProgress: React.FC<JobProgressProps> = ({ message, progress, onCancel, big = false }) => {
  const cancelRef = useRef<HTMLButtonElement>(null);

  // A double click, or a press just as the job ends, must not hit "Clear" or "Start" where Cancel was.
  useLayoutEffect(() => {
    const button = cancelRef.current;
    return () => {
      const spot = button?.getBoundingClientRect();
      const ignore = (e: MouseEvent) => {
        if (!spot || e.clientX < spot.left || e.clientX > spot.right || e.clientY < spot.top || e.clientY > spot.bottom) return;
        e.preventDefault();
        e.stopPropagation();
      };
      window.addEventListener('click', ignore, true);
      window.setTimeout(() => window.removeEventListener('click', ignore, true), 600);
    };
  }, []);

  return (
    <div className={big ? 'space-y-3 text-sm' : 'space-y-1.5 text-xs'}>
      <div className="flex items-center justify-between gap-3 font-medium text-slate-700 dark:text-slate-200">
        <span className="min-w-0 break-words">{message}</span>
        <span className="flex shrink-0 items-center gap-3">
          <span className="font-mono tabular-nums text-rose-600 dark:text-rose-400">{progress}%</span>
          <button
            ref={cancelRef}
            type="button"
            onClick={onCancel}
            className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
          >
            <X className="h-3.5 w-3.5" aria-hidden="true" />
            {t('Cancel')}
          </button>
        </span>
      </div>
      <div className={`w-full overflow-hidden rounded-full bg-slate-100 dark:bg-slate-800 ${big ? 'h-2.5' : 'h-2'}`}>
        <div
          className="h-full rounded-full bg-rose-600 transition-all duration-150"
          style={{ width: `${Math.max(4, progress)}%` }}
        />
      </div>
    </div>
  );
};
