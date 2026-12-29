import React from 'react';
import { ArrowLeft } from 'lucide-react';
import { t } from '../utils/i18n';

interface StepHeaderProps {
  title: string;
  description: string;
  currentStep: 1 | 2 | 3;
  step2Label: string;
  onBack: () => void;
}

export const StepHeader: React.FC<StepHeaderProps> = ({
  title,
  description,
  currentStep,
  step2Label,
  onBack,
}) => {
  const steps = [
    { num: 1, label: t('Drop or Choose File') },
    { num: 2, label: step2Label },
    { num: 3, label: t('Download Result') },
  ];

  return (
    <div className="mb-6">
      <button
        type="button"
        onClick={onBack}
        className="inline-flex items-center gap-1.5 text-sm font-medium text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-white transition-colors"
      >
        <ArrowLeft className="h-4 w-4" aria-hidden="true" />
        {t('All Tools')}
      </button>

      <div className="mt-3 flex flex-col gap-4 md:flex-row md:items-end md:justify-between">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900 dark:text-white sm:text-3xl">
            {title}
          </h1>
          <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">{description}</p>
        </div>

        {/* Simple 3-step indicator */}
        <ol className="flex items-center gap-2 text-xs font-medium">
          {steps.map((step, idx) => {
            const done = currentStep > step.num;
            const active = currentStep === step.num;
            return (
              <React.Fragment key={step.num}>
                <li
                  className={`flex items-center gap-1.5 whitespace-nowrap ${
                    active
                      ? 'text-rose-600 dark:text-rose-400 font-semibold'
                      : done
                        ? 'text-emerald-600 dark:text-emerald-400'
                        : 'text-slate-400 dark:text-slate-500'
                  }`}
                >
                  <span
                    className={`inline-flex h-5 w-5 items-center justify-center rounded-full text-[11px] font-bold tabular-nums ${
                      active
                        ? 'bg-rose-600 text-white'
                        : done
                          ? 'bg-emerald-600 text-white'
                          : 'bg-slate-200 text-slate-600 dark:bg-slate-800 dark:text-slate-400'
                    }`}
                  >
                    {step.num}
                  </span>
                  <span className="hidden sm:inline">{step.label}</span>
                </li>
                {idx < steps.length - 1 && (
                  <span className="text-slate-300 dark:text-slate-700" aria-hidden="true">
                    /
                  </span>
                )}
              </React.Fragment>
            );
          })}
        </ol>
      </div>
    </div>
  );
};
