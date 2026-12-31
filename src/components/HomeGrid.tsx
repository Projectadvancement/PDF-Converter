import React from 'react';
import {
  ArrowRight,
  Combine,
  EyeOff,
  FileImage,
  FilePenLine,
  FileSignature,
  FileType,
  Images,
  Layers,
  Lock,
  MailCheck,
  Minimize2,
  RefreshCw,
  Scissors,
  Signature,
  WifiOff,
} from 'lucide-react';
import type { SourceFormat, TargetFormat } from '../utils/formatters';
import type { ActiveTool } from './Header';
import { t } from '../utils/i18n';

export type ConvertPreset = { from: SourceFormat; to: TargetFormat };
/** A place inside a tool that opens right away. */
export type ToolStart = 'size-limit' | 'redact';

interface HomeGridProps {
  onSelectTool: (tool: ActiveTool, preset?: ConvertPreset, start?: ToolStart) => void;
}

const MAIN_TOOLS: Array<{
  id: ActiveTool;
  title: string;
  description: string;
  icon: React.ComponentType<{ className?: string }>;
  iconBg: string;
  cta: string;
}> = [
  {
    id: 'merge',
    title: t('Merge PDF'),
    description:
      t('Combine PDFs, Word files and photos into one clean PDF.'),
    icon: Layers,
    iconBg: 'bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400',
    cta: t('Open Merge Tool'),
  },
  {
    id: 'split',
    title: t('Split PDF'),
    description:
      t('Extract, delete, or rotate pages visually or by range.'),
    icon: Scissors,
    iconBg: 'bg-amber-50 text-amber-600 dark:bg-amber-950/60 dark:text-amber-400',
    cta: t('Open Split Tool'),
  },
  {
    id: 'compress',
    title: t('Compress PDF'),
    description:
      t('Shrink PDFs from Gentle to Compact with live size comparison.'),
    icon: Minimize2,
    iconBg: 'bg-emerald-50 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400',
    cta: t('Open Compress Tool'),
  },
  {
    id: 'convert',
    title: t('Document & Image Converter'),
    description:
      t('Convert PDF, Word, Excel, PowerPoint, and images offline.'),
    icon: RefreshCw,
    iconBg: 'bg-indigo-50 text-indigo-600 dark:bg-indigo-950/60 dark:text-indigo-400',
    cta: t('Open Converter'),
  },
  {
    id: 'protect',
    title: t('Protect PDF'),
    description:
      t('Sign, watermark, number pages, redact secrets, and clean hidden data.'),
    icon: FileSignature,
    iconBg: 'bg-sky-50 text-sky-600 dark:bg-sky-950/60 dark:text-sky-400',
    cta: t('Open Protect Tool'),
  },
];

const POPULAR_TASKS: Array<{
  label: string;
  sublabel: string;
  icon: React.ComponentType<{ className?: string }>;
  tool: ActiveTool;
  preset?: ConvertPreset;
  start?: ToolStart;
}> = [
  {
    label: t('Word to PDF'),
    sublabel: t('Keeps the page layout'),
    icon: FileType,
    tool: 'convert',
    preset: { from: 'docx', to: 'pdf' },
  },
  {
    label: t('PDF to Word'),
    sublabel: t('Edit the text again'),
    icon: FilePenLine,
    tool: 'convert',
    preset: { from: 'pdf', to: 'docx' },
  },
  {
    label: t('Photos to PDF'),
    sublabel: t('JPG, PNG or WebP'),
    icon: Images,
    tool: 'convert',
    preset: { from: 'jpg', to: 'pdf' },
  },
  {
    label: t('PDF to Photos'),
    sublabel: t('Save pages as PNG or JPG'),
    icon: FileImage,
    tool: 'convert',
    preset: { from: 'pdf', to: 'png' },
  },
  {
    label: t('Combine Files'),
    sublabel: t('PDFs, Word files and photos'),
    icon: Combine,
    tool: 'merge',
  },
  {
    label: t('Pick or Remove Pages'),
    sublabel: t('Reorder and rotate them too'),
    icon: Scissors,
    tool: 'split',
  },
  {
    label: t('Shrink for Email'),
    sublabel: t('Aim for a size, such as 5 MB'),
    icon: MailCheck,
    tool: 'compress',
    start: 'size-limit',
  },
  {
    label: t('Sign a PDF'),
    sublabel: t('Draw, type or add a picture'),
    icon: Signature,
    tool: 'protect',
  },
  {
    label: t('Hide Private Details'),
    sublabel: t('Black out names and numbers'),
    icon: EyeOff,
    tool: 'protect',
    start: 'redact',
  },
];

/** Each tool has one color on the whole page. */
const colorOf = (id: ActiveTool) => MAIN_TOOLS.find((tool) => tool.id === id)?.iconBg;

export const HomeGrid: React.FC<HomeGridProps> = ({ onSelectTool }) => {
  return (
    <main className="mx-auto max-w-6xl px-4 py-10 sm:px-6 sm:py-14">
      {/* Hero Header */}
      <div className="mx-auto max-w-2xl text-center">
        <h1 className="text-balance text-3xl font-bold tracking-tight text-slate-900 dark:text-white sm:text-4xl">
          {t('Every PDF and document tool you need, 100% offline.')}
        </h1>
        <p className="mt-3 text-base text-slate-600 dark:text-slate-300">
          {t('Merge, split, compress, and convert files directly inside your browser. Nothing is ever uploaded to any server.')}
        </p>

        <div className="mt-4 flex flex-wrap items-center justify-center gap-x-4 gap-y-1.5 text-xs font-medium text-slate-500 dark:text-slate-400">
          <span className="inline-flex items-center gap-1.5">
            <Lock className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
            {t('Private on-device processing')}
          </span>
          <span className="hidden sm:inline" aria-hidden="true">
            ·
          </span>
          <span className="inline-flex items-center gap-1.5">
            <WifiOff className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
            {t('Works without Wi-Fi once cached')}
          </span>
        </div>

        {/* Phones can neither drop files nor press Ctrl. */}
        <p className="mt-5 hidden text-sm font-medium text-slate-600 dark:text-slate-300 sm:block">
          {t('Have a file ready? Drop it anywhere on this page, or copy it and press Ctrl + V.')}
        </p>
      </div>

      {/* Main Tool Cards */}
      <div className="mt-10 grid grid-cols-1 gap-5 sm:grid-cols-2 lg:grid-cols-5">
        {MAIN_TOOLS.map((tool) => {
          const Icon = tool.icon;
          return (
            <button
              key={tool.id}
              type="button"
              onClick={() => onSelectTool(tool.id)}
              className="group flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-6 text-left transition-all hover:-translate-y-0.5 hover:border-rose-300 hover:shadow-md dark:border-slate-800 dark:bg-[#131A26] dark:hover:border-rose-700/70 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-rose-500"
            >
              <div>
                <div
                  className={`inline-flex h-12 w-12 items-center justify-center rounded-xl ${tool.iconBg}`}
                >
                  <Icon className="h-6 w-6" aria-hidden="true" />
                </div>

                <h2 className="mt-5 text-lg font-bold text-slate-900 dark:text-white">
                  {tool.title}
                </h2>
                <p className="mt-2 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
                  {tool.description}
                </p>
              </div>

              <div className="mt-6 inline-flex items-center gap-1.5 text-xs font-semibold text-rose-600 dark:text-rose-400">
                <span>{tool.cta}</span>
                <ArrowRight
                  className="h-3.5 w-3.5 transition-transform group-hover:translate-x-0.5"
                  aria-hidden="true"
                />
              </div>
            </button>
          );
        })}
      </div>

      {/* Popular Tasks */}
      <div className="mt-12 border-t border-slate-200 pt-10 dark:border-slate-800">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            {t('Popular Tasks')}
          </h2>
          <button
            type="button"
            onClick={() => onSelectTool('convert')}
            className="text-xs font-semibold text-rose-600 hover:text-rose-700 dark:text-rose-400 dark:hover:text-rose-300"
          >
            {t('See All Conversions →')}
          </button>
        </div>

        <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          {POPULAR_TASKS.map((item) => {
            const Icon = item.icon;
            return (
              <button
                key={item.label}
                type="button"
                onClick={() => onSelectTool(item.tool, item.preset, item.start)}
                className="flex items-center justify-between gap-3 rounded-xl border border-slate-200 bg-white px-4 py-3.5 text-left hover:border-slate-300 hover:bg-slate-50/70 dark:border-slate-800 dark:bg-[#131A26] dark:hover:border-slate-700 dark:hover:bg-slate-800/40 transition-colors"
              >
                <div className="flex items-center gap-3 min-w-0">
                  <div className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-lg ${colorOf(item.tool)}`}>
                    <Icon className="h-5 w-5" aria-hidden="true" />
                  </div>
                  <div className="min-w-0">
                    <div className="truncate text-sm font-semibold text-slate-900 dark:text-white">
                      {item.label}
                    </div>
                    <div className="text-xs text-slate-500 dark:text-slate-400">
                      {item.sublabel}
                    </div>
                  </div>
                </div>
                <ArrowRight className="h-4 w-4 shrink-0 text-slate-400" aria-hidden="true" />
              </button>
            );
          })}
        </div>
      </div>
    </main>
  );
};
