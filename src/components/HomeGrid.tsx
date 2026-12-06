import React from 'react';
import {
  ArrowRight,
  FileImage,
  FileSignature,
  FileText,
  Layers,
  Lock,
  Minimize2,
  RefreshCw,
  Scissors,
  WifiOff,
} from 'lucide-react';
import type { SourceFormat, TargetFormat } from '../utils/formatters';
import type { ActiveTool } from './Header';

interface HomeGridProps {
  onSelectTool: (tool: ActiveTool, preset?: { from: SourceFormat; to: TargetFormat }) => void;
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
    title: 'Merge PDF',
    description:
      'Combine multiple PDF files in your preferred order. Drag or nudge files up and down before saving.',
    icon: Layers,
    iconBg: 'bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400',
    cta: 'Open Merge Tool',
  },
  {
    id: 'split',
    title: 'Split PDF',
    description:
      'See every page as a thumbnail. Click to extract or delete pages, rotate pages, or enter ranges like 1-3, 5.',
    icon: Scissors,
    iconBg: 'bg-amber-50 text-amber-600 dark:bg-amber-950/60 dark:text-amber-400',
    cta: 'Open Split Tool',
  },
  {
    id: 'compress',
    title: 'Compress PDF',
    description:
      'Choose Low, Medium, or High compression to shrink large PDFs while comparing exact size saved.',
    icon: Minimize2,
    iconBg: 'bg-emerald-50 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400',
    cta: 'Open Compress Tool',
  },
  {
    id: 'convert',
    title: 'Document & Image Converter',
    description:
      'Convert between PDF, Word (.docx), Markdown, TXT, HTML, PNG, JPG, and WebP with one click.',
    icon: RefreshCw,
    iconBg: 'bg-indigo-50 text-indigo-600 dark:bg-indigo-950/60 dark:text-indigo-400',
    cta: 'Open Converter',
  },
  {
    id: 'protect',
    title: 'Protect PDF',
    description:
      'Sign PDFs by drawing, typing, or uploading a PNG, and place date or text stamps cleanly in RAM.',
    icon: FileSignature,
    iconBg: 'bg-sky-50 text-sky-600 dark:bg-sky-950/60 dark:text-sky-400',
    cta: 'Open Protect Tool',
  },
];

const QUICK_CONVERSIONS: Array<{
  label: string;
  sublabel: string;
  from: SourceFormat;
  to: TargetFormat;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  {
    label: 'PDF to PNG / JPG',
    sublabel: 'Download single image or ZIP',
    from: 'pdf',
    to: 'png',
    icon: FileImage,
  },
  {
    label: 'JPG / PNG / WebP to PDF',
    sublabel: 'A4 or Fit to Image',
    from: 'png',
    to: 'pdf',
    icon: FileText,
  },
  {
    label: 'PDF to Word (.docx)',
    sublabel: 'Structured paragraphs',
    from: 'pdf',
    to: 'docx',
    icon: FileText,
  },
  {
    label: 'PDF to TXT / Markdown',
    sublabel: 'Preserves line breaks',
    from: 'pdf',
    to: 'md',
    icon: FileText,
  },
  {
    label: 'Word (.docx) to PDF',
    sublabel: 'Paginated A4 layout',
    from: 'docx',
    to: 'pdf',
    icon: FileText,
  },
  {
    label: 'Markdown / TXT to DOCX',
    sublabel: 'Real Word output',
    from: 'md',
    to: 'docx',
    icon: FileText,
  },
];

export const HomeGrid: React.FC<HomeGridProps> = ({ onSelectTool }) => {
  return (
    <main className="mx-auto max-w-6xl px-4 py-10 sm:px-6 sm:py-14">
      {/* Hero Header */}
      <div className="mx-auto max-w-2xl text-center">
        <h1 className="text-balance text-3xl font-bold tracking-tight text-slate-900 dark:text-white sm:text-4xl">
          Every PDF and document tool you need, 100% offline.
        </h1>
        <p className="mt-3 text-base text-slate-600 dark:text-slate-300">
          Merge, split, compress, and convert files directly inside your browser. Nothing is ever uploaded to any server.
        </p>

        <div className="mt-4 flex flex-wrap items-center justify-center gap-x-4 gap-y-1.5 text-xs font-medium text-slate-500 dark:text-slate-400">
          <span className="inline-flex items-center gap-1.5">
            <Lock className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
            Private on-device processing
          </span>
          <span className="hidden sm:inline" aria-hidden="true">
            ·
          </span>
          <span className="inline-flex items-center gap-1.5">
            <WifiOff className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
            Works without Wi-Fi once cached
          </span>
        </div>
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

      {/* Popular Direct Conversions */}
      <div className="mt-12 border-t border-slate-200 pt-10 dark:border-slate-800">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            Popular Format Conversions
          </h2>
          <button
            type="button"
            onClick={() => onSelectTool('convert')}
            className="text-xs font-semibold text-rose-600 hover:text-rose-700 dark:text-rose-400 dark:hover:text-rose-300"
          >
            Open Full Converter →
          </button>
        </div>

        <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          {QUICK_CONVERSIONS.map((item) => {
            const Icon = item.icon;
            return (
              <button
                key={item.label}
                type="button"
                onClick={() =>
                  onSelectTool('convert', { from: item.from, to: item.to })
                }
                className="flex items-center justify-between gap-3 rounded-xl border border-slate-200 bg-white px-4 py-3.5 text-left hover:border-slate-300 hover:bg-slate-50/70 dark:border-slate-800 dark:bg-[#131A26] dark:hover:border-slate-700 dark:hover:bg-slate-800/40 transition-colors"
              >
                <div className="flex items-center gap-3 min-w-0">
                  <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300">
                    <Icon className="h-4 w-4" aria-hidden="true" />
                  </div>
                  <div className="min-w-0">
                    <div className="truncate text-sm font-semibold text-slate-900 dark:text-white">
                      {item.label}
                    </div>
                    <div className="truncate text-xs text-slate-500 dark:text-slate-400">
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
