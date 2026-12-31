import React, { useEffect, useState } from 'react';
import { Droplets, FileText, Grid, ShieldCheck, Slash } from 'lucide-react';
import { formatFileSize } from '../utils/formatters';
import {
  applyWatermarkToPdf,
  type ProtectOutputResult,
  WATERMARK_COLOR_CHOICES,
  type WatermarkStyle,
} from '../utils/protectExtras';
import { createSamplePdf } from '../utils/sampleGenerator';
import { DropZone } from './DropZone';
import { FileName } from './FileName';
import { ProtectPreviewCard } from './ProtectPreviewCard';
import { errorText } from '../utils/errorText';
import { useNewName } from '../utils/useNewName';
import { t } from '../utils/i18n';

interface WatermarkTabProps {
  /** A finished PDF passed on by another tool. */
  initialFile: File | null;
  onStepChange: (step: 1 | 2 | 3) => void;
}

const QUICK_WATERMARK_TEXTS = ['CONFIDENTIAL', 'DRAFT', 'INTERNAL USE', 'COPY'];

export const WatermarkTab: React.FC<WatermarkTabProps> = ({ initialFile, onStepChange }) => {
  const [sourceFile, setSourceFile] = useState<File | null>(initialFile);
  const [text, setText] = useState<string>('CONFIDENTIAL');
  const [style, setStyle] = useState<WatermarkStyle>('diagonal');
  const [opacityPct, setOpacityPct] = useState<number>(25);
  const [fontSize, setFontSize] = useState<number>(48);
  const [colorHex, setColorHex] = useState<string>(WATERMARK_COLOR_CHOICES[0].hex);
  const [skipCoverPage, setSkipCoverPage] = useState<boolean>(false);

  const [processing, setProcessing] = useState<boolean>(false);
  const [progress, setProgress] = useState<number>(0);
  const [statusMsg, setStatusMsg] = useState<string>('');
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<ProtectOutputResult | null>(null);
  const { shownName, named, rename } = useNewName(sourceFile, setResult);

  useEffect(() => {
    const step: 1 | 2 | 3 = result ? 3 : sourceFile ? 2 : 1;
    onStepChange(step);
  }, [sourceFile, result, onStepChange]);

  const handleReset = () => {
    setSourceFile(null);
    setResult(null);
    setProcessing(false);
    setProgress(0);
    setStatusMsg('');
    setError(null);
  };

  const handleFileSelected = (picked: File[]) => {
    const file = picked[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
      setError(t('Please choose a valid PDF (.pdf) file.'));
      return;
    }
    setResult(null);
    setError(null);
    setSourceFile(file);
  };

  const handleApply = async () => {
    if (!sourceFile) return;
    if (!text.trim()) {
      setError(t('Enter watermark text before applying.'));
      return;
    }

    setProcessing(true);
    setProgress(8);
    setStatusMsg(t('Preparing watermark...'));
    setError(null);
    setResult(null);

    try {
      const output = await applyWatermarkToPdf(
        sourceFile,
        {
          text,
          style,
          opacityPct,
          fontSize,
          colorHex,
          skipCoverPage,
        },
        (pct, msg) => {
          setProgress(pct);
          setStatusMsg(msg);
        }
      );
      setResult(named(output));
    } catch (err) {
      setError(errorText(err, t('Failed to apply watermark to PDF.')));
    } finally {
      setProcessing(false);
    }
  };

  if (!sourceFile) {
    return (
      <div className="mx-auto max-w-4xl space-y-4">
        <DropZone
          accept=".pdf,application/pdf"
          multiple={false}
          title={t('Drop your PDF file to add a watermark')}
          subtitle={t('Stamp diagonal or tiled text watermarks cleanly across your document in RAM')}
          sampleLabel={t('Try with Sample PDF')}
          onUseSample={async () => handleFileSelected([await createSamplePdf('Confidential Brief', 3)])}
          onFilesSelected={handleFileSelected}
        />
        {error && (
          <div
            role="alert"
            className="rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-800 dark:border-rose-900/80 dark:bg-rose-950/40 dark:text-rose-200"
          >
            {error}
          </div>
        )}
      </div>
    );
  }

  if (result) {
    return (
      <ProtectPreviewCard
        result={result}
        onRename={(typed) => rename(result.fileName, typed)}
        readyTitle={t('Watermarked PDF Ready')}
        downloadLabel={t('Download Watermarked PDF')}
        testId="protect-watermark-result"
        onAdjustSettings={() => setResult(null)}
        onReset={handleReset}
      />
    );
  }

  const previewDisplayText = text.trim() || 'CONFIDENTIAL';
  const previewScaleFontPx = Math.max(12, Math.min(34, Math.round(fontSize * 0.42)));

  return (
    <div
      inert={processing}
      className="mx-auto grid max-w-5xl grid-cols-1 gap-6 lg:grid-cols-[320px_1fr]"
    >
      {/* Left: File Banner + Live Visual Watermark Mockup */}
      <div className="space-y-4">
        <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <div className="flex items-start justify-between gap-2">
            <div className="flex min-w-0 items-center gap-2.5">
              <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-rose-50 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400">
                <FileText className="h-4 w-4" aria-hidden="true" />
              </div>
              <div className="min-w-0">
                <div className="text-sm font-bold text-slate-900 dark:text-white">
                  <FileName name={shownName} onRename={(typed) => rename(shownName, typed)} disabled={processing} />
                </div>
                <div className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                  {formatFileSize(sourceFile.size)}
                </div>
              </div>
            </div>
            <button
              type="button"
              onClick={handleReset}
              disabled={processing}
              className="rounded-lg border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800 shrink-0"
            >
              {t('Change')}
            </button>
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-[#131A26]">
          <div className="mb-3 flex items-center justify-between text-xs font-semibold text-slate-600 dark:text-slate-300">
            <span>{t('Style Preview')}</span>
            {skipCoverPage && (
              <span className="text-[11px] font-medium text-amber-600 dark:text-amber-400">
                {t('Cover (P1) skipped')}
              </span>
            )}
          </div>

          <div className="relative mx-auto flex aspect-[3/4] w-full max-w-[240px] flex-col justify-between overflow-hidden rounded-lg border border-slate-300 bg-white p-4 shadow-xs dark:border-slate-700">
            {/* Simulated PDF document lines */}
            <div className="space-y-2 opacity-30">
              <div className="h-2.5 w-2/3 rounded bg-slate-300" />
              <div className="h-1.5 w-full rounded bg-slate-200" />
              <div className="h-1.5 w-5/6 rounded bg-slate-200" />
              <div className="h-1.5 w-4/5 rounded bg-slate-200" />
            </div>
            <div className="space-y-2 opacity-25">
              <div className="h-1.5 w-full rounded bg-slate-200" />
              <div className="h-1.5 w-11/12 rounded bg-slate-200" />
              <div className="h-1.5 w-3/4 rounded bg-slate-200" />
            </div>
            <div className="space-y-2 opacity-25">
              <div className="h-1.5 w-full rounded bg-slate-200" />
              <div className="h-1.5 w-2/3 rounded bg-slate-200" />
            </div>

            {/* Live Watermark Overlay */}
            {style === 'diagonal' ? (
              <div className="pointer-events-none absolute inset-0 flex items-center justify-center p-2">
                <span
                  style={{
                    color: colorHex,
                    opacity: opacityPct / 100,
                    fontSize: `${previewScaleFontPx}px`,
                    transform: 'rotate(-45deg)',
                  }}
                  className="max-w-full truncate font-sans font-extrabold tracking-wider select-none"
                >
                  {previewDisplayText}
                </span>
              </div>
            ) : (
              <div
                aria-hidden="true"
                className="pointer-events-none absolute inset-0 grid grid-cols-2 grid-rows-3 place-items-center gap-2 p-2"
              >
                {Array.from({ length: 6 }).map((_, idx) => (
                  <span
                    key={idx}
                    style={{
                      color: colorHex,
                      opacity: opacityPct / 100,
                      fontSize: `${Math.max(10, Math.round(previewScaleFontPx * 0.52))}px`,
                      transform: 'rotate(-35deg)',
                    }}
                    className="max-w-full truncate font-sans font-extrabold tracking-wide select-none"
                  >
                    {previewDisplayText}
                  </span>
                ))}
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Right: Watermark Configuration Controls */}
      <div className="rounded-xl border border-slate-200 bg-white p-5 sm:p-6 dark:border-slate-800 dark:bg-[#131A26]">
        <h2 className="text-base font-bold text-slate-900 dark:text-white">
          {t('Watermark Settings')}
        </h2>
        <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">
          {t('Text is stamped natively across pages and automatically adapts to rotated PDFs.')}
        </p>

        <div className="mt-5 space-y-5">
          {/* Watermark Text */}
          <div>
            <label
              htmlFor="watermark-text-input"
              className="block text-xs font-semibold text-slate-700 dark:text-slate-200"
            >
              {t('Watermark Text')}
            </label>
            <input
              id="watermark-text-input"
              type="text"
              value={text}
              onChange={(e) => setText(e.target.value)}
              placeholder={t('e.g. CONFIDENTIAL or DRAFT')}
              className="mt-1.5 h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm font-medium text-slate-900 focus:border-rose-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-white"
            />
            <div className="mt-2 flex flex-wrap gap-1.5">
              {QUICK_WATERMARK_TEXTS.map((preset) => (
                <button
                  key={preset}
                  type="button"
                  onClick={() => setText(preset)}
                  className={`rounded-md border px-2.5 py-1 text-[11px] font-semibold transition-colors ${
                    text.trim().toUpperCase() === preset
                      ? 'border-rose-500 bg-rose-50 text-rose-700 dark:border-rose-500 dark:bg-rose-950/40 dark:text-rose-300'
                      : 'border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                  }`}
                >
                  {preset}
                </button>
              ))}
            </div>
          </div>

          {/* Style */}
          <div>
            <span className="block text-xs font-semibold text-slate-700 dark:text-slate-200">
              {t('Watermark Style')}
            </span>
            <div className="mt-1.5 grid grid-cols-1 gap-3 sm:grid-cols-2">
              <button
                type="button"
                aria-pressed={style === 'diagonal'}
                onClick={() => setStyle('diagonal')}
                className={`flex items-start gap-3 rounded-xl border p-3.5 text-left transition-colors ${
                  style === 'diagonal'
                    ? 'border-rose-600 bg-rose-50/70 dark:border-rose-500 dark:bg-rose-950/30'
                    : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:hover:bg-slate-800'
                }`}
              >
                <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400">
                  <Slash className="h-4 w-4" aria-hidden="true" />
                </div>
                <div>
                  <div className="text-xs font-bold text-slate-900 dark:text-white">
                    {t('Diagonal Center 45°')}
                  </div>
                  <div className="mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
                    {t('Single bold stamp across page center')}
                  </div>
                </div>
              </button>

              <button
                type="button"
                aria-pressed={style === 'tiled'}
                onClick={() => setStyle('tiled')}
                className={`flex items-start gap-3 rounded-xl border p-3.5 text-left transition-colors ${
                  style === 'tiled'
                    ? 'border-rose-600 bg-rose-50/70 dark:border-rose-500 dark:bg-rose-950/30'
                    : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:hover:bg-slate-800'
                }`}
              >
                <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-white text-rose-600 shadow-xs dark:bg-slate-800 dark:text-rose-400">
                  <Grid className="h-4 w-4" aria-hidden="true" />
                </div>
                <div>
                  <div className="text-xs font-bold text-slate-900 dark:text-white">
                    {t('Tiled Grid')}
                  </div>
                  <div className="mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
                    {t('Repeating pattern across the full page')}
                  </div>
                </div>
              </button>
            </div>
          </div>

          {/* Opacity & Font Size */}
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            <div>
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-200">
                <label htmlFor="watermark-opacity-slider">{t('Opacity')}</label>
                <span className="font-mono tabular-nums text-rose-600 dark:text-rose-400">
                  {opacityPct}%
                </span>
              </div>
              <input
                id="watermark-opacity-slider"
                type="range"
                min={10}
                max={60}
                step={5}
                value={opacityPct}
                onChange={(e) => setOpacityPct(Number(e.target.value))}
                className="mt-2 h-2 w-full cursor-pointer accent-rose-600"
              />
              <div className="mt-1 flex justify-between text-[11px] text-slate-400 tabular-nums">
                <span>10%</span>
                <span>60%</span>
              </div>
            </div>

            <div>
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-200">
                <label htmlFor="watermark-fontsize-slider">{t('Font Size')}</label>
                <span className="font-mono tabular-nums text-rose-600 dark:text-rose-400">
                  {fontSize} pt
                </span>
              </div>
              <input
                id="watermark-fontsize-slider"
                type="range"
                min={16}
                max={120}
                step={2}
                value={fontSize}
                onChange={(e) => setFontSize(Number(e.target.value))}
                className="mt-2 h-2 w-full cursor-pointer accent-rose-600"
              />
              <div className="mt-1 flex justify-between text-[11px] text-slate-400 tabular-nums">
                <span>16 pt</span>
                <span>120 pt</span>
              </div>
            </div>
          </div>

          {/* Color */}
          <div>
            <span className="block text-xs font-semibold text-slate-700 dark:text-slate-200">
              {t('Color')}
            </span>
            <div className="mt-1.5 flex flex-wrap gap-2">
              {WATERMARK_COLOR_CHOICES.map((c) => {
                const active = colorHex === c.hex;
                return (
                  <button
                    key={c.id}
                    type="button"
                    aria-pressed={active}
                    onClick={() => setColorHex(c.hex)}
                    className={`inline-flex items-center gap-2 rounded-lg border px-3 py-2 text-xs font-semibold transition-colors ${
                      active
                        ? 'border-rose-600 bg-rose-50 text-slate-900 dark:border-rose-500 dark:bg-rose-950/30 dark:text-white'
                        : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                    }`}
                  >
                    <span
                      className="h-3 w-3 rounded-full"
                      style={{ backgroundColor: c.hex }}
                      aria-hidden="true"
                    />
                    {c.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Skip Cover Page Toggle */}
          <label className="flex cursor-pointer items-center justify-between gap-3 rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 dark:border-slate-700 dark:bg-slate-900">
            <div>
              <div className="text-xs font-semibold text-slate-800 dark:text-slate-200">
                {t('Skip Cover Page (Page 1)')}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400">
                {t('Keep Page 1 clean and watermark pages 2 onward')}
              </div>
            </div>
            <input
              type="checkbox"
              checked={skipCoverPage}
              onChange={(e) => setSkipCoverPage(e.target.checked)}
              className="h-4 w-4 rounded accent-rose-600"
            />
          </label>

          {error && (
            <div
              role="alert"
              className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800 dark:border-rose-900/80 dark:bg-rose-950/40 dark:text-rose-200"
            >
              {error}
            </div>
          )}

          {processing && (
            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-xs font-medium text-slate-600 dark:text-slate-300">
                <span>{statusMsg}</span>
                <span className="font-mono tabular-nums text-rose-600 dark:text-rose-400">
                  {progress}%
                </span>
              </div>
              <div className="h-2 w-full overflow-hidden rounded-full bg-slate-100 dark:bg-slate-800">
                <div
                  className="h-full rounded-full bg-rose-600 transition-all duration-150"
                  style={{ width: `${Math.max(4, progress)}%` }}
                />
              </div>
            </div>
          )}

          <button
            type="button"
            onClick={() => void handleApply()}
            disabled={processing || !text.trim()}
            className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-rose-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-rose-700 disabled:opacity-50 transition-colors shadow-xs"
          >
            {processing ? (
              <Droplets className="h-4 w-4 animate-pulse" aria-hidden="true" />
            ) : (
              <ShieldCheck className="h-4 w-4" aria-hidden="true" />
            )}
            {t('Apply Watermark')}
          </button>
        </div>
      </div>
    </div>
  );
};
