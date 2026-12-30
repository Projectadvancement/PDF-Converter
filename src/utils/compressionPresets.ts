import { t } from './i18n';

export type CompressionLevel = 'gentle' | 'balanced' | 'strong' | 'compact';

export const PDF_BASE_DPI = 72;

export const DEFAULT_COMPRESSION_LEVEL: CompressionLevel = 'balanced';

export interface CompressionPreset {
  id: CompressionLevel;
  title: string;
  subtitle: string;
  dpi: number;
  scale: number;
  jpegQuality: number;
}

export const COMPRESSION_PRESETS: CompressionPreset[] = [
  {
    id: 'gentle',
    title: t('Gentle'),
    subtitle: t('Gentle change of quality (~230 DPI)'),
    dpi: 230,
    scale: 230 / PDF_BASE_DPI,
    jpegQuality: 0.92,
  },
  {
    id: 'balanced',
    title: t('Balanced (Default)'),
    subtitle: t('Everyday crisp quality (~200 DPI)'),
    dpi: 200,
    scale: 200 / PDF_BASE_DPI,
    jpegQuality: 0.88,
  },
  {
    id: 'strong',
    title: t('Strong'),
    subtitle: t('Smaller size for uploads (~150 DPI)'),
    dpi: 150,
    scale: 150 / PDF_BASE_DPI,
    jpegQuality: 0.82,
  },
  {
    id: 'compact',
    title: t('Compact'),
    subtitle: t('Smallest readable size (~125 DPI)'),
    dpi: 125,
    scale: 125 / PDF_BASE_DPI,
    jpegQuality: 0.74,
  },
];

/** What a size limit tries, gentlest first. The last step goes below Compact, for files that fit no other way. */
export const LIMIT_STEPS: CompressionPreset[] = [
  ...COMPRESSION_PRESETS,
  { ...COMPRESSION_PRESETS[3], dpi: 96, scale: 96 / PDF_BASE_DPI, jpegQuality: 0.6 },
];

/** "5" or "2,5" typed as a size in MB. */
export function parseSizeLimit(text: string): number | undefined {
  const mb = /^\d*[.,]?\d+$/.test(text.trim()) ? Number(text.trim().replace(',', '.')) : 0;
  return mb > 0 ? mb : undefined;
}

/** Some websites count a million bytes per MB. Aiming for that is safe for all of them. */
export const safeLimitBytes = (limitMb: number) => limitMb * 1_000_000;

/** Windows, this app and most websites count a little more per MB, so that is what decides whether a file fits. */
export const fitsLimit = (size: number, limitMb: number) => size <= limitMb * 1024 * 1024;

/**
 * The gentlest step whose result fits under `limit`, or else the smallest result there is. Each step is
 * slow, so it starts in the middle: three tries are enough for five steps.
 */
export async function findGentlestFit<T extends { compressedSize: number }>(
  limit: number,
  compress: (step: number, attempt: number) => Promise<T>
): Promise<{ step: number; output: T }> {
  let best: { step: number; output: T } | undefined;
  for (let from = 0, to = LIMIT_STEPS.length - 1, attempt = 0; from <= to; attempt++) {
    const step = (from + to) >> 1;
    const output = await compress(step, attempt);
    const fits = output.compressedSize <= limit;
    if (!best || fits || output.compressedSize < best.output.compressedSize) best = { step, output };
    if (fits) to = step - 1;
    else from = step + 1;
  }
  return best!;
}

export function getCompressionPreset(level: CompressionLevel): CompressionPreset {
  return (
    COMPRESSION_PRESETS.find((preset) => preset.id === level) ??
    COMPRESSION_PRESETS[1]
  );
}

export interface CompressionCandidateDecision {
  kind: 'raster' | 'repacked' | 'original';
  finalSize: number;
  savedBytes: number;
  savedPercent: number;
  usedLosslessFallback: boolean;
}

export function chooseBestCompressedCandidate(params: {
  originalSize: number;
  rasterSize: number;
  repackedSize: number;
  losesDetail?: boolean;
}): CompressionCandidateDecision {
  const { originalSize, rasterSize, repackedSize, losesDetail } = params;

  // Pages as pictures lose their text and sharp drawings, so that version must be clearly smaller.
  if (rasterSize < Math.min(originalSize, repackedSize) * (losesDetail ? 0.5 : 0.9)) {
    const savedBytes = originalSize - rasterSize;
    const savedPercent =
      originalSize > 0 ? Math.round((savedBytes / originalSize) * 100) : 0;
    return {
      kind: 'raster',
      finalSize: rasterSize,
      savedBytes,
      savedPercent,
      usedLosslessFallback: false,
    };
  }

  if (repackedSize <= originalSize) {
    const savedBytes = originalSize - repackedSize;
    const savedPercent =
      originalSize > 0 ? Math.round((savedBytes / originalSize) * 100) : 0;
    return {
      kind: 'repacked',
      finalSize: repackedSize,
      savedBytes,
      savedPercent,
      usedLosslessFallback: true,
    };
  }

  return {
    kind: 'original',
    finalSize: originalSize,
    savedBytes: 0,
    savedPercent: 0,
    usedLosslessFallback: true,
  };
}
