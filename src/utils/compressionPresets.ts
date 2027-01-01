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

/** What a size limit tries first, gentlest first. The last step goes below Compact, but everything stays readable. */
export const LIMIT_STEPS: CompressionPreset[] = [
  ...COMPRESSION_PRESETS,
  { ...COMPRESSION_PRESETS[3], dpi: 96, scale: 96 / PDF_BASE_DPI, jpegQuality: 0.6 },
];

/** What comes after that, only once the person agreed: down to a page of about a thousand bytes. */
const EXTREME_STEPS = [
  [90, 0.52], [84, 0.45], [78, 0.4], [72, 0.35], [68, 0.31], [64, 0.28], [60, 0.26], [56, 0.24], [52, 0.22], [48, 0.2], [45, 0.19], [42, 0.18], [39, 0.17],
  [36, 0.16], [33, 0.15], [30, 0.15], [27, 0.15], [24, 0.15], [20, 0.15], [16, 0.15], [12, 0.15], [7, 0.15],
].map(([dpi, jpegQuality]): CompressionPreset => ({ ...COMPRESSION_PRESETS[3], dpi, scale: dpi / PDF_BASE_DPI, jpegQuality }));

export const ALL_STEPS = [...LIMIT_STEPS, ...EXTREME_STEPS];

export const isExtreme = (step: number) => step >= LIMIT_STEPS.length;

/**
 * Adds up how large the file gets at every step at the same time, so that one round over the file is enough.
 * A step that is already over the limit is given up, which makes the rest of the round faster.
 */
export class StepRace {
  /** Steps that can still fit, gentlest first. */
  alive: number[];
  readonly totals: number[] = [];

  constructor(steps: number[], readonly limit: number, startSize: (step: number) => number = () => 0) {
    for (const step of steps) this.totals[step] = startSize(step);
    this.alive = steps;
    this.giveUp();
  }

  add(step: number, bytes: number) {
    this.totals[step] += bytes;
  }

  giveUp() {
    this.alive = this.alive.filter((step) => this.totals[step] <= this.limit);
  }

  /** When the saved file turned out so much larger than the sum. */
  addToAll(bytes: number) {
    for (const step of this.alive) this.totals[step] += bytes;
    this.giveUp();
  }
}

/** "5" or "2,5" typed as a size in MB. */
export function parseSizeLimit(text: string): number | undefined {
  const mb = /^\d*[.,]?\d+$/.test(text.trim()) ? Number(text.trim().replace(',', '.')) : 0;
  return mb > 0 ? mb : undefined;
}

/** Some websites count a million bytes per MB. Aiming for that is safe for all of them. */
export const safeLimitBytes = (limitMb: number) => limitMb * 1_000_000;

/** Windows, this app and most websites count a little more per MB, so that is what decides whether a file fits. */
export const fitsLimit = (size: number, limitMb: number) => size <= limitMb * 1024 * 1024;

/** A size in MB that the person can type as the new limit, rounded up. */
export const roundUpMb = (bytes: number): number => {
  const mb = bytes / 1_000_000;
  const unit = mb < 1 ? 20 : mb < 10 ? 2 : 1;
  return Math.ceil(mb * unit) / unit;
};

export function getCompressionPreset(level: CompressionLevel): CompressionPreset {
  return (
    COMPRESSION_PRESETS.find((preset) => preset.id === level) ??
    COMPRESSION_PRESETS[1]
  );
}

/** Whole numbers, but never 100 while the file still has a size: from 99 on one more digit, rounded down. */
export function percentSaved(savedBytes: number, originalSize: number): number {
  if (originalSize <= 0) return 0;
  const percent = (savedBytes / originalSize) * 100;
  return percent < 99 ? Math.round(percent) : Math.min(99.9, Math.floor(percent * 10) / 10);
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
    const savedPercent = percentSaved(savedBytes, originalSize);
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
    const savedPercent = percentSaved(savedBytes, originalSize);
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
