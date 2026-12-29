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
