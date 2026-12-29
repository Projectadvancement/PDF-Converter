import test from 'node:test';
import assert from 'node:assert/strict';
import {
  COMPRESSION_PRESETS,
  DEFAULT_COMPRESSION_LEVEL,
  PDF_BASE_DPI,
  chooseBestCompressedCandidate,
  getCompressionPreset,
} from './compressionPresets';

test('COMPRESSION_PRESETS exposes the 4 required presets with Balanced as default', () => {
  assert.equal(DEFAULT_COMPRESSION_LEVEL, 'balanced');
  assert.deepEqual(
    COMPRESSION_PRESETS.map((p) => ({
      id: p.id,
      title: p.title,
      subtitle: p.subtitle,
      dpi: p.dpi,
      jpegQuality: p.jpegQuality,
    })),
    [
      {
        id: 'gentle',
        title: 'Gentle',
        subtitle: 'Gentle change of quality (~230 DPI)',
        dpi: 230,
        jpegQuality: 0.92,
      },
      {
        id: 'balanced',
        title: 'Balanced (Default)',
        subtitle: 'Everyday crisp quality (~200 DPI)',
        dpi: 200,
        jpegQuality: 0.88,
      },
      {
        id: 'strong',
        title: 'Strong',
        subtitle: 'Smaller size for uploads (~150 DPI)',
        dpi: 150,
        jpegQuality: 0.82,
      },
      {
        id: 'compact',
        title: 'Compact',
        subtitle: 'Smallest readable size (~125 DPI)',
        dpi: 125,
        jpegQuality: 0.74,
      },
    ]
  );

  for (const preset of COMPRESSION_PRESETS) {
    assert.ok(Math.abs(preset.scale - preset.dpi / PDF_BASE_DPI) < 1e-9);
  }
  assert.equal(getCompressionPreset('balanced').dpi, 200);
});

test('chooseBestCompressedCandidate picks raster output when it shrinks below original', () => {
  const decision = chooseBestCompressedCandidate({
    originalSize: 1_000_000,
    rasterSize: 620_000,
    repackedSize: 980_000,
  });

  assert.deepEqual(decision, {
    kind: 'raster',
    finalSize: 620_000,
    savedBytes: 380_000,
    savedPercent: 38,
    usedLosslessFallback: false,
  });
});

test('chooseBestCompressedCandidate keeps real text when that is also the smaller file', () => {
  const decision = chooseBestCompressedCandidate({
    originalSize: 1_000_000,
    rasterSize: 620_000,
    repackedSize: 90_000,
  });
  assert.equal(decision.kind, 'repacked');
  assert.equal(decision.savedPercent, 91);
});

test('chooseBestCompressedCandidate gives up real text only for less than half the size', () => {
  const pick = (rasterSize: number) =>
    chooseBestCompressedCandidate({ originalSize: 1_000_000, rasterSize, repackedSize: 900_000, losesDetail: true }).kind;
  assert.equal(pick(600_000), 'repacked');
  assert.equal(pick(400_000), 'raster');
});

test('chooseBestCompressedCandidate falls back to lossless repacked PDF when raster is >= original', () => {
  const equalCase = chooseBestCompressedCandidate({
    originalSize: 50_000,
    rasterSize: 50_000,
    repackedSize: 42_000,
  });
  assert.deepEqual(equalCase, {
    kind: 'repacked',
    finalSize: 42_000,
    savedBytes: 8_000,
    savedPercent: 16,
    usedLosslessFallback: true,
  });

  const largerCase = chooseBestCompressedCandidate({
    originalSize: 20_000,
    rasterSize: 95_000,
    repackedSize: 18_000,
  });
  assert.deepEqual(largerCase, {
    kind: 'repacked',
    finalSize: 18_000,
    savedBytes: 2_000,
    savedPercent: 10,
    usedLosslessFallback: true,
  });
});

test('chooseBestCompressedCandidate never returns a larger file even if repacked also grows', () => {
  const decision = chooseBestCompressedCandidate({
    originalSize: 1_800,
    rasterSize: 48_000,
    repackedSize: 1_950,
  });

  assert.deepEqual(decision, {
    kind: 'original',
    finalSize: 1_800,
    savedBytes: 0,
    savedPercent: 0,
    usedLosslessFallback: true,
  });
});
