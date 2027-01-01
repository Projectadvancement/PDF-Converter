import test from 'node:test';
import assert from 'node:assert/strict';
import {
  COMPRESSION_PRESETS,
  DEFAULT_COMPRESSION_LEVEL,
  PDF_BASE_DPI,
  ALL_STEPS,
  LIMIT_STEPS,
  StepRace,
  chooseBestCompressedCandidate,
  fitsLimit,
  getCompressionPreset,
  isExtreme,
  parseSizeLimit,
  percentSaved,
  roundUpMb,
  safeLimitBytes,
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

test('a size limit is read with a point or a comma, and nonsense is refused', () => {
  assert.deepEqual(['5', ' 2,5 ', '0.5', '.5'].map(parseSizeLimit), [5, 2.5, 0.5, 0.5]);
  for (const text of ['', '0', '-3', '5 MB', '1.2.3', 'abc', '1e3']) assert.equal(parseSizeLimit(text), undefined, text);
});

test('what the app aims for always counts as fitting', () => {
  assert.ok(fitsLimit(safeLimitBytes(5), 5));
  assert.ok(!fitsLimit(5.01 * 1024 * 1024, 5));
});

test('all steps of a size limit run at once, and those over the limit are given up', () => {
  const race = new StepRace([0, 1, 2], 100, (step) => (step === 0 ? 101 : 10));
  assert.deepEqual(race.alive, [1, 2]);
  race.add(1, 80);
  race.add(2, 20);
  race.giveUp();
  assert.deepEqual(race.alive, [1, 2]);
  race.addToAll(15);
  assert.deepEqual(race.alive, [2]);
  race.addToAll(60);
  assert.deepEqual(race.alive, []);
});

test('every step is smaller than the one before, and the extreme ones come last', () => {
  assert.ok(ALL_STEPS.every(({ dpi, jpegQuality }, at) => at === 0 || (dpi < ALL_STEPS[at - 1].dpi && jpegQuality <= ALL_STEPS[at - 1].jpegQuality)));
  assert.ok(!isExtreme(LIMIT_STEPS.length - 1) && isExtreme(LIMIT_STEPS.length));
});

test('a suggested limit is never smaller than what the file needs', () => {
  assert.deepEqual([120_000, 190_001, 1_200_000, 12_300_000].map(roundUpMb), [0.15, 0.2, 1.5, 13]);
});

test('the saved share never says 100% while the file still has a size', () => {
  const shares = [[347.15, 348.8], [99_999, 100_000], [99.04, 100], [98.6, 100], [27.2, 100], [0, 100], [5, 0]];
  assert.deepEqual(shares.map(([saved, size]) => percentSaved(saved, size)), [99.5, 99.9, 99, 99, 27, 0, 0]);
});
