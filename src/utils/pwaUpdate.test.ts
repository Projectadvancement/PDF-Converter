import test from 'node:test';
import assert from 'node:assert/strict';
import {
  OFFLINE_UPDATE_MESSAGE,
  PINNED_CACHE_NAME,
  UP_TO_DATE_MESSAGE,
  WEBSITE_CACHE_NAME,
  detectStandaloneMode,
  extractAppShellAssetsFromHtml,
  hasServerVersionChanged,
  isInstalledAppRequest,
  resolveUpdateCheckOutcome,
} from './pwaUpdate';

test('cache names distinguish pinned installed cache from website live cache', () => {
  assert.equal(PINNED_CACHE_NAME, 'pinned-app-cache');
  assert.equal(WEBSITE_CACHE_NAME, 'website-live-cache');
});

test('detectStandaloneMode returns true for standalone, iOS standalone, or ?app=1 URL', () => {
  assert.equal(
    detectStandaloneMode({
      matchMedia: (q) => ({ matches: q === '(display-mode: standalone)' }),
      navigator: { standalone: false },
    }),
    true
  );
  assert.equal(
    detectStandaloneMode({
      matchMedia: () => ({ matches: false }),
      navigator: { standalone: true },
    }),
    true
  );
  assert.equal(
    detectStandaloneMode({
      matchMedia: () => ({ matches: false }),
      navigator: { standalone: false },
      location: { search: '?app=1' },
    }),
    true
  );
});

test('detectStandaloneMode returns false in normal browser tab (Website mode)', () => {
  assert.equal(
    detectStandaloneMode({
      matchMedia: () => ({ matches: false }),
      navigator: { standalone: false },
      location: { search: '' },
    }),
    false
  );
});

test('isInstalledAppRequest identifies navigation URLs and client sub-resources with app=1', () => {
  assert.equal(
    isInstalledAppRequest({
      requestUrl: 'https://example.com/?app=1',
      clientUrl: null,
    }),
    true
  );
  assert.equal(
    isInstalledAppRequest({
      requestUrl: 'https://example.com/assets/index-abc.js',
      clientUrl: 'https://example.com/?app=1',
    }),
    true
  );
  assert.equal(
    isInstalledAppRequest({
      requestUrl: 'https://example.com/assets/pdf.worker.mjs',
      clientUrl: 'https://example.com/assets/index-abc.js',
      referrerUrl: 'https://example.com/?app=1',
    }),
    true
  );
  assert.equal(
    isInstalledAppRequest({
      requestUrl: 'https://example.com/assets/index-abc.js',
      clientUrl: 'https://example.com/',
      referrerUrl: 'https://example.com/',
    }),
    false
  );
  assert.equal(
    isInstalledAppRequest({
      requestUrl: 'https://example.com/',
      requestMode: 'navigate',
      clientUrl: 'https://example.com/?app=1',
      referrerUrl: 'https://example.com/?app=1',
    }),
    false
  );
});

test('extractAppShellAssetsFromHtml collects only same-origin shell scripts, stylesheets, icons, and manifest', () => {
  const html = `
    <html>
      <head>
        <link rel="stylesheet" href="./assets/index-v2.css" />
        <link rel="modulepreload" href="./assets/vendor-v2.js" />
        <link rel="icon" href="./icon.svg" />
        <link rel="manifest" href="./manifest.webmanifest" />
        <script type="module" src="./assets/index-v2.js"></script>
        <script src="https://evil.example.com/outside.js"></script>
      </head>
    </html>
  `;
  const assets = extractAppShellAssetsFromHtml(html, 'https://example.github.io/pdf/index.html');
  assert.deepEqual(assets, [
    'https://example.github.io/pdf/assets/index-v2.js',
    'https://example.github.io/pdf/assets/index-v2.css',
    'https://example.github.io/pdf/assets/vendor-v2.js',
    'https://example.github.io/pdf/icon.svg',
    'https://example.github.io/pdf/manifest.webmanifest',
  ]);
});

test('hasServerVersionChanged compares pinned index.html and asset URLs against live server output', () => {
  const v1Html = '<script src="./assets/app-v1.js"></script>';
  const v2Html = '<script src="./assets/app-v2.js"></script>';

  assert.equal(
    hasServerVersionChanged({
      pinnedHtml: v1Html,
      liveHtml: v1Html,
      pinnedAssetUrls: ['https://example.com/assets/app-v1.js'],
      liveAssetUrls: ['https://example.com/assets/app-v1.js'],
    }),
    false
  );

  assert.equal(
    hasServerVersionChanged({
      pinnedHtml: v1Html,
      liveHtml: v2Html,
      pinnedAssetUrls: ['https://example.com/assets/app-v1.js'],
      liveAssetUrls: ['https://example.com/assets/app-v2.js'],
    }),
    true
  );

  assert.equal(
    hasServerVersionChanged({
      pinnedHtml: v1Html,
      liveHtml: v1Html,
      pinnedAssetUrls: ['https://example.com/assets/app-v1.js'],
      liveAssetUrls: [
        'https://example.com/assets/app-v1.js',
        'https://example.com/assets/chunk-new.js',
      ],
    }),
    true
  );
});

test('resolveUpdateCheckOutcome prioritizes offline, then serverUpdateDetected/waiting, else up-to-date', () => {
  assert.equal(
    resolveUpdateCheckOutcome({
      isOnline: false,
      registration: { waiting: { state: 'installed' } },
      needRefreshSignal: true,
      serverUpdateDetected: true,
    }),
    'offline'
  );
  assert.equal(
    OFFLINE_UPDATE_MESSAGE,
    'You are offline — running on your saved local version.'
  );

  assert.equal(
    resolveUpdateCheckOutcome({
      isOnline: true,
      registration: { waiting: null },
      needRefreshSignal: false,
      serverUpdateDetected: true,
    }),
    'update-ready'
  );

  assert.equal(
    resolveUpdateCheckOutcome({
      isOnline: true,
      registration: { waiting: null, installing: null },
      needRefreshSignal: false,
      serverUpdateDetected: false,
    }),
    'up-to-date'
  );
  assert.equal(UP_TO_DATE_MESSAGE, 'You are already on the latest version.');
});

test('an unreachable website is never reported as being on the latest version', () => {
  const unreachable = { isOnline: true, needRefreshSignal: false, serverUpdateDetected: null };
  assert.equal(resolveUpdateCheckOutcome({ ...unreachable, registration: { waiting: null } }), 'check-failed');
  assert.equal(
    resolveUpdateCheckOutcome({ ...unreachable, registration: { waiting: { state: 'installed' } } }),
    'update-ready'
  );
});
