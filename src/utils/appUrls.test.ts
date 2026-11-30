import test from 'node:test';
import assert from 'node:assert/strict';
import { buildStandaloneInstallUrl, resolveSharedAppUrl } from './appUrls';

test('resolveSharedAppUrl converts ais-dev preview origin to public ais-pre HTTPS origin', () => {
  const result = resolveSharedAppUrl(
    'https://ais-dev-grwudmj45psjs5opcmmufo-947899281187.asia-northeast1.run.app'
  );
  assert.equal(
    result,
    'https://ais-pre-grwudmj45psjs5opcmmufo-947899281187.asia-northeast1.run.app'
  );
});

test('resolveSharedAppUrl preserves GitHub Pages subpath basePath', () => {
  const result = resolveSharedAppUrl(
    'https://anhkhoi.github.io',
    undefined,
    '/pdf-converter/'
  );
  assert.equal(result, 'https://anhkhoi.github.io/pdf-converter/');
});

test('resolveSharedAppUrl prefers explicit VITE_SHARED_APP_URL when configured', () => {
  const result = resolveSharedAppUrl(
    'https://ais-dev-abc.run.app',
    'https://pdf.example.com/'
  );
  assert.equal(result, 'https://pdf.example.com');
});

test('resolveSharedAppUrl keeps localhost or custom origins intact', () => {
  assert.equal(resolveSharedAppUrl('http://localhost:3000'), 'http://localhost:3000');
  assert.equal(resolveSharedAppUrl('https://pdfconverter.app/'), 'https://pdfconverter.app');
});

test('buildStandaloneInstallUrl appends install query parameter cleanly with basePath', () => {
  assert.equal(
    buildStandaloneInstallUrl('https://ais-dev-123.run.app/'),
    'https://ais-dev-123.run.app/?install=1'
  );
  assert.equal(
    buildStandaloneInstallUrl('https://anhkhoi.github.io', '/pdf-converter/'),
    'https://anhkhoi.github.io/pdf-converter/?install=1'
  );
});
