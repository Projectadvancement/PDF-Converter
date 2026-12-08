import test from 'node:test';
import assert from 'node:assert/strict';
import { buildStandaloneInstallUrl, resolveSharedAppUrl } from './appUrls';

test('resolveSharedAppUrl preserves GitHub Pages subpath basePath', () => {
  const result = resolveSharedAppUrl('https://anhkhoi.github.io', '/pdf-converter/');
  assert.equal(result, 'https://anhkhoi.github.io/pdf-converter/');
});

test('resolveSharedAppUrl keeps localhost or custom origins intact', () => {
  assert.equal(resolveSharedAppUrl('http://localhost:3000'), 'http://localhost:3000');
  assert.equal(resolveSharedAppUrl('https://pdfconverter.app/'), 'https://pdfconverter.app');
});

test('buildStandaloneInstallUrl appends install query parameter cleanly with basePath', () => {
  assert.equal(
    buildStandaloneInstallUrl('https://example.com/'),
    'https://example.com/?install=1'
  );
  assert.equal(
    buildStandaloneInstallUrl('https://anhkhoi.github.io', '/pdf-converter/'),
    'https://anhkhoi.github.io/pdf-converter/?install=1'
  );
});
