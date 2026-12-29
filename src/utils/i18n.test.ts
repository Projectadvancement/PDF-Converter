import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import test from 'node:test';
import { fillPhrase, prefersVietnamese } from './i18n';
import { VIETNAMESE } from './vietnamese';

test('only a Vietnamese browser gets Vietnamese', () => {
  for (const language of ['vi', 'vi-VN', 'VI-vn']) assert.equal(prefersVietnamese(language), true);
  for (const language of ['en-US', 'de', 'vie-x', '', undefined]) assert.equal(prefersVietnamese(language), false);
});

test('fills in names exactly as written, even odd file names', () => {
  assert.equal(fillPhrase('Bỏ {name} ({n})', { name: '$& {n}.pdf', n: 2 }), 'Bỏ $& {n}.pdf (2)');
});

test('every Vietnamese phrase keeps the same {names} and bold marks as the English', () => {
  const marks = (text: string) => [...new Set(text.match(/\{\w+\}/g) ?? [])].sort().join();
  for (const [english, vietnamese] of Object.entries(VIETNAMESE)) {
    assert.ok(vietnamese.trim(), english);
    assert.equal(marks(vietnamese), marks(english), english);
    assert.equal(vietnamese.split('**').length % 2, 1, english);
  }
});

test('every phrase is still used by the app', () => {
  const files = readdirSync('src', { recursive: true, encoding: 'utf8' }).filter(
    (name) => /\.tsx?$/.test(name) && !/test|vietnamese/.test(name)
  );
  const code = files.map((name) => readFileSync(`src/${name}`, 'utf8')).join('\n');
  for (const phrase of Object.keys(VIETNAMESE)) {
    const quoted = [`'${phrase.replaceAll("'", "\\'")}'`, JSON.stringify(phrase)];
    assert.ok(quoted.some((text) => code.includes(text)), `not used: ${phrase}`);
  }
});
