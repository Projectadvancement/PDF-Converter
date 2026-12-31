import assert from 'node:assert/strict';
import { test } from 'node:test';
import { toolsFor } from './toolsFor';

const tools = (...names: string[]) => toolsFor(names.map((name) => ({ name, type: '' }))).join();

test('offers only the tools that can take every file', () => {
  assert.equal(tools('a.pdf'), 'merge,split,compress,convert,protect');
  assert.equal(tools('a.pdf', 'b.PDF'), 'merge,compress,convert');
  assert.equal(tools('photo.jpg'), 'merge,convert');
  assert.equal(tools('photo.jpg', 'letter.docx'), 'merge,convert');
  assert.equal(tools('table.xlsx'), 'convert');
  assert.equal(tools('a.pdf', 'photo.jpg'), 'merge,convert');
  assert.equal(tools('a.pdf', 'table.xlsx'), '');
  assert.equal(tools('song.mp3'), '');
  assert.equal(tools(), '');
});
