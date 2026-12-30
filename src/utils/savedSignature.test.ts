import assert from 'node:assert/strict';
import { test } from 'node:test';
import { forgetSignature, loadSignature, saveSignature } from './savedSignature';

const store = new Map<string, string>();
const localStorage = {
  getItem: (key: string) => store.get(key) ?? null,
  setItem: (key: string, value: string) => void store.set(key, value),
  removeItem: (key: string) => void store.delete(key),
};
(globalThis as { window?: unknown }).window = { localStorage };

test('a signature comes back exactly as it was saved, until it is forgotten', () => {
  assert.equal(loadSignature(), null);
  const signature = { pngBytes: Uint8Array.from({ length: 70_000 }, (_, i) => i % 256), aspectRatio: 2.5 };
  assert.equal(saveSignature(signature), true);
  assert.deepEqual(loadSignature(), signature);
  forgetSignature();
  assert.equal(loadSignature(), null);
  assert.equal(store.size, 0);
});

test('damaged or blocked storage counts as no signature', () => {
  for (const value of ['{', 'null', '{"png":"x","aspectRatio":1}', '{"png":"data:image/png;base64,","aspectRatio":1}']) {
    store.set('pdfconverter-signature', value);
    assert.equal(loadSignature(), null, value);
  }
  (globalThis as { window?: unknown }).window = {
    get localStorage(): never {
      throw new Error('blocked');
    },
  };
  assert.equal(loadSignature(), null);
  assert.equal(saveSignature({ pngBytes: new Uint8Array([1]), aspectRatio: 1 }), false);
  forgetSignature();
});
