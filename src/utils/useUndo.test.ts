import assert from 'node:assert/strict';
import { test } from 'node:test';
import { pageOfChange } from './useUndo';

test('after Undo, the page with the change is shown', () => {
  const [a, b, c] = [1, 3, 5].map((pageNumber) => ({ pageNumber }));
  assert.equal(pageOfChange([a], [a, b], 1), 3);
  assert.equal(pageOfChange([a, b, c], [a], 5), 5);
  assert.equal(pageOfChange([a, b, c], [a], 1), 3);
  assert.equal(pageOfChange([b], [{ ...b }], 1), 3);
  assert.equal(pageOfChange([a], [a], 4), 4);
});
