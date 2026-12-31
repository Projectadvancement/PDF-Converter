import assert from 'node:assert/strict';
import test from 'node:test';
import { AppError, errorText } from './errorText';

test('the app shows its own messages, but never the programmer language of a library', () => {
  assert.equal(errorText(new AppError('"a.pdf" is locked.'), 'It failed.'), '"a.pdf" is locked.');
  assert.equal(
    errorText(new TypeError('Contents.push is not a function'), 'It failed.'),
    'It failed. The file may be damaged. Try opening it in another app and saving it again.'
  );
});
