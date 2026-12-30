import assert from 'node:assert/strict';
import { test } from 'node:test';
import { isUpdateNoticeOff, setUpdateNoticeOff } from './updateNotice';

function useStorage(localStorage: unknown) {
  Object.defineProperty(globalThis, 'window', { value: { localStorage }, configurable: true });
}

test('the update notice stays off once chosen, until a new installation turns it on again', () => {
  const saved = new Map<string, string>();
  useStorage({
    getItem: (key: string) => saved.get(key) ?? null,
    setItem: (key: string, value: string) => saved.set(key, value),
    removeItem: (key: string) => saved.delete(key),
  });
  assert.equal(isUpdateNoticeOff(), false);
  setUpdateNoticeOff(true);
  assert.equal(isUpdateNoticeOff(), true);
  setUpdateNoticeOff(false);
  assert.equal(isUpdateNoticeOff(), false);
});

test('blocked storage does not break the update notice', () => {
  useStorage({
    getItem() { throw new Error('blocked'); },
    setItem() { throw new Error('blocked'); },
    removeItem() { throw new Error('blocked'); },
  });
  setUpdateNoticeOff(true);
  setUpdateNoticeOff(false);
  assert.equal(isUpdateNoticeOff(), false);
});
