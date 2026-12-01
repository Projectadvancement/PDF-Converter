import test from 'node:test';
import assert from 'node:assert/strict';
import {
  OFFLINE_UPDATE_MESSAGE,
  UP_TO_DATE_MESSAGE,
  detectStandaloneMode,
  resolveUpdateCheckOutcome,
} from './pwaUpdate';

test('detectStandaloneMode returns true when display-mode standalone matches', () => {
  assert.equal(
    detectStandaloneMode({
      matchMedia: (q) => ({ matches: q === '(display-mode: standalone)' }),
      navigator: { standalone: false },
    }),
    true
  );
});

test('detectStandaloneMode returns true when navigator.standalone is true (iOS)', () => {
  assert.equal(
    detectStandaloneMode({
      matchMedia: () => ({ matches: false }),
      navigator: { standalone: true },
    }),
    true
  );
});

test('detectStandaloneMode returns false in normal browser tab (Website mode)', () => {
  assert.equal(
    detectStandaloneMode({
      matchMedia: () => ({ matches: false }),
      navigator: { standalone: false },
    }),
    false
  );
});

test('resolveUpdateCheckOutcome returns offline when offline even if waiting SW exists', () => {
  const outcome = resolveUpdateCheckOutcome({
    isOnline: false,
    registration: { waiting: { state: 'installed' } },
    needRefreshSignal: true,
  });
  assert.equal(outcome, 'offline');
  assert.equal(
    OFFLINE_UPDATE_MESSAGE,
    'You are offline — running on your saved local version.'
  );
});

test('resolveUpdateCheckOutcome returns update-ready when waiting SW exists online', () => {
  const outcome = resolveUpdateCheckOutcome({
    isOnline: true,
    registration: { waiting: { state: 'installed' } },
    needRefreshSignal: false,
  });
  assert.equal(outcome, 'update-ready');
});

test('resolveUpdateCheckOutcome returns update-ready when needRefreshSignal is true online', () => {
  const outcome = resolveUpdateCheckOutcome({
    isOnline: true,
    registration: null,
    needRefreshSignal: true,
  });
  assert.equal(outcome, 'update-ready');
});

test('resolveUpdateCheckOutcome returns up-to-date when online and no waiting SW exists', () => {
  const outcome = resolveUpdateCheckOutcome({
    isOnline: true,
    registration: { waiting: null, installing: null },
    needRefreshSignal: false,
  });
  assert.equal(outcome, 'up-to-date');
  assert.equal(UP_TO_DATE_MESSAGE, 'You are already on the latest version.');
});
