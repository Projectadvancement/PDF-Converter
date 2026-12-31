import assert from 'node:assert/strict';
import { test } from 'node:test';
import { keepWorkingWhileHidden } from './keepWorking';

/** A window whose own timers and frames never fire, as good as a hidden one. */
function makeWindow() {
  let id = 0;
  const asked: (() => void)[] = [];
  let onChange = () => {};
  const document = { hidden: false, addEventListener: (_: string, run: () => void) => void (onChange = ((before) => () => (before(), run()))(onChange)) };
  class Channel {
    port1 = { onmessage: () => {} };
    port2 = { postMessage: () => queueMicrotask(() => this.port1.onmessage()) };
  }
  const view = {
    document,
    performance,
    MessageChannel: Channel,
    setTimeout: (run: () => void) => (asked.push(run), ++id),
    clearTimeout: (_id: number) => {},
    requestAnimationFrame: (run: () => void) => (asked.push(run), ++id),
    cancelAnimationFrame: (_id: number) => {},
  };
  keepWorkingWhileHidden(view as unknown as Window & typeof globalThis);
  return { view, asked, setHidden: (hidden: boolean) => ((document.hidden = hidden), onChange()) };
}
const settle = () => new Promise((resolve) => setImmediate(resolve));

test('rests and drawing go on while the app is hidden, each one once', async () => {
  const { view, asked, setHidden } = makeWindow();
  const seen: string[] = [];
  const say = (word: string) => () => void seen.push(word);
  view.requestAnimationFrame(say('frame asked while shown'));
  view.setTimeout(say('rest'));
  await settle();
  assert.deepEqual(seen, []);
  setHidden(true);
  await settle();
  view.requestAnimationFrame(say('frame asked while hidden'));
  view.clearTimeout(view.setTimeout(say('cleared')));
  view.cancelAnimationFrame(view.requestAnimationFrame(say('cancelled')));
  (view.setTimeout as (run: () => void, delay: number) => number)(say('real wait'), 500);
  await settle();
  const all = ['rest', 'frame asked while shown', 'frame asked while hidden'];
  assert.deepEqual(seen, all);
  setHidden(false);
  asked.slice(0, -1).forEach((run) => run()); // The browser's own timers and frames come late.
  assert.deepEqual(seen, all);
});
