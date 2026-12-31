/** Waits that end after `start` says so, or right away while the app is hidden. */
function makeWait(view: Window, soon: (run: () => void) => void, start: (run: () => void) => number, stop: (id: number) => void) {
  const waiting = new Map<number, () => void>();
  view.document.addEventListener('visibilitychange', () => {
    if (view.document.hidden) waiting.forEach(soon);
  });
  return {
    begin(run: () => void): number {
      const id = start(() => finish());
      const finish = () => {
        if (!waiting.delete(id)) return;
        stop(id);
        run();
      };
      waiting.set(id, finish);
      if (view.document.hidden) soon(finish);
      return id;
    },
    end(id: number) {
      waiting.delete(id);
      stop(id);
    },
  };
}

/**
 * Lets long jobs go on while the app is behind another window or tab. Browsers then stop drawing and slow down
 * timers, and the PDF libraries rest with both. Those rests end through a message instead, which is not slowed down.
 */
export function keepWorkingWhileHidden(view: Window & typeof globalThis) {
  const { port1, port2 } = new view.MessageChannel();
  const ready: (() => void)[] = [];
  port1.onmessage = () => ready.shift()?.();
  const soon = (run: () => void) => {
    ready.push(run);
    port2.postMessage(null);
  };

  const [setTimer, clearTimer] = [view.setTimeout.bind(view), view.clearTimeout.bind(view)];
  const rests = makeWait(view, soon, (run) => setTimer(run, 0), clearTimer);
  view.setTimeout = ((run: TimerHandler, delay?: number, ...args: unknown[]) =>
    typeof run === 'function' && !delay ? rests.begin(() => run(...args)) : setTimer(run, delay, ...args)) as typeof view.setTimeout;
  view.clearTimeout = (id) => rests.end(id as number);

  const frames = makeWait(view, soon, view.requestAnimationFrame.bind(view), view.cancelAnimationFrame.bind(view));
  view.requestAnimationFrame = (run) => frames.begin(() => run(view.performance.now()));
  view.cancelAnimationFrame = frames.end;
}
