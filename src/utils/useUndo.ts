import { useCallback, useState } from 'react';

const MAX_STEPS = 100;

interface History<Item> {
  now: Item[];
  past: Item[][];
  /** What the last change belonged to, such as one drag. */
  group?: object;
}

const isSame = (a: unknown[], b: unknown[]) => a.length === b.length && a.every((item, i) => item === b[i]);

/** A list that can go back to how it was. */
export function useUndo<Item>() {
  const [{ now, past }, setHistory] = useState<History<Item>>({ now: [], past: [] });

  /** Changes in a row with the same `group` count as one step. */
  const change = useCallback(
    (next: (prev: Item[]) => Item[], group?: object) =>
      setHistory((prev) => ({
        now: next(prev.now),
        past: group && group === prev.group ? prev.past : [...prev.past.slice(1 - MAX_STEPS), prev.now],
        group,
      })),
    []
  );
  /** Changes the list and every earlier step alike, for what should not come back. */
  const changeAll = useCallback(
    (next: (prev: Item[]) => Item[]) =>
      setHistory((prev) => {
        const steps = [...prev.past, prev.now].map(next);
        const left = steps.filter((step, i) => i === steps.length - 1 || !isSame(step, steps[i + 1]));
        return { now: left[left.length - 1], past: left.slice(0, -1) };
      }),
    []
  );
  /** Starts fresh with this list. */
  const reset = useCallback((list: Item[] = []) => setHistory({ now: list, past: [] }), []);
  /** Goes one step back, and gives the list as it is then. */
  const undo = (): Item[] | undefined => {
    const step = past.at(-1);
    if (step) setHistory({ now: step, past: past.slice(0, -1) });
    return step;
  };
  return { list: now, canUndo: past.length > 0, change, changeAll, reset, undo };
}

/** The page to show after going back: this one if something changed on it, or else the first that did. */
export function pageOfChange<Item extends { pageNumber: number }>(before: Item[], after: Item[], current: number): number {
  const [had, has] = [new Set(before), new Set(after)];
  const pages = [...before.filter((item) => !has.has(item)), ...after.filter((item) => !had.has(item))].map(
    ({ pageNumber }) => pageNumber
  );
  return pages.length === 0 || pages.includes(current) ? current : pages.reduce((a, b) => Math.min(a, b));
}
