import { useState } from 'react';
import type { Trouble } from './fileTrouble';

const NONE: Trouble[] = [];

/** The error a tool shows, and the files behind it, for the tips. */
export function useError() {
  const [state, setState] = useState({ error: null as string | null, troubles: NONE });
  const setError = (error: string | null, troubles = NONE) => setState({ error, troubles });
  /** Keeps the errors that are already there. */
  const addError = (error: string, troubles: Trouble[]) =>
    setState((prev) => ({
      error: [prev.error, error].filter(Boolean).join('\n'),
      troubles: [...prev.troubles, ...troubles],
    }));
  return [state.error, setError, state.troubles, addError] as const;
}
