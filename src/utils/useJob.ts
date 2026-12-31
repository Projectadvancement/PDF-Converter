import { useEffect, useRef, useState } from 'react';
import { errorText, JobStopped } from './errorText';
import { type Trouble, troublesOf } from './fileTrouble';

export type Report = (pct: number, msg: string) => void;

/** One long job at a time on these files, which the person can stop. A stopped job changes nothing any more. */
export function useJob(setError: (message: string | null, troubles?: Trouble[]) => void, files: File[]) {
  const [step, setStep] = useState({ progress: 0, statusMsg: '' });
  const [processing, setProcessing] = useState(false);
  const running = useRef<object | null>(null);

  const cancel = () => {
    running.current = null;
    setProcessing(false);
  };
  // Leaving the tool stops its job too, because nobody could reach the result.
  useEffect(() => () => void (running.current = null), []);

  const run = async <Output>(
    firstStep: string,
    work: (report: Report) => Promise<Output>,
    onDone: (output: Output) => void,
    failed: string
  ) => {
    const job = {};
    running.current = job;
    setStep({ progress: 5, statusMsg: firstStep });
    setProcessing(true);
    setError(null);
    try {
      const output = await work((progress, statusMsg) => {
        if (running.current !== job) throw new JobStopped();
        setStep({ progress, statusMsg });
      });
      if (running.current === job) onDone(output);
    } catch (err) {
      if (running.current === job) setError(errorText(err, failed), troublesOf(files, err));
    } finally {
      if (running.current === job) cancel();
    }
  };

  return { processing, ...step, run, cancel };
}
