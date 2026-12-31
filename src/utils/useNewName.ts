import { type Dispatch, type SetStateAction, useState } from 'react';
import { cleanName } from './renameFile';

/** A typed name for the result of one file. The file itself stays the same, so that nothing has to be opened again. */
export function useNewName<T extends { fileName: string }>(file: File | null, setResult: Dispatch<SetStateAction<T | null>>) {
  const [renamed, setRenamed] = useState<{ file: File; name: string } | null>(null);
  const newName = renamed?.file === file ? renamed?.name : undefined;
  return {
    shownName: newName ?? file?.name ?? '',
    /** The result under the typed name, if there is one. */
    named: (output: T): T => (newName ? { ...output, fileName: newName } : output),
    /** `from` is the name that was on show while typing. */
    rename: (from: string, typed: string) => {
      const name = cleanName(from, typed);
      if (!name || !file) return;
      setRenamed({ file, name });
      setResult((now) => now && { ...now, fileName: name });
    },
  };
}
