// The folders for scripts and scratch files, as an answer of ao names them, removed with a test's other files.
import { rmSync } from "node:fs";

const named = new Set<string>();

/** Removes every scratch folder the answers below named. */
export function removeScratch(): void {
  for (const dir of named) rmSync(dir, { recursive: true, force: true });
  named.clear();
}

/** The scratch folder an answer names, by its full path. */
export function scratchNamed(text: string): string {
  const [, place] = /(\/\S*\/ao-work-[0-9a-f]+)\//u.exec(text) ?? [];
  if (place === undefined) throw new Error(`no scratch folder of ao's is named in:\n${text}`);
  named.add(place);
  return place;
}
