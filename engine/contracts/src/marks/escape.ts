// Each one left changes the reading when taken off alone.
import { ESCAPABLE } from "./scan.ts";

/** Takes off, to a fixed point, each backslash whose removal leaves `read` of the text as it was. */
export function minimalEscapes(text: string, read: (text: string) => string): string {
  const want = read(text);
  let out = text;
  let changed = true;
  while (changed) {
    changed = false;
    for (let i = 0; i < out.length; i++) {
      if (out[i] !== "\\" || !ESCAPABLE.has(out[i + 1] ?? "")) continue;
      const candidate = out.slice(0, i) + out.slice(i + 1);
      if (read(candidate) === want) {
        out = candidate;
        changed = true;
      } else i++;
    }
  }
  return out;
}
