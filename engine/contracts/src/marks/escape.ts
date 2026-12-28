// Each one left changes the reading when taken off alone.
import { unmarked } from "./page-end.ts";
import { ESCAPABLE } from "./scan.ts";

/**
 * What a line was read as, as JSON, to compare two that are shown: that a backslash makes the number or the dash at its
 * start words matters where a person types it.
 */
export const asShown = (read: string): string => read.replaceAll(',"signs":true', "");

/** Takes off, to a fixed point, each backslash whose removal leaves `read` of the text as it was, and makes no page's mark. */
export function minimalEscapes(text: string, read: (text: string) => string): string {
  if (!text.includes("\\")) return text;
  const want = asShown(read(text));
  return leastEscaped(text, (candidate) => asShown(read(candidate)) === want);
}

/** As minimalEscapes, by whether a text without one more backslash reads as `text` does. */
export function leastEscaped(text: string, same: (candidate: string) => boolean): string {
  let out = text;
  let changed = true;
  while (changed) {
    changed = false;
    for (let i = out.indexOf("\\"); i >= 0; i = out.indexOf("\\", i)) {
      if (!ESCAPABLE.has(out[i + 1] ?? "")) {
        i++;
        continue;
      }
      const candidate = out.slice(0, i) + out.slice(i + 1);
      if (same(candidate) && unmarked(candidate) === candidate) {
        out = candidate;
        changed = true;
        i++;
      } else i += 2;
    }
  }
  return out;
}
