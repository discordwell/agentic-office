// The words that a join has to answer for: what `theirs` put in stands in the file made, or in a clash, or in a note. It
// is counted from the changes alone, so that a fault of how one was carried over cannot hide itself.
import type { PdfChange } from "./types.ts";

type Texts = Pick<PdfChange, "part" | "was" | "now">;

/** The words that somebody reads in a line: of a mark what it says, of a page nothing, as its line is ao's. */
function wordsOf({ part }: Texts, text: string | null): string[] {
  const said = text === null || part === "pages" ? "" : part === "marks" ? text.slice(text.indexOf(": ") + 1) : text;
  return said.match(/[\p{L}\p{N}]+/gu) ?? [];
}

/** How many more of each word there are after the changes than before; fewer are below zero. */
function gained(changes: readonly Texts[]): Map<string, number> {
  const out = new Map<string, number>();
  for (const c of changes) {
    for (const w of wordsOf(c, c.now)) out.set(w, (out.get(w) ?? 0) + 1);
    for (const w of wordsOf(c, c.was)) out.set(w, (out.get(w) ?? 0) - 1);
  }
  return out;
}

/**
 * The words that `theirs` put in and the file made has not, though nothing says so. `did`: what it did to `base`;
 * `mine`: what `now` did to it, which may be the same; `made`: what the join did to `now`; `told`: the texts that a clash
 * or a note names.
 */
export function wordsLost(did: readonly Texts[], mine: readonly Texts[], made: readonly Texts[], told: readonly (string | null)[]): string[] {
  const [theirs, now, file] = [gained(did), gained(mine), gained(made)];
  const named = new Set(told.flatMap((t) => t?.match(/[\p{L}\p{N}]+/gu) ?? []));
  return [...theirs].flatMap(([w, n]) => (n > 0 && !named.has(w) && (file.get(w) ?? 0) + Math.max(0, now.get(w) ?? 0) < n ? [w] : []));
}
