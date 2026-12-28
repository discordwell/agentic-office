// The words that a join has to answer for: what `theirs` put in stands in the file made, or in a clash, or in a note. It
// is counted from the changes alone, so that a fault of how one was carried over cannot hide itself.
import type { Telling } from "@agentic-office/service/core/pdf/black";
import type { Refusal } from "../types.ts";
import { refuse } from "./said.ts";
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

export interface Counted {
  /** What `theirs` did to `base`. */
  readonly did: readonly Texts[];
  /** What `now` did to it, which may be the same. */
  readonly mine: readonly Texts[];
  /** What the join did to `now`. */
  readonly made: readonly Texts[];
  /** The texts that a clash or a note names. */
  readonly told: readonly (string | null)[];
}

/**
 * Why the file made is not given: words that `theirs` put in are not in it, though nothing says so; null where all are
 * there or told. `barred`: words that are to be read nowhere, here either.
 */
export function unanswered({ did, mine, made, told }: Counted, barred: Telling): Refusal | null {
  const [theirs, now, file] = [gained(did), gained(mine), gained(made)];
  const named = new Set(told.flatMap((t) => t?.match(/[\p{L}\p{N}]+/gu) ?? []));
  const lost = [...theirs].flatMap(([w, n]) => (n > 0 && !named.has(w) && (file.get(w) ?? 0) + Math.max(0, now.get(w) ?? 0) < n ? [w] : []));
  if (lost.length === 0) return null;
  const words = lost.filter((w) => !barred.by(w));
  const some = words.length === 0 ? "a word" : words.slice(0, 5).map((w) => `"${w}"`).join(", ");
  return { ...refuse(null, "words_lost", `The file made would not have ${some}, which \`theirs\` wrote, and nothing would say so: a fault of ao and not of the files`), words };
}
