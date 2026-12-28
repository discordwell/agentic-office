// The words that a join has to answer for: what `theirs` put in stands in the file made, or in a clash, or in a note, and
// what `now` had stands there still, but for what `theirs` took out. It is counted from the changes alone, so that a fault
// of how one was carried over cannot hide itself.
import type { Refusal } from "../types.ts";
import type { Barred } from "./barred.ts";
import { refuse } from "./said.ts";
import type { PdfChange } from "./types.ts";

type Texts = Pick<PdfChange, "part" | "was" | "now" | "held" | "holds" | "followed">;

const wordsIn = (text: string | null): string[] => text?.match(/[\p{L}\p{N}]+/gu) ?? [];
/** The words that somebody reads in a line, before or now: of a field what it shows, of a mark what it says, of a page nothing, as its line is ao's. */
function wordsOf(c: Texts, side: "was" | "now"): string[] {
  const text = c[side];
  if (c.part === "fields") return wordsIn((side === "was" ? c.held : c.holds)?.shown ?? null);
  return wordsIn(text === null || c.part === "pages" ? null : c.part === "marks" ? text.slice(text.indexOf(": ") + 1) : text);
}

/** How many more of each word there are after the changes than before; fewer are below zero. */
function gained(changes: readonly Texts[]): Map<string, number> {
  const out = new Map<string, number>();
  for (const c of changes) {
    for (const w of wordsOf(c, "now")) out.set(w, (out.get(w) ?? 0) + 1);
    for (const w of wordsOf(c, "was")) out.set(w, (out.get(w) ?? 0) - 1);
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
  /** Of these the ones that a clash says stood in `now`. */
  readonly stood: readonly (string | null)[];
}

/**
 * Why the file made is not given: words that `theirs` put in are not in it, or words of `now` are gone that `theirs` did
 * not take out, though nothing says so; null where all are there or told. `barred`: words that are to be read nowhere,
 * here either.
 */
export function unanswered({ did, mine, made, told, stood }: Counted, barred: Pick<Barred, "says">): Refusal | null {
  const [theirs, now, file] = [gained(did), gained(mine), gained(made)];
  const [named, clashed] = [told, stood].map((all) => new Set(all.flatMap(wordsIn))) as [Set<string>, Set<string>];
  const lost = [...theirs].flatMap(([w, n]) => (n > 0 && !named.has(w) && (file.get(w) ?? 0) + Math.max(0, now.get(w) ?? 0) < n ? [w] : []));
  // What follows from a change, as a sum does, has another value and lost none.
  const gone = [...gained(made.filter((c) => c.followed !== true))].flatMap(([w, n]) => (n < 0 && !clashed.has(w) && n < Math.min(0, theirs.get(w) ?? 0) ? [w] : []));
  const some = (words: readonly string[]): string => {
    const open = words.filter((w) => !barred.says(w));
    return open.length === 0 ? "a word" : open.slice(0, 5).map((w) => `"${w}"`).join(", ");
  };
  const what = lost.length > 0 ? `${some(lost)}, which \`theirs\` wrote` : `${some(gone)}, which \`now\` has and \`theirs\` did not take out`;
  if (lost.length + gone.length === 0) return null;
  return { ...refuse(null, "words_lost", `The file made would not have ${what}, and nothing would say so: a fault of ao and not of the files`), words: [...lost, ...gone].filter((w) => !barred.says(w)) };
}
