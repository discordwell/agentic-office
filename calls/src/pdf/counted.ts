// The words that a join has to answer for: what `theirs` put in stands in the file made, or in a clash, or in a note, and
// what `now` had stands there still, but for what `theirs` took out. It is counted from the changes alone, so that a fault
// of how one was carried over cannot hide itself.
import type { Refusal } from "../types.ts";
import type { Barred } from "./barred.ts";
import { refuse } from "./said.ts";
import type { PdfChange } from "./types.ts";

type Texts = Pick<PdfChange, "part" | "was" | "now" | "held" | "holds" | "followed">;

/** What the line of a mark says after where it stands, on which words, by whom and when. */
export const saidInMark = (text: string): string => /^page \d+, [^",:]*(?:"(?:[^"\\]|\\.)*")?[^:]*: ([\s\S]*)$/u.exec(text)?.[1] ?? "";

const wordsIn = (text: string | null): string[] => text?.match(/[\p{L}\p{N}]+/gu) ?? [];
/** The words that somebody reads in a line, before or now: of a field what it shows, of a mark what it says, of a page nothing, as its line is ao's, nor of the file as a whole, which stays as it is. */
function wordsOf(c: Texts, side: "was" | "now"): string[] {
  const text = c[side];
  if (c.part === "fields") return wordsIn((side === "was" ? c.held : c.holds)?.shown ?? null);
  return wordsIn(text === null || c.part === "pages" || c.part === "file" ? null : c.part === "marks" ? saidInMark(text) : text);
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

/** Words that a join lost, though nothing says so. */
export interface Lost {
  /** Those that `theirs` put in and the file made has not. */
  readonly theirs: readonly string[];
  /** Those of `now` that are gone, though `theirs` did not take them out. */
  readonly now: readonly string[];
}

export function lostWords({ did, mine, made, told, stood }: Counted): Lost {
  const [theirs, now, file] = [gained(did), gained(mine), gained(made)];
  const [named, clashed] = [told, stood].map((all) => new Set(all.flatMap(wordsIn))) as [Set<string>, Set<string>];
  return {
    theirs: [...theirs].flatMap(([w, n]) => (n > 0 && !named.has(w) && (file.get(w) ?? 0) + Math.max(0, now.get(w) ?? 0) < n ? [w] : [])),
    // What follows from a change, as a sum does, has another value and lost none.
    now: [...gained(made.filter((c) => c.followed !== true))].flatMap(([w, n]) => (n < 0 && !clashed.has(w) && n < Math.min(0, theirs.get(w) ?? 0) ? [w] : [])),
  };
}

/** The words that `theirs` put in and that stand beside neither of their neighbours in the file made, though nothing says so. */
export function strayWords({ did, mine, made, told }: Counted): string[] {
  const named = new Set(told.flatMap(wordsIn));
  // What `now` has alike is no change that the join made.
  const beside = new Set([...made, ...mine].flatMap((c) => wordsOf(c, "now").flatMap((w, i, all) => [`${all[i - 1] ?? ""} ${w} <`, `${w} ${all[i + 1] ?? ""} >`])));
  return did.flatMap((c) => {
    const left = Map.groupBy(wordsOf(c, "was"), (w) => w);
    return wordsOf(c, "now").filter((w, i, all) => left.get(w)?.pop() === undefined && !named.has(w) && !beside.has(`${all[i - 1] ?? ""} ${w} <`) && !beside.has(`${w} ${all[i + 1] ?? ""} >`));
  });
}

/** Whether a change takes any of the words out. */
export const takes = (c: Texts, words: readonly string[]): boolean => words.length > 0 && [...gained([c])].some(([w, n]) => n < 0 && words.includes(w));

/** Why the file made is not given, where words stand in another place than `theirs` has them. */
export function straySaid(strays: readonly string[], barred: Pick<Barred, "says">): Refusal {
  const words = strays.filter((w) => !barred.says(w));
  const some = words.length === 0 ? "a word" : words.slice(0, 5).map((w) => `"${w}"`).join(", ");
  return { ...refuse(null, "words_misplaced", `The file made would have ${some} in another place than \`theirs\` has it, and nothing would say so: a fault of ao and not of the files`), words };
}

/** Why the file made is not given, where words are lost; `barred`: words that are to be read nowhere, here either. */
export function lostSaid({ theirs, now }: Lost, barred: Pick<Barred, "says">): Refusal {
  const open = (words: readonly string[]): string[] => words.filter((w) => !barred.says(w));
  const some = (words: readonly string[]): string => (words.length === 0 ? "a word" : words.slice(0, 5).map((w) => `"${w}"`).join(", "));
  const what = theirs.length > 0 ? `${some(open(theirs))}, which \`theirs\` wrote` : `${some(open(now))}, which \`now\` has and \`theirs\` did not take out`;
  return { ...refuse(null, "words_lost", `The file made would not have ${what}, and nothing would say so: a fault of ao and not of the files`), words: open([...theirs, ...now]) };
}
