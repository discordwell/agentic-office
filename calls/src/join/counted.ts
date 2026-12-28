// The proof of a join, which needs no knowledge of how it was made: each word stands in the file as often as in `now`,
// more or less by as much as `theirs` has it more or less than `base`; or both sides changed it alike, or a clash has it.
import { wordsOf } from "@agentic-office/service/core";
import type { Pairs } from "../compare/compare.ts";
import type { Laid, Layout } from "../layout.ts";
import type { WordChange } from "../types.ts";

/** Two files, what they differ in, and what their lines read. */
export interface Between {
  readonly before: Layout;
  readonly after: Layout;
  readonly changes: readonly WordChange[];
  readonly units: Pairs["units"];
}
type Count = Map<string, number>;

/** A field shows its number or its day anew, and a picture has no words. */
const SIGN = /⟦[^⟧]*⟧/gu;
const readIn = (l: Laid, units: Pairs["units"]): string[] => {
  const u = units.get(l);
  // A table's own line reads as its rows do.
  if (u === undefined || u.kind === "table") return [];
  return wordsOf(u.words.replace(SIGN, " ").replace(/[\u0001\u0002⇥]/gu, " ")).flatMap((w) => (w.kind === "space" ? [] : [w.key]));
};

/** By word, how many times more the newer file has it, by the lines that differ. */
function moreIn({ before, after, changes, units }: Between, notes: boolean): Count {
  const out: Count = new Map();
  const count = (names: ReadonlySet<string>, { lines }: Layout, by: 1 | -1): void => {
    if (names.size > 0) for (const l of lines) if (names.has(l.line)) for (const w of readIn(l, units)) out.set(w, (out.get(w) ?? 0) + by);
  };
  // A note goes with its mark, which some programs leave alone in the file, and has its line still where the mark is struck.
  const told = changes.filter((c) => c.comment === undefined && !((notes || c.now === null) && (c.part === "footnotes" || c.part === "endnotes")));
  count(new Set(told.flatMap((c) => (c.was === null ? [] : (c.oldLine ?? [])))), before, -1);
  count(new Set(told.flatMap((c) => (c.now === null ? [] : (c.line ?? [])))), after, 1);
  return out;
}

/** `whole`: all of `did` came over, or what of it could. `tracked`: as revisions. `met`: the lines of the clashes. `own`: what `now` did to `base`. */
export function lostWord({ did, into, whole, tracked, met, own }: { readonly did: Between; readonly into: Between; readonly whole: boolean; readonly tracked: boolean; readonly met: readonly Laid[]; readonly own: () => Between }): string | null {
  const [theirs, file] = [moreIn(did, tracked), moreIn(into, tracked)];
  const off = [...new Set([...theirs.keys(), ...file.keys()])].filter((w) => (theirs.get(w) ?? 0) !== (file.get(w) ?? 0));
  if (off.length === 0) return null;
  const ours = own();
  const [mine, clash] = [moreIn(ours, tracked), new Set(met.flatMap((l) => [did, into, ours].flatMap(({ units }) => readIn(l, units))))];
  const between = (x: number, a: number, b: number): boolean => Math.min(a, b) <= x && x <= Math.max(a, b);
  return (
    off.find((w) => {
      const [t, f, m] = [theirs.get(w) ?? 0, file.get(w) ?? 0, mine.get(w) ?? 0];
      if (clash.has(w) || (!whole && between(f, 0, t))) return false;
      // What both did alike is there once.
      return !(t * m > 0 && between(f, t, t > 0 ? Math.max(0, t - m) : Math.min(0, t - m)));
    }) ?? null
  );
}
