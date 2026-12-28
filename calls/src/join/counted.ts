// The proof of a join, which needs no knowledge of how it was made: each word stands in the file as often as in `now`,
// more or less by as much as `theirs` has it more or less than `base`; or both sides changed it alike, or a clash has it.
// What a form's field holds is seen likewise, as many show it by no word: a tick, a choice, a date's day.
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

const SIGN = /⟦([^⟦⟧]*)⟧/gu;
/** A line without its signs, the innermost first: a field shows its number or its day anew, a picture has no words, and a control has those in it. */
function bare(text: string): string {
  const out = text.replace(SIGN, (_, sign: string) => ` ${/^control "(.*)"$/su.exec(sign)?.[1] ?? ""} `);
  return out === text ? out : bare(out);
}
const readIn = (l: Laid, units: Pairs["units"]): string[] => {
  const u = units.get(l);
  // A table's own line reads as its rows do.
  if (u === undefined || u.kind === "table") return [];
  // An object's line begins with what ao calls it, which nobody wrote.
  const words = u.kind === "object" ? u.words.slice(u.words.indexOf("\u0002") + 1) : u.words;
  return wordsOf(bare(words).replace(/[\u0001\u0002⇥]/gu, " ")).flatMap((w) => (w.kind === "space" ? [] : [w.key]));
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

/** The fields of a file by their ids, each with its line; those of one name that the file gives to several are told apart by their number. */
function fieldsIn({ lines }: Layout): Map<string, { readonly field: Laid["fields"][number]; readonly line: Laid }> {
  return new Map(lines.flatMap((line) => line.fields.map((field) => [field.id, { field, line }] as const)));
}
/** `id` without the number of a field among those of one name. */
const nameOf = (id: string): string => id.replace(/~\d+$/u, "");
/**
 * A field that does not hold what it must: what `theirs` gave it, or what it holds in `now` where `theirs` left it. One
 * that not all four files have, or that shares its name with more in one of them than in another, is passed over.
 */
export function lostValue(base: Layout, theirs: Layout, now: Layout, file: Layout, { whole, met }: { readonly whole: boolean; readonly met: readonly Laid[] }): Laid["fields"][number] | null {
  const all = [base, theirs, now, file].map(fieldsIn);
  const [b, t, n, f] = all as [(typeof all)[number], (typeof all)[number], (typeof all)[number], (typeof all)[number]];
  if (f.size === 0) return null;
  const counts = all.map((some) => {
    const out: Count = new Map();
    for (const id of some.keys()) out.set(nameOf(id), (out.get(nameOf(id)) ?? 0) + 1);
    return out;
  });
  const clash = new Set(met);
  for (const [id, { field }] of f) {
    const [x, y, z] = [b.get(id), t.get(id), n.get(id)];
    if (x === undefined || y === undefined || z === undefined || new Set(counts.map((c) => c.get(nameOf(id)))).size > 1) continue;
    const [was, theirsIs, own, is] = [x, y, z, { field }].map((o) => o.field.value);
    if (is === own && (!whole || theirsIs === was)) continue;
    if (is === theirsIs && theirsIs !== was) continue;
    if (![x, y, z].some((o) => clash.has(o.line))) return field;
  }
  return null;
}
