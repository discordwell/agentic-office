// The proof of a join, which needs no knowledge of how it was made: each word stands in the file as often as in `now`,
// more or less by as much as `theirs` has it more or less than `base`; or both sides changed it alike, or a clash has it.
// What a form's field holds is seen likewise, as many show it by no word: a tick, a choice, a date's day.
import { wordsOf } from "@agentic-office/service/core";
import { rebuilt } from "../compare/habits.ts";
import { unitsOf, type Unit } from "../compare/units.ts";
import type { Laid, Layout } from "../layout.ts";

type Count = Map<string, number>;

/** A field shows its number or its day anew, and a picture has no words. */
const SIGN = /⟦[^⟧]*⟧/gu;
const readIn = (words: string): string[] =>
  wordsOf(words.replace(SIGN, " ").replace(/[\u0001\u0002⇥]/gu, " ")).flatMap((w) => (w.kind === "space" ? [] : [w.key]));

/**
 * What the lines of a file's body read, each as often as it does. A table's own line reads as its rows do, a text box
 * comes whole or not at all, and a table of contents is built anew. Notes go with their marks, and heads with their
 * sections, which leaves some in the file that nobody sees.
 */
function linesIn(layout: Layout): Map<string, Unit[]> {
  const out = new Map<string, Unit[]>();
  for (const u of unitsOf(layout).get("body") ?? []) {
    if ((u.kind !== "text" && u.kind !== "row") || u.words === "" || rebuilt(u)) continue;
    const had = out.get(u.words);
    if (had === undefined) out.set(u.words, [u]);
    else had.push(u);
  }
  return out;
}
/** The lines of one that the other has not, or has less often. */
const beyond = (of: ReadonlyMap<string, Unit[]>, other: ReadonlyMap<string, Unit[]>): Unit[] => [...of].flatMap(([words, units]) => units.slice(other.get(words)?.length ?? 0));

export interface Joined {
  readonly base: Layout;
  readonly theirs: Layout;
  readonly now: Layout;
  readonly file: Layout;
  /** Whether a change of `theirs` is told of a line of `base` or of `theirs`: what is not told does not come over. */
  readonly told: (l: Laid) => boolean;
  /** All of it was asked for, and not single changes. */
  readonly whole: boolean;
  /** The lines of the clashes. */
  readonly met: ReadonlySet<Laid>;
}
/** The words that stand in the file too often or not often enough, in their order there; none where all are accounted for. */
export function lostWords(joined: Joined): string[] {
  const words = unaccounted(joined, readIn);
  // Two words between which a control or a picture went read as one: then every letter is there all the same.
  return words.length === 0 || unaccounted(joined, (line) => readIn(line).flatMap((w) => [...w])).length === 0 ? [] : words;
}
function unaccounted({ base, theirs, now, file, told, whole, met }: Joined, readIn: (words: string) => string[]): string[] {
  const add = (to: Count, some: readonly Unit[], by: 1 | -1): void => {
    for (const u of some) for (const w of readIn(u.words)) to.set(w, (to.get(w) ?? 0) + by);
  };
  const more = (gone: readonly Unit[], came: readonly Unit[]): Count => {
    const out: Count = new Map();
    add(out, gone, -1);
    add(out, came, 1);
    return out;
  };
  const [B, T, N, F] = [base, theirs, now, file].map(linesIn) as [Map<string, Unit[]>, Map<string, Unit[]>, Map<string, Unit[]>, Map<string, Unit[]>];
  const [gone, came] = [beyond(B, T).filter((u) => told(u.line)), beyond(T, B).filter((u) => told(u.line))];
  const [did, made] = [more(gone, came), more(beyond(N, F), beyond(F, N))];
  const off = [...new Set([...did.keys(), ...made.keys()])].filter((w) => (did.get(w) ?? 0) !== (made.get(w) ?? 0));
  if (off.length === 0) return [];
  // Whatever both sides took out or put in is in the file as `now` has it, once: so much less can have come over.
  const count = (some: readonly Unit[]): Count => more([], some);
  const [gT, cT, gN, cN] = [count(gone), count(came), count(beyond(B, N)), count(beyond(N, B))];
  // Of a table that stays whole for a word somebody wrote in it, that is all its words.
  const clash = new Set(met.size === 0 ? [] : [base, theirs, now].flatMap((l) => [...unitsOf(l).values()].flatMap((units) => units.filter((u) => met.has(u.line)).flatMap((u) => readIn(u.words.replaceAll("\n", " "))))));
  // Words that somebody typed into a table of contents can stand there without it.
  for (const l of [base, theirs, now]) for (const u of unitsOf(l).get("body") ?? []) if (rebuilt(u)) for (const w of readIn(u.words.replace(/[⟦⟧"]|\w+: "/gu, " "))) clash.add(w);
  const wrong = off.filter((w) => {
    if (clash.has(w)) return false;
    const [d, f] = [did.get(w) ?? 0, made.get(w) ?? 0];
    const alike = (x: Count, y: Count): number => Math.min(x.get(w) ?? 0, y.get(w) ?? 0);
    const [least, most] = [d - alike(cT, cN), d + alike(gT, gN)];
    return whole ? f < least || f > most : f < Math.min(0, -(gT.get(w) ?? 0)) || f > (cT.get(w) ?? 0);
  });
  if (wrong.length === 0) return [];
  const order = [...T.values(), ...N.values()].flat().sort((a, b) => a.at - b.at).flatMap((u) => readIn(u.words));
  const place = new Map(order.map((w, k) => [w, k] as const).reverse());
  return wrong.sort((a, b) => (place.get(a) ?? 0) - (place.get(b) ?? 0));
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
export function lostValue(base: Layout, theirs: Layout, now: Layout, file: Layout, { whole, met }: { readonly whole: boolean; readonly met: ReadonlySet<Laid> }): Laid["fields"][number] | null {
  const all = [base, theirs, now, file].map(fieldsIn);
  const [b, t, n, f] = all as [(typeof all)[number], (typeof all)[number], (typeof all)[number], (typeof all)[number]];
  if (f.size === 0) return null;
  const counts = all.map((some) => {
    const out: Count = new Map();
    for (const id of some.keys()) out.set(nameOf(id), (out.get(nameOf(id)) ?? 0) + 1);
    return out;
  });
  for (const [id, { field }] of f) {
    const [x, y, z] = [b.get(id), t.get(id), n.get(id)];
    if (x === undefined || y === undefined || z === undefined || new Set(counts.map((c) => c.get(nameOf(id)))).size > 1) continue;
    const [was, theirsIs, own, is] = [x, y, z, { field }].map((o) => o.field.value);
    if (is === own && (!whole || theirsIs === was)) continue;
    if (is === theirsIs && theirsIs !== was) continue;
    // Words that both sides wrote in, apart from each other, are the words of both: they are counted with the others.
    if (field.kind === "words" && whole && theirsIs !== was && own !== was) continue;
    if (![x, y, z].some((o) => met.has(o.line))) return field;
  }
  return null;
}
