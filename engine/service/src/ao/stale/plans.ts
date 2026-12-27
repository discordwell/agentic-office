// The days of a plan whose stages no longer come one after the other, once a save changed some of them: one that begins
// before the one above it ends, as where a stage was made longer and those after it stayed, or days that no stage has.
// Certain, since each stage of the table as it was began as the one above it ended: on that day, the next, or the
// Monday after. And a stage whose number of days or weeks, a bare number in its own column, is not the one from its
// first day to its last any more, where all rows had it.
import { labelIn, rowsOf } from "./sums.ts";
import type { Place } from "./places.ts";
import type { Untimed } from "./slots.ts";
import { follows, isAsLong, momentsIn, orderIn, type Moment, type Stretch } from "./spans.ts";

interface Stage {
  readonly place: Place;
  readonly from: Moment;
  readonly to: Moment;
  readonly column: number;
  readonly name: string;
}
interface Pair {
  readonly a: Stage;
  readonly b: Stage;
  readonly by: number;
}

/** Stages one after the other by which no chance made them so, and rows past which a table is no plan. */
const [JOINTS, LIST] = [3, 100];

/** The stages of a table, null for a row that does not give two days. */
function stagesOf(rows: readonly Place[]): (Stage | null)[] {
  const order = orderIn(rows.map((r) => r.text));
  // A plan gives its year once, in one of its rows.
  const year = rows.flatMap((r) => /(?<!\d)(?:19|20)\d\d(?!\d)/u.exec(r.text)?.[0] ?? [])[0];
  return rows.map((place): Stage | null => {
    const cells = (place.cells ?? []).map((c) => momentsIn(c, year === undefined ? undefined : Number(year), order));
    const [from, to, ...more] = cells.flat();
    if (from === undefined || to === undefined || more.length > 0 || to.n < from.n) return null;
    const column = cells.findIndex((c) => c.length > 0);
    return { place, from, to, column, name: labelIn({ ...place, cells: (place.cells ?? []).filter((_, i) => cells[i]?.length === 0) }).trim() };
  });
}

const pairsOf = (stages: readonly (Stage | null)[]): Pair[] =>
  stages.flatMap((a, k) => {
    const b = stages[k + 1];
    return a === null || b === null || b === undefined ? [] : [{ a, b, by: b.from.n - a.to.n }];
  });

const BARE = /^\d{1,3}$/u;
const KINDS: readonly Stretch["of"][] = ["day", "working day", "week", "month"];
/** The bare number a stage's row has in a column, as a stretch; null for any other cell, and for a formula's. */
function numberIn({ place }: Stage, column: number, of: Stretch["of"]): Stretch | null {
  const text = place.cells?.[column]?.trim() ?? "";
  return !BARE.test(text) || place.formulas?.has(column) === true ? null : { text: `${text} ${of}${text === "1" ? "" : "s"}`, at: 0, n: Number(text), of };
}

/** The stages whose own number of days or weeks is not how long they are, where that of each stage was before. */
function unlongIn(was: readonly Stage[], now: readonly Stage[]): Untimed[] {
  const columns = Array.from({ length: Math.max(0, ...was.map((s) => s.place.cells?.length ?? 0)) }, (_, k) => k);
  const fits = (s: Stage, l: Stretch): boolean => isAsLong(s.from.n, s.to.n, l);
  for (const column of columns)
    for (const of of KINDS) {
      const all = was.map((s) => numberIn(s, column, of));
      if (all.length < JOINTS || new Set(all.map((l) => l?.n)).size < 2 || !was.every((s, k) => all[k] != null && fits(s, all[k]))) continue;
      const wrong = now.flatMap((s) => {
        const long = numberIn(s, column, of);
        return long === null || fits(s, long) ? [] : [{ place: s.place, name: s.name, begins: s.from.text, ends: s.to.text, lasts: long.text, before: "", until: "" }];
      });
      return wrong.length === 0 || wrong.length > Math.max(2, now.length / 2) ? [] : [{ kind: "long", isDays: true, column, parts: wrong }];
    }
  return [];
}

export function undaysIn(before: readonly Place[], after: readonly Place[]): Untimed[] {
  const olds = rowsOf(before);
  return [...rowsOf(after)].flatMap(([table, rows]): Untimed[] => {
    const own = olds.get(table) ?? [];
    if (own.length === 0 || own.length > LIST || rows.length > LIST || own.map((r) => r.text).join("\n") === rows.map((r) => r.text).join("\n")) return [];
    const [had, has] = [stagesOf(own), stagesOf(rows)];
    // The same rows in another order, by who does each, keep their days.
    const texts = (all: readonly Place[]): string => all.map((r) => r.text).sort().join("\n");
    return [...unlongIn(had.flatMap((s) => s ?? []), has.flatMap((s) => s ?? [])), ...(texts(own) === texts(rows) ? [] : unjoinedIn(had, has))];
  });
}

function unjoinedIn(old: readonly (Stage | null)[], now: readonly (Stage | null)[]): Untimed[] {
  const was = pairsOf(old);
  const steps = new Set(was.map((p) => p.by));
  // With no year to tell a weekend by, one step that all of them take.
  if (was.length < JOINTS || !(was.every((p) => follows(p.a.to, p.b.from)) || (steps.size === 1 && was.every((p) => p.by >= 0 && p.by <= 3)))) return [];
  const isApart = !steps.has(0);
  const pairs = pairsOf(now).filter((p) => !steps.has(p.by) && !follows(p.a.to, p.b.from) || (isApart && p.by === 0));
  const count = pairsOf(now).length;
  if (pairs.length > Math.max(2, count / 2)) return [];
  const told = ({ a, b }: Pair): Untimed["parts"][number] => ({ place: b.place, name: b.name, begins: b.from.text, ends: b.to.text, lasts: "", before: a.name, until: a.to.text });
  const [over, free] = [pairs.filter((p) => p.by <= 0), pairs.filter((p) => p.by > 0)];
  return [
    ...(over.length === 0 ? [] : [{ kind: "over" as const, isDays: true, column: over[0]?.b.column ?? 0, parts: over.map(told) }]),
    ...(free.length === 0 ? [] : [{ kind: "free" as const, isDays: true, column: free[0]?.b.column ?? 0, parts: free.map(told) }]),
  ];
}
