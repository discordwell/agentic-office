// The numbers a line types over its cross-references. A line that shows as many as its base shows the same ones in the
// same order, whatever number each now reads: an agent that puts a clause in types every later number one up, so the
// "8" typed over the 7 of "clauses 7 and 8" is not the 8 beside it. Each reads as the base has it for the word diff,
// and set_ref leads it by the number typed, which the core works out once all else is written (core
// constructs/reference.ts). A page number typed over a PAGEREF field's is read so too: the field stays where it leads.
import { pageShown, refShown } from "@agentic-office/contracts/marks";
import type { AnchorId, SetRef } from "@agentic-office/types";
import type { Unit } from "./units.ts";

/** What a token of the kind read shows; null for any other. */
type Shown = (token: string) => string | null;

export interface TypedRefs {
  /** The agent's units with each reference as the base has it. */
  readonly now: readonly Unit[];
  readonly ops: readonly SetRef[];
  /** A line's units with the references as they were typed. */
  readonly typed: (units: readonly Unit[]) => Unit[];
}

type Pair = readonly [was: number, is: number];

/** The most tokens both lines show in the same order. */
function likePairs(was: readonly string[], is: readonly string[]): readonly Pair[] {
  let row: (readonly Pair[])[] = is.map(() => []);
  was.forEach((a, i) => {
    const next: (readonly Pair[])[] = [];
    is.forEach((b, j) => {
      const [up, left] = [row[j] ?? [], next[j - 1] ?? []];
      const both: readonly Pair[] = a === b ? [...(row[j - 1] ?? []), [i, j]] : [];
      const most = left.length > up.length ? left : up;
      next.push(both.length > most.length ? both : most);
    });
    row = next;
  });
  return row.at(-1) ?? [];
}

/** By typed token, the base's it stands for: the like ones, then those between them in turn; none for one more. */
function standFor(was: readonly string[], is: readonly string[]): (number | undefined)[] {
  if (was.length === is.length) return is.map((_, i) => i);
  const out = is.map((): number | undefined => undefined);
  let [i, j] = [0, 0];
  for (const [wasAt, isAt] of [...likePairs(was, is), [was.length, is.length] as const]) {
    while (i < wasAt && j < isAt) out[j++] = i++;
    if (isAt < is.length) out[isAt] = wasAt;
    [i, j] = [wasAt + 1, isAt + 1];
  }
  return out;
}

/** `units` with the token of each reference in turn from `tokens`. */
function withRefs(units: readonly Unit[], tokens: readonly string[], shown: Shown): Unit[] {
  const left = [...tokens];
  return units.map((u) => (u.kind === "atom" && shown(u.ch) !== null ? { ...u, ch: left.shift() ?? u.ch } : u));
}

const sorted = (tokens: readonly string[]): string => [...tokens].sort().join("\n");

function typedOver(
  anchor: AnchorId,
  base: readonly Unit[],
  now: readonly Unit[],
  shown: Shown,
): TypedRefs | null {
  const refs = (units: readonly Unit[]): string[] =>
    units.flatMap((u) => (u.kind === "atom" && shown(u.ch) !== null ? [u.ch] : []));
  const [was, is] = [refs(base), refs(now)];
  // The same ones in another order are moved, not typed over.
  if (sorted(was) === sorted(is) || is.some((t) => shown(t) === "")) return null;
  const of = standFor(was, is);
  const kept = is.map((t, j) => was[of[j] ?? -1] ?? t);
  const page = shown === pageShown ? { page: true as const } : {};
  const ops = is.flatMap((t, j): SetRef[] =>
    t === kept[j] ? [] : [{ op: "set_ref", anchor, ref: j + 1, shown: shown(t) ?? "", ...page }],
  );
  if (ops.length === 0) return null;
  return {
    now: withRefs(now, kept, shown),
    ops,
    typed: (units) => (refs(units).length === is.length ? withRefs(units, is, shown) : [...units]),
  };
}

export function typedRefs(
  anchor: AnchorId,
  base: readonly Unit[],
  now: readonly Unit[],
): TypedRefs | null {
  const refs = typedOver(anchor, base, now, refShown);
  const pages = typedOver(anchor, base, refs?.now ?? now, pageShown);
  if (refs === null || pages === null) return refs ?? pages;
  return {
    now: pages.now,
    ops: [...refs.ops, ...pages.ops],
    typed: (units) => pages.typed(refs.typed(units)),
  };
}
