// What moved among a deck's slides and among a box's paragraphs: the units outside the longest run that kept its
// order, so a slide or a bullet that another one passed did not move and needs no claim.
import type { AnchorId } from "@agentic-office/types";
import type { Unit } from "../deck-write/units.ts";

/** The items of both lists that moved: those outside the longest run of `after` kept in `before`'s order. */
export function outOfOrder<T>(before: readonly T[], after: readonly T[]): Set<T> {
  const both = after.filter((x) => before.includes(x));
  const at = both.map((x) => before.indexOf(x));
  const length = at.map(() => 1);
  const prev = at.map(() => -1);
  for (let i = 0; i < at.length; i++)
    for (let j = 0; j < i; j++)
      if ((at[j] ?? 0) < (at[i] ?? 0) && (length[j] ?? 0) + 1 > (length[i] ?? 0)) {
        length[i] = (length[j] ?? 0) + 1;
        prev[i] = j;
      }
  const kept = new Set<T>();
  for (let k = length.indexOf(Math.max(0, ...length)); k >= 0; k = prev[k] ?? -1) {
    const x = both[k];
    if (x !== undefined) kept.add(x);
  }
  return new Set(both.filter((x) => !kept.has(x)));
}

type Para = Extract<Unit, { kind: "paragraph" }>;
const isPara = (u: Unit | null | undefined): u is Para => u?.kind === "paragraph";

/** Each box's paragraphs, in their order. */
function orders(units: ReadonlyMap<AnchorId, Unit | null>): ReadonlyMap<AnchorId, AnchorId[]> {
  const boxes = Map.groupBy(
    [...units].flatMap(([a, u]) => (isPara(u) ? [{ a, u }] : [])),
    ({ u }) => u.body.holder,
  );
  return new Map(
    [...boxes].map(([holder, ps]) => [
      holder,
      ps.sort((x, y) => x.u.paragraph - y.u.paragraph).map((x) => x.a),
    ]),
  );
}

/** The paragraphs a turn moved: into another box, or among the paragraphs of their own. */
export function movedParagraphs(
  was: ReadonlyMap<AnchorId, Unit | null>,
  now: ReadonlyMap<AnchorId, Unit | null>,
): Set<AnchorId> {
  const out = new Set<AnchorId>();
  const boxes = new Set<AnchorId>();
  for (const [a, u] of was) {
    const v = now.get(a);
    if (!isPara(u) || !isPara(v)) continue;
    if (u.body.holder !== v.body.holder || u.slide.key !== v.slide.key) out.add(a);
    else boxes.add(u.body.holder);
  }
  const [before, after] = [orders(was), orders(now)];
  for (const box of boxes)
    for (const a of outOfOrder(before.get(box) ?? [], after.get(box) ?? [])) out.add(a);
  return out;
}
