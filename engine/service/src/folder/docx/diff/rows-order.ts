// Which rows of a table give way where its row lines stand in another order: a tracked move copies a row (row-moved.ts),
// and one beside a new row writes it anew from its words (row-new.ts), so a row with a picture, a note, a comment or a
// bookmark something names stays, and the rows around it move.
import { atomText, isEquation, refShown } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { rowCanGo } from "./row-moved.ts";
import type { Entry, Seq } from "./seq.ts";
import { spineOf } from "./spine.ts";

const atomsOf = (e: Entry): string[] =>
  e.line.kind === "row" ? e.line.cells.flat(2).flatMap((t) => (t.t === "atom" ? [t.token] : [])) : [];

/** The objects of a row the document has that a new row cannot hold, as its line shows them (new-cells.ts onePart). */
export function notWritten(view: BaseView, e: Entry): string[] {
  const line = e.base?.line;
  if (line?.kind !== "row") return [];
  const had = new Set(line.cells.flat(2).flatMap((t) => (t.t === "atom" ? [t.token] : [])));
  const made = (t: string): boolean =>
    view.base.copies?.includes(t) === true || isEquation(t) || (refShown(t) ?? "") !== "";
  return [...new Set(atomsOf(e).filter((t) => had.has(t) && !made(t)))].map(atomText);
}

/** Whether a row holds what a new row like it would not: such an object, a comment, a change or a bookmark in use. */
export const keepsMore = (view: BaseView, e: Entry): boolean =>
  notWritten(view, e).length > 0 ||
  (e.base?.cells ?? []).flat().some((a) => {
    const block = view.base.blocks.get(a)?.block;
    const said = block !== undefined && "text" in block && block.pending.length + block.comments.length > 0;
    return said || view.base.bookmarked?.has(a) === true;
  });

/** The entries of the rows that give way to one that stays, by index; none where no such row is off the longest run. */
export function rowsAside(view: BaseView, seq: Seq): Set<number> {
  const rows = new Map<AnchorId, [number, number][]>();
  seq.entries.forEach((e, k) => {
    const b = e.base;
    if (b?.block.kind !== "row" || e.line.kind !== "row" || e.refused) return;
    const own = rows.get(b.block.table);
    if (own === undefined) rows.set(b.block.table, [[b.order, k]]);
    else own.push([b.order, k]);
  });
  const aside = new Set<number>();
  for (const pairs of rows.values()) {
    const kept = (k: number): boolean => {
      const e = seq.entries[k] as Entry;
      return keepsMore(view, e) && !rowCanGo(view, e);
    };
    if (pairs.every(([o], i) => i === 0 || o > (pairs[i - 1]?.[0] ?? 0))) continue;
    if (!pairs.some(([, k]) => kept(k))) continue;
    const on = new Set(spineOf([...pairs].sort((x, y) => x[0] - y[0]), kept).map(([, k]) => k));
    for (const [, k] of pairs) if (!on.has(k)) aside.add(k);
  }
  return aside;
}
