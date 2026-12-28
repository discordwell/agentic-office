// A row line moved among its own table's lines whose row itself goes to its place, or with changes tracked a copy of it
// with every look it has (core/ops/row-move.ts), with the edits of its line made in it where it stood. A row beside a
// new one, and one that is joined with its neighbours, is written as a new row like it (row-new.ts).
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import type { TableRun } from "./rows.ts";
import { spansChange } from "./row-spans.ts";
import { isNested } from "./nested.ts";
import { keepsMore } from "./rows-order.ts";
import { withoutAt, type Entry, type Seq } from "./seq.ts";

/** Whether a save can take the row of a moved line to its place, wherever that is: tracked, one whose line stays as it was. */
export const rowCanGo = (view: BaseView, e: Entry): boolean =>
  e.base !== null &&
  view.base.asItIs?.has(e.base.anchor) === true &&
  (view.tracked !== true || (!keepsMore(view, e) && withoutAt(e.line) === withoutAt(e.base.line)));

/** Where the row of the line at `k` goes: after the row above it, or as the first, before the one below; null for neither. */
export function rowSpot(view: BaseView, seq: Seq, spine: ReadonlySet<number>, k: number): NonNullable<Entry["relocated"]> | null {
  const e = seq.entries[k];
  if (e === undefined || !rowCanGo(view, e)) return null;
  const rowAt = (j: number): AnchorId | null => {
    const [x, b] = [seq.entries[j]?.line, spine.has(j) ? seq.entries[j]?.base : undefined];
    if (b?.block.kind !== "row" || b.line.kind !== "row" || x?.kind !== "row") return null;
    // Tracked, a row whose cells are merged is struck and written again (row-spans.ts).
    return view.tracked === true && spansChange(b.line, x) ? null : b.block.anchor;
  };
  // Rows that go to one place go there in their order.
  let j = k - 1;
  while (seq.entries[j]?.rowTo !== undefined || (!isNested(e) && isNested(seq.entries[j] as Entry))) j--;
  const above = rowAt(j);
  if (above !== null) return { after: above, before: null };
  const next = seq.entries.findIndex((x, i) => i > k && !(x.line.kind === "row" && x.base !== null && !spine.has(i)));
  const below = seq.entries[j]?.base?.block.kind === "table" ? rowAt(next) : null;
  return below === null ? null : { after: null, before: below };
}

/** The changes that take a table's moved rows to their places. */
export function moveRows(view: BaseView, run: TableRun, out: Collect): void {
  for (const e of run.rows) {
    if (e.rowTo === undefined || e.base === null || e.refused) continue;
    const at = e.line.at;
    const copied = view.tracked === true ? { copied: true as const } : {};
    out.change(out.key(at), { c: "moved", anchor: e.base.anchor, at, from: e.base.line.at, ...e.rowTo, ...copied });
    if (view.tracked === true) out.joined.push([at]);
  }
}
