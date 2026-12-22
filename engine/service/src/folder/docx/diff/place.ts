// Where a new run's insert goes: after the anchored block above it, the table's own anchor when that is a row
// (core/ops/table-insert.ts), or before the block below when the run opens the sequence.
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { isNested } from "./nested.ts";
import type { Entry, Seq } from "./seq.ts";

// A refused move's block, and a table moved whole, are not where their lines stand, so no new line goes beside them; nor
// beside the lines of a table in a cell, which stand under its row's.
const placed = (e: Entry | undefined): e is Entry =>
  e?.base !== null &&
  e?.base !== undefined &&
  e.away !== true &&
  e.relocated === undefined &&
  !isNested(e);

/**
 * After `after`, or after the sequence's last block when nothing that stays follows `after`, in the base or in the
 * agent's lines: a deleted last paragraph is then followed by the run, so it goes and is not emptied (core/ops/plan.ts).
 */
function lastOf(view: BaseView, seq: Seq, after: AnchorId, to: number): AnchorId {
  if (seq.entries.slice(to).some(placed)) return after;
  const blocks = view.groups.get(seq.group) ?? [];
  const stays = new Set(seq.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])));
  // A table's rows follow its own line.
  const at = blocks.findLastIndex(
    (b) => b.anchor === after || (b.block.kind === "row" && b.block.table === after),
  );
  const rest = blocks.slice(at + 1);
  const last = rest.at(-1)?.block;
  if (last === undefined || !("text" in last) || last.inCell !== null) return after;
  return rest.some((b) => stays.has(b.anchor)) ? after : last.anchor;
}

/** The anchor a new run's insert goes after, or before when the run opens the sequence. */
export function placeOf(
  view: BaseView,
  seq: Seq,
  from: number,
  to: number,
): { readonly after: AnchorId | null; readonly before: AnchorId | null } {
  const tableOf = (e: Entry): AnchorId | null => {
    const b = e.base?.block;
    return b === undefined ? null : b.kind === "row" ? b.table : b.anchor;
  };
  for (let k = from - 1; k >= 0; k--) {
    const e = seq.entries[k];
    const a = placed(e) ? tableOf(e) : null;
    if (a !== null) return { after: lastOf(view, seq, a, to), before: null };
  }
  for (let k = to; k < seq.entries.length; k++) {
    const e = seq.entries[k];
    if (placed(e)) return { after: null, before: tableOf(e) };
  }
  // Every line is new (a new file's starter line written over, ao new): after the last paragraph, which then goes.
  const last = (view.groups.get(seq.group) ?? []).at(-1)?.block;
  const end = last !== undefined && "text" in last && last.inCell === null ? last.anchor : null;
  return { after: end, before: null };
}

/**
 * Whether a new block with no block to copy, put `where` a run's insert goes, copies a list item whole, in its list:
 * the core copies the paragraph its insert goes beside, and an item its own w:numPr numbers whole (core/ops/insert.ts
 * likeOf). One its style alone numbers takes that style, which a set_style then changes.
 */
export function besideItem(
  view: BaseView,
  where: { readonly after: AnchorId | null; readonly before: AnchorId | null },
): boolean {
  const anchor = where.after ?? where.before;
  const b = anchor === null ? undefined : view.entries.get(anchor)?.block;
  return b?.kind === "list_item" && view.base.styleListed?.has(b.anchor) !== true;
}
