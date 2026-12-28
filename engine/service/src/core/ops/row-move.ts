// A row of a table moved among its own rows, as its line cut from one place and put at another asks (NewBlock.moved).
// Direct, the row itself goes: its markup as it stands, so its looks, notes, controls and comments go along, and every
// block of it keeps its anchor. Tracked, a copy of it goes there marked inserted (revisions/write/table-copy.ts), under
// anchors of its own, and the batch's deletion strikes the row where it stood: Word records no move of a row.
import type { RefusalReason } from "@agentic-office/contracts";
import type { InsertBlocks, OpId, PartName } from "@agentic-office/types";
import { rowCopy } from "../revisions/write/index.ts";
import type { WDoc, WRow } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { closed } from "./paragraph-move.ts";
import type { Place } from "./place.ts";
import { shownRows, tableTarget, type GridRow, type TableTarget } from "./table-grid.ts";
import { declareCopy, notCopied } from "./table-move.ts";
import { minter, reshape } from "./table-write.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";
import { partOf, type Writer } from "./writer.ts";

export interface RowMovePlan {
  readonly k: "rowmove";
  readonly index: number;
  readonly op: OpId;
  readonly where: "before" | "after";
  readonly part: PartName;
  readonly t: TableTarget;
  /** The row it goes beside. */
  readonly beside: WRow;
  readonly place: Place;
  readonly from: Target;
  readonly row: WRow;
  readonly notes: readonly [];
}

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** Where a row goes among the rows a reader sees. */
export function rowPlace(t: TableTarget, beside: GridRow, where: "before" | "after"): Place {
  if (where === "after") return { after: beside.anchor, into: null };
  const shown = shownRows(t.grid);
  const prior = shown[shown.findIndex((r) => r.w === beside.w) - 1]?.anchor ?? null;
  return prior === null ? { after: null, into: t.grid.anchor } : { after: prior, into: null };
}

/** An insert_blocks op at the row `t` whose one block is another row of its table. */
export function resolveRowMove(c: Context, op: InsertBlocks, index: number, id: OpId, t: Target): Found<RowMovePlan> {
  const like = op.blocks[0]?.like;
  const path = `ops[${index}].blocks[0].like`;
  if (like === undefined || op.blocks.length !== 1) return refuse(issue(path, "no row", "the row's anchor, in one block"));
  const [tt, from] = [tableTarget(c, t), locateTarget(c, like)];
  if (!tt.ok) return tt;
  if (!from.ok) return from;
  const beside = tt.value.row;
  const row = tt.value.grid.rows.find((r) => r.anchor === like);
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  if (row === undefined || beside === null || row === beside || n === undefined)
    return refuse(issue(path, `{${like}} is no other row of the table`, "another row of the same table"));
  if (row.cells.some((x) => x.w.vmerge !== null) || (c.tracked !== true && !closed(n, row.w.at, true)))
    return refuse(issue(path, `{${like}} is joined with what stands around it`, "a row that nothing reaches out of"));
  const stop = c.tracked === true ? notCopied(c, from.value) : null;
  if (stop !== null) return refuse(stop);
  const { where } = op;
  const place = rowPlace(tt.value, beside, where);
  return found({ k: "rowmove", index, op: id, where, part: t.story.story.part, t: tt.value, beside: beside.w, place, from: from.value, row: row.w, notes: [] });
}

export function writeRowMove(w: Writer, wdoc: WDoc, plan: RowMovePlan): void {
  const { n, splices } = partOf(w, wdoc, plan.part);
  const at = elementRange(n.t, plan.beside.at);
  const to = plan.where === "before" ? at.from : at.to;
  reshape(w, plan.op, plan.t.grid.anchor);
  if (w.ctx.mode === "tracked") {
    const copy = rowCopy(n, plan.row, plan.beside.at, w.ids, w.ctx.stamp);
    declareCopy(w, plan, copy.kept, minter(w, plan.op), plan.place);
    splices.push({ from: to, to, text: copy.xml });
    return;
  }
  const was = elementRange(n.t, plan.row.at);
  const { after, into } = plan.place;
  const firstIn = into === null ? {} : { firstIn: into };
  w.effect.inserted.push({ op: plan.op, anchor: plan.from.anchor, afterAnchor: after, text: "", kind: "row", moved: true, ...firstIn });
  splices.push({ from: to, to, text: n.t.source.slice(was.from, was.to) }, { ...was, text: "" });
}
