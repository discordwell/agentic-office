// The change of each row's and cell's properties that goes with a change of a table's own properties, as Word writes
// it: written by a tracked table format, and taken out by a direct one that sets the table back to what the author's
// own pending change of it records, which leaves that change, and so theirs, nothing to change.
import { ownStamp, type OpId, type RevisionKey } from "@agentic-office/types";
import {
  idleChange,
  newPropertiesSplice,
  ownInserted,
  sameProperties,
  undoesChange,
  type PropertiesName,
} from "../revisions/write/index.ts";
import { attr, child, children, type Named, type WDoc } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { TableFormatPlan } from "./table-format.ts";
import { partOf, type Writer } from "./writer.ts";

const WRAPPERS: ReadonlySet<string> = new Set(["w:sdt", "w:sdtContent", "w:customXml"]);

/** The elements named `name` among `el`'s children, through content controls and custom XML, as wml/blocks.ts reads. */
function own(n: Named, el: number, name: string): number[] {
  return children(n, el).flatMap((c) =>
    n.name[c] === name ? [c] : WRAPPERS.has(n.name[c] ?? "") ? own(n, c, name) : [],
  );
}

/** Each row's and cell's properties element of the table's own rows and cells (not of a table in a cell). */
function rowsAndCells(n: Named, table: number): { readonly el: number; readonly props: PropertiesName }[] {
  return own(n, table, "w:tr").flatMap((tr) => [
    { el: tr, props: "w:tblPrEx" as const },
    { el: tr, props: "w:trPr" as const },
    ...own(n, tr, "w:tc").map((tc) => ({ el: tc, props: "w:tcPr" as const })),
  ]);
}

/**
 * Whether a splice of the batch writes element `el`'s properties `props`: over or inside them, or, where it has none,
 * at the place they go (an insertion of the same element there) or over that place.
 */
function written(
  n: Named,
  splices: readonly XmlSplice[],
  el: number,
  props: PropertiesName,
): boolean {
  const at = children(n, el).find((c) => n.name[c] === props);
  if (at === undefined) {
    const p = newPropertiesSplice(n, el, props).from;
    return splices.some((s) => (s.from < p && p < s.to) || (s.from === p && s.to === p));
  }
  const { from, to } = elementRange(n.t, at);
  return splices.some((s) => s.from < to && from < s.to);
}

/**
 * Word writes a tracked change of a table's own properties in its w:tblPr and as a change of every row's and cell's
 * properties to the same ones, under one stamp, and counts and decides that as one change; a w:tblPrChange alone it
 * counts as none, and rejecting all leaves the table as changed. So a tracked table format that changes the w:tblPr
 * writes the change in each row and cell of the table (not of a table in a cell), after the batch's other writes: a
 * row or cell one of them writes (a row's own height, a column's widths) keeps that write, one the author inserted
 * needs none, and one with another author's pending change keeps theirs. A direct one that gives the table the
 * properties its author's own pending change records takes that change out (revisions/write/props.ts), and so each
 * row's and cell's of its stamp that records the properties the row or cell has.
 */
export function writeTableRowsChange(
  w: Writer,
  wdoc: WDoc,
  plan: TableFormatPlan,
  perOp: Map<OpId, RevisionKey[]>,
): void {
  if (plan.tblPr === null) return;
  const part = partOf(w, wdoc, plan.part);
  const n = part.n;
  if (w.ctx.mode !== "tracked") {
    if (!undoesChange(n, plan.table, "w:tblPr", plan.tblPr)) return;
    const change = child(n, child(n, plan.table, "w:tblPr"), "w:tblPrChange");
    const stamp = { author: attr(n, change, "w", "author"), date: attr(n, change, "w", "date") };
    if (!ownStamp(w.ctx.stamp, stamp.author, stamp.date)) return;
    for (const { el, props } of rowsAndCells(n, plan.table)) {
      const idle = written(n, part.splices, el, props) ? null : idleChange(n, el, props, stamp);
      if (idle !== null) part.splices.push(idle);
    }
    return;
  }
  const before = w.ids.keys.length;
  for (const { el, props } of rowsAndCells(n, plan.table)) {
    if (props === "w:tblPrEx" || ownInserted(n, el, w.ctx.stamp) || written(n, part.splices, el, props))
      continue;
    const r = sameProperties(n, el, props, w.ids, w.ctx.stamp);
    if (r.ok) part.splices.push(r.splice);
  }
  perOp.set(plan.op, [...(perOp.get(plan.op) ?? []), ...w.ids.keys.slice(before)]);
}
