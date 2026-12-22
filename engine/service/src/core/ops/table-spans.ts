// set_table's `span` on a cell: the cell covers more of the table's columns, and the cells after it in its row that it
// so covers go with their words; or fewer, and a new cell of its look stands in each column it leaves. The grid and
// every other row stay as they are, and the row's cells keep its width among them. Tracked, it is the cell's property
// change beside its neighbours' deletions or insertions, as Word records cells deleted and inserted in a row.
import type { RefusalReason } from "@agentic-office/contracts";
import type { CellSet, PartedCell, SetTable } from "@agentic-office/types";
import { cellInsertion, MARK_ITEMS, type CellLook } from "../revisions/write/index.ts";
import { cellWidth, child, type FixedWidth, type Named, type WDoc } from "../wml/index.ts";
import { contentUnder } from "./table-delete.ts";
import { dropCell } from "./table-drops.ts";
import { shares } from "./table-fit.ts";
import type { TableFormatPlan } from "./table-format.ts";
import { tableTarget, type GridRow, type GridSlot, type TableTarget } from "./table-grid.ts";
import { COLUMN_DELETE_KEEPS, deletableIn, pendingIn, shapesIn, spanOf } from "./table-guard.ts";
import { widthsOf } from "./table-insert.ts";
import { cellProps } from "./table-props.ts";
import { rowCellLook } from "./table-cells.ts";
import { newWidth, sum, type Sized } from "./table-widths.ts";
import { declare, minter, piecesOf, reshape, writeWidths } from "./table-write.ts";
import { found, locateTarget, refuse, type Context, type Found } from "./targets.ts";
import { partOf, type Writer } from "./writer.ts";

/** One cell's new span in its row. */
export interface SpanPlan {
  readonly t: TableTarget;
  readonly row: GridRow;
  readonly cell: GridSlot;
  readonly span: number;
  /** The cells after it that a wider one covers. */
  readonly gone: readonly GridSlot[];
  /** The new cells in the columns a narrower one leaves. */
  readonly then: readonly PartedCell[];
}

/** A cell a pending change deletes, which the row's line leaves out. */
const going = (s: GridSlot): boolean => s.w.mark?.kind === "del";

const issue = (index: number, k: number, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].cells[${k}]`, problem, expected, didYouMean: null }],
});

/** The cells after `cell` that it covers at `span` columns, or null when one of them would be cut. */
function coveredBy(row: GridRow, cell: GridSlot, span: number): GridSlot[] | null {
  const out: GridSlot[] = [];
  let wide = cell.span;
  for (const s of row.cells.slice(row.cells.indexOf(cell) + 1).filter((x) => !going(x))) {
    if (wide >= span) break;
    out.push(s);
    wide += s.span;
  }
  return wide === Math.max(span, cell.span) ? out : null;
}

/** Why the cells cannot change: another author's pending change, a shape, or something a deletion may not take. */
function stopped(c: Context, n: Named, p: SpanPlan): RefusalReason | null {
  const { t, cell, gone } = p;
  const anchor = t.grid.anchor;
  const part = t.target.story.story.part;
  const tcPr = child(n, cell.w.at, "w:tcPr");
  const own = [spanOf(n, tcPr < 0 ? cell.w.at : tcPr)];
  const taken = gone.map((s) => spanOf(n, s.w.at));
  const anchors = [cell, ...gone].flatMap((s) => (s.anchor === null ? [] : [s.anchor]));
  const stop =
    pendingIn(c, part, own, anchor) ??
    deletableIn(c, part, taken, anchor, COLUMN_DELETE_KEEPS) ??
    shapesIn(c, anchors);
  if (stop !== null) return stop;
  for (const s of gone) {
    const at = s.anchor === null ? -1 : t.target.story.anchors.indexOf(s.anchor);
    const held = at < 0 ? null : contentUnder(c, t.target, at);
    if (held !== null) return held;
  }
  return null;
}

/** What one CellSet's `span` changes; null where the cell covers so many columns already. */
function spanPlan(c: Context, ask: CellSet, index: number, k: number): Found<SpanPlan | null> {
  const at = locateTarget(c, ask.anchor);
  if (!at.ok) return at;
  const tt = tableTarget(c, at.value);
  if (!tt.ok) return tt;
  const { row, cell } = tt.value;
  if (row === null || cell === null)
    return refuse(issue(index, k, `{${ask.anchor}} is no cell`, "a cell's own anchor"));
  const span = ask.span ?? cell.span;
  if (span === cell.span) return found(null);
  const gone = coveredBy(row, cell, span);
  if (gone === null)
    return refuse(issue(index, k, `${span} columns end inside a cell`, "columns that end with a cell"));
  if ([cell, ...gone].some((s) => s.w.vmerge !== null))
    return refuse(issue(index, k, "a cell merged down its column", "cells of this row alone"));
  const left = Math.max(0, cell.span - span);
  const then = ask.then ?? Array.from({ length: left }, () => ({ text: "" }));
  if (then.length !== left)
    return refuse(issue(index, k, `${then.length} new cells`, `${left}, one per column it leaves`));
  const plan = { t: tt.value, row, cell, span, gone, then };
  const part = tt.value.target.story.story.part;
  const n = c.wdoc.stories.find((s) => s.part === part)?.named;
  const stop =
    n === undefined
      ? ({ code: "core_fault", guard: "post_write_check", id: "no part" } as const)
      : stopped(c, n, plan);
  return stop === null ? found(plan) : refuse(stop);
}

/** The spans `op.cells` asks for, each cell's alone in its CellSet; null when it asks none. */
export function spansPlan(c: Context, op: SetTable, index: number): Found<SpanPlan[]> | null {
  const cells = op.cells ?? [];
  if (cells.every((x) => x.span === undefined && x.then === undefined)) return null;
  const out: SpanPlan[] = [];
  for (const [k, ask] of cells.entries()) {
    if (ask.span === undefined || ask.fill !== undefined || ask.merge !== undefined)
      return refuse(issue(index, k, "a span beside another change of cells", "spans alone in their set_table"));
    const one = spanPlan(c, ask, index, k);
    if (!one.ok) return one;
    if (one.value !== null) out.push(one.value);
  }
  return found(out);
}

/** The cell and its new neighbours at their widths: the covered cells' added to it, or its own shared with them. */
function sizes(n: Named, p: SpanPlan, grid: readonly number[]): Sized[] {
  const { cell, gone, span, then } = p;
  const own = cellWidth(n, cell.w.at);
  const columns = (from: number, count: number): number => sum(grid.slice(from - 1, from - 1 + count));
  const at = (first: number, wide: number, old: GridSlot | null, width: FixedWidth | null): Sized => ({
    old,
    first,
    span: wide,
    width,
  });
  if (then.length === 0) {
    const theirs = gone.map((s) => cellWidth(n, s.w.at));
    const one = own !== null && theirs.every((x) => x?.unit === own.unit);
    const value = one ? own.value + sum(theirs.map((x) => x?.value ?? 0)) : 0;
    return [at(cell.column, span, cell, one ? { unit: own.unit, value } : null)];
  }
  const firsts = [cell.column, ...then.map((_, k) => cell.column + span + k)];
  const wide = firsts.map((first, k) => columns(first, k === 0 ? span : 1));
  const parts = own === null ? null : shares(wide, own.value);
  return firsts.map((first, k) => {
    const width: FixedWidth | null =
      own === null || parts === null
        ? k === 0
          ? null
          : { unit: "dxa", value: wide[k] ?? 0 }
        : { unit: own.unit, value: parts[k] ?? 0 };
    return at(first, k === 0 ? span : 1, k === 0 ? cell : null, width);
  });
}

/** A cell's look without its words' marks, which the new cell's own say. */
const unmarked = (look: CellLook): CellLook => ({
  ...look,
  run: look.run.filter((x) => !MARK_ITEMS.has(x.name)),
});

/** The spans of a table format, written: each cell's width and span, the cells it covers taken out, the new ones put in. */
export function writeSpans(w: Writer, wdoc: WDoc, plan: TableFormatPlan): void {
  if (plan.spans === undefined) return;
  const { n, splices } = partOf(w, wdoc, plan.part);
  const mint = minter(w, plan.op);
  for (const p of plan.spans) {
    const { t, row, cell, gone, then } = p;
    const grid = widthsOf(wdoc, t);
    const [own, ...fresh] = sizes(n, p, grid);
    const delta = sum(grid.slice(cell.column - 1, cell.column - 1 + p.span)) - sum(grid.slice(cell.column - 1, cell.column - 1 + cell.span));
    if (own !== undefined) writeWidths(w, n, splices, plan.op, [own], () => delta);
    for (const s of gone) dropCell(w, n, splices, t, s, plan.op);
    const look = unmarked(rowCellLook(n, [cell]));
    let after = cell.anchor;
    then.forEach(({ text, marks, fill }, k) => {
      const size = fresh[k];
      const props = cellProps(n, cell.w.at, size === undefined ? "" : newWidth(n, cell.w.at, size), fill ?? null);
      const pieces = piecesOf(text, marks);
      splices.push(cellInsertion(n, cell.w.at, "after", text, w.ids, w.ctx.stamp, props, pieces, look));
      const made = mint();
      declare(w, plan.op, made, "cell", { after, into: null });
      declare(w, plan.op, mint(), "paragraph", { after: null, into: made }, text);
      after = made;
    });
    reshape(w, plan.op, row.anchor);
    reshape(w, plan.op, t.grid.anchor);
  }
}
