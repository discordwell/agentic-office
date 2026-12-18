// A new row line in a table the document has: a new row at its place, each cell's paragraphs written as a new row's
// are (cell-made.ts).
import type { AnchorId } from "@agentic-office/types";
import { rowsOfTable } from "../plan/ops.ts";
import type { BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import type { PartRef } from "./cell-form.ts";
import { madeFormats } from "./cell-made.ts";
import type { Collect } from "./collect.ts";
import { rowLike } from "./like.ts";
import type { RowLine } from "./line.ts";
import { cellsOf, firstsOf, newCells } from "./new-cells.ts";
import type { Entry } from "./seq.ts";

/** A paragraph of the document a part names by its {anchor}: copied there. */
export const textAt = (view: BaseView, id: AnchorId | null): AnchorId | null => {
  const b = id === null ? undefined : view.base.blocks.get(id)?.block;
  return id !== null && b !== undefined && "text" in b ? id : null;
};

/** The last paragraph of each cell of a row line the document has, as a list below it reads it. */
export function rowAbove(view: BaseView, e: Entry | undefined): (k: number) => PartRef | null {
  const base = e?.base;
  if (base === null || base === undefined || base.line.kind !== "row") return () => null;
  const line = base.line as RowLine;
  return (k) => {
    const ids = base.cells?.[k] ?? [];
    const a = ids.at(-1);
    if (a === undefined) return null;
    const b = view.base.blocks.get(a)?.block;
    const number = b !== undefined && "list" in b ? (b.list?.label ?? null) : null;
    return { anchor: a, pending: null, form: line.forms?.[k]?.[ids.length - 1] ?? null, number };
  };
}

/** One new row line of `table`, after its row `index - 1`, as a change; `above`: the row line above it. */
export function freshRow(
  view: BaseView,
  table: AnchorId,
  e: Entry,
  index: number,
  above: Entry | undefined,
  width: number,
  ctx: BlockContext,
  out: Collect,
): void {
  const line = e.line as RowLine;
  const made = newCells(line, width, out, ctx.copies);
  if (made === null) return;
  const rows = rowsOfTable(view.base, table);
  const likeId = rowLike(rows, index - 1);
  const like = rows.find((r) => r.anchor === likeId);
  const formats = madeFormats(
    view,
    [made],
    {
      near: (_, k) => like?.cells[k]?.[0] ?? null,
      above: rowAbove(view, above),
      source: (part) => {
        const src = textAt(view, part.id);
        if (src !== null) out.follows.push([src, line.at]);
        return src;
      },
    },
    out.copied,
  );
  out.change(out.key(line.at), {
    c: "rows",
    table,
    at: line.at,
    change: "added",
    index,
    ...cellsOf(firstsOf(made)),
    ...(line.fills === undefined ? {} : { fills: line.fills }),
    ...(formats.length === 0 ? {} : { formats }),
  });
}
