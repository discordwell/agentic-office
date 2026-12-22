// A new row line in a table the document has: a new row at its place, each cell's paragraphs written as a new row's
// are (cell-made.ts). A row line moved within its table is a new row like its own row (moves.ts checkSpine), whose
// further paragraphs copy the old ones; the old row is deleted after the copies.
import type { RowBlock, RunLook } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { rowsOfTable } from "../plan/ops.ts";
import type { BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import { formKey, type PartRef } from "./cell-form.ts";
import { madeFormats } from "./cell-made.ts";
import { underItems } from "./cell-numbers.ts";
import type { Collect } from "./collect.ts";
import type { RowLine } from "./line.ts";
import { cellsOf, firstsOf, newCells, type MadePart } from "./new-cells.ts";
import { rowComments } from "./row-comments.ts";
import { rowModel } from "./row-model.ts";
import type { Entry, Seq } from "./seq.ts";

/** A paragraph of the document a part names by its {anchor}: copied there. */
export const textAt = (view: BaseView, id: AnchorId | null): AnchorId | null => {
  const b = id === null ? undefined : view.base.blocks.get(id)?.block;
  return id !== null && b !== undefined && "text" in b ? id : null;
};

/** The table's own face, which words of a new row's cell with no span take (cell-made.ts MadeAt.own). */
const face = (own: RunLook | undefined): { readonly own?: RunLook } =>
  own === undefined ? {} : { own };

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

/**
 * One new row line of `table`, after its row `index - 1`, as a change; `over`: the row lines above it; `seq`: its
 * lines, whose comments under it ride on its insert (row-comments.ts); `places`: the base place of each of its cells,
 * where the save changes the table's columns, which `over`'s rows are read by already.
 */
export function freshRow(
  view: BaseView,
  table: AnchorId,
  e: Entry,
  index: number,
  over: readonly Entry[],
  width: number,
  ctx: BlockContext,
  out: Collect,
  seq?: Seq,
  places?: readonly (number | null)[],
): void {
  const line = e.line as RowLine;
  const from = (k: number): number => (places === undefined ? k : (places[k] ?? -1));
  const under = underItems(over, (x, k) => rowAbove(view, x)(k)?.number ?? null);
  const made = newCells(view, e, width, out, ctx.copies, under);
  if (made === null) return;
  const rows = rowsOfTable(view.base, table);
  const own = e.from?.block.kind === "row" ? (e.from.block as RowBlock) : null;
  const was = own === null ? null : ((e.from?.line as RowLine | undefined) ?? null);
  const model = own === null ? rowModel(view, rows, index - 1) : null;
  const likeId = own?.anchor ?? model?.row;
  const like = rows.find((r) => r.anchor === likeId);
  // A moved row's paragraphs are its old ones, by place: its first copied whole by the row, where its form is kept.
  const moved = (k: number, i: number, form: MadePart["form"]): AnchorId | null =>
    i > 0 || formKey(form) === formKey(was?.forms?.[from(k)]?.[0] ?? null)
      ? (own?.cells[from(k)]?.[i] ?? null)
      : null;
  const formats = madeFormats(
    view,
    [made],
    {
      // A cell's first paragraph, past a table its cell holds before it.
      near: (_, k) => like?.cells[from(k)]?.find((a) => textAt(view, a) !== null) ?? null,
      above: rowAbove(view, over[0]),
      source: (part, _, k, i) => {
        const src = own === null ? textAt(view, part.id) : moved(k, i, part.form);
        if (src !== null) out.follows.push([src, line.at]);
        return src;
      },
      // The face of a table that is its header alone is the header's, which a body row does not take.
      ...face(model?.body === true ? undefined : view.base.faces?.get(table)?.own),
      ...(ctx.cells === undefined ? {} : { cells: ctx.cells }),
    },
    out.copied,
  );
  const words = made.map((c) => c.map((part) => part.text));
  const cells = cellsOf(firstsOf(made));
  // A row like one whose cells are merged across columns says so of its own cells too.
  const wide = (like ?? rows[Math.max(0, index - 1)])?.grid.some((g) => g.span > 1) === true;
  if (seq !== undefined) formats.push(...rowComments(seq, e, words, ctx.expressible));
  out.change(out.key(line.at), {
    c: "rows",
    table,
    at: line.at,
    change: "added",
    index,
    ...cells,
    ...(wide && cells.covered === undefined ? { covered: cells.cells.map(() => false) } : {}),
    ...(line.fills === undefined ? {} : { fills: line.fills }),
    ...(e.cellsLike === undefined ? {} : { cellsLike: e.cellsLike }),
    ...(line.height === undefined ? {} : { heights: [line.height] }),
    ...(own === null ? {} : { like: own.anchor, ...(e.remade === true ? { remade: true as const } : {}) }),
    ...(model === null ? {} : { model }),
    ...(formats.length === 0 ? {} : { formats }),
  });
}
