// A new row line in a table the document has: a new row at its place, each cell's paragraphs written as a new row's
// are (cell-made.ts). A row line moved within its table is a new row like its own row (moves.ts checkSpine), whose
// further paragraphs copy the old ones; the old row is deleted after the copies.
import type { RowBlock, RunLook } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { rowsOfTable } from "../plan/ops.ts";
import { rowPlaces } from "../render/lines.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import { formKey, type PartRef } from "./cell-form.ts";
import { madeFormats } from "./cell-made.ts";
import { underItems } from "./cell-numbers.ts";
import type { Collect } from "./collect.ts";
import { inPlaces } from "./columns.ts";
import { lineText, type RowLine } from "./line.ts";
import { cellsOf, firstsOf, newCells, type MadePart } from "./new-cells.ts";
import { above, mergeAt, mergesOf, rowMergeProblem, throughProblem, type Merge } from "./new-merges.ts";
import { problem } from "./problems.ts";
import { madeCellNotes } from "./cell-notes.ts";
import { rowComments } from "./row-comments.ts";
import { placesFor, rowModel } from "./row-model.ts";
import type { TableRun } from "./rows.ts";
import type { Entry, Seq } from "./seq.ts";

const lineOf = (e: Entry): RowLine => e.line as RowLine;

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
 * where the save changes the table's columns, which `over`'s rows are read by already; `merges`: its cells merged down
 * their columns (new-merges.ts).
 */
export function freshRow(
  view: BaseView,
  table: AnchorId,
  e: Entry,
  index: number,
  over: readonly Entry[],
  ctx: BlockContext,
  out: Collect,
  seq?: Seq,
  places?: readonly (number | null)[],
  merges: readonly (Merge | null)[] = [],
): void {
  const line = e.line as RowLine;
  const from = (k: number): number => (places === undefined ? k : (places[k] ?? -1));
  const under = underItems(over, (x, k) => rowAbove(view, x)(k)?.number ?? null);
  const rows = rowsOfTable(view.base, table);
  // A row of another table takes this one's look.
  const own = e.from?.block.kind === "row" && e.from.block.table === table ? e.from.block : null;
  const width =
    places?.length ?? (own === null ? placesFor(rows, index - 1, line.cells.length) : rowPlaces(own).length);
  const beside = places === undefined && new Set(rows.map((r) => rowPlaces(r).length)).size > 1;
  const made = newCells(view, e, { width, beside }, out, ctx.copies, under);
  if (made === null) return;
  const was = own === null ? null : ((e.from?.line as RowLine | undefined) ?? null);
  const model = own === null ? rowModel(view, rows, index - 1, line) : null;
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
  formats.push(...madeCellNotes(e, 0));
  if (seq !== undefined) formats.push(...rowComments(seq, e, words, ctx.expressible));
  out.change(out.key(line.at), {
    c: "rows",
    table,
    at: line.at,
    change: "added",
    index,
    ...cells,
    ...(wide && cells.covered === undefined ? { covered: cells.cells.map(() => false) } : {}),
    ...mergesOf(merges),
    ...(line.fills === undefined ? {} : { fills: line.fills }),
    ...(e.cellsLike === undefined ? {} : { cellsLike: e.cellsLike }),
    ...(line.height === undefined ? {} : { heights: [line.height] }),
    ...(own === null ? {} : { like: own.anchor, ...(e.remade === true ? { remade: true as const } : {}) }),
    ...(model === null ? {} : { model }),
    ...(formats.length === 0 ? {} : { formats }),
  });
}

/** The new row lines of a table, each as a row in it; `places`: the base places of its columns, where they change. */
export function freshRows(
  view: BaseView,
  table: AnchorId,
  run: TableRun,
  base: readonly BaseEntry[],
  ctx: BlockContext,
  out: Collect,
  seq: Seq | undefined,
  places?: readonly (number | null)[],
): void {
  const lines = run.rows.map(lineOf);
  // A cell and the new one it joins, or the new one that joins it, are saved in one save.
  for (const [k, e] of run.rows.entries()) {
    const up = run.rows[k - 1];
    const joins = lineOf(e).cells.some((_, p) => above(lineOf(e), p));
    if (up !== undefined && joins && (e.base === null || up.base === null)) out.joined.push([up.line.at, e.line.at]);
  }
  for (const [k, e] of run.rows.entries()) {
    if (e.base !== null || e.refused) continue;
    const next = run.rows[k + 1]?.base?.line as RowLine | undefined;
    const goesOn = (p: number): boolean => above(next, places === undefined ? p : (places[p] ?? -1));
    const no = rowMergeProblem(lines, k) ?? throughProblem(lineOf(e), goesOn);
    if (no !== null) {
      out.problems.push(problem(no, e.line.at, lineText(lineOf(e)), null));
      continue;
    }
    const merges = lineOf(e).cells.map((_, p) => mergeAt(lines, k, p, goesOn(p)));
    const over = run.rows.slice(0, k).reverse();
    const kept = over.find((x) => x.base !== null && x.rowTo === undefined);
    const index = base.findIndex((b) => b.anchor === kept?.base?.anchor) + 1;
    const rows = places === undefined ? over : over.map((x) => inPlaces(x, places));
    freshRow(view, table, e, index, rows, ctx, out, seq, places, merges);
  }
}
