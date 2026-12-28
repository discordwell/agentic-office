// The row a new row copies: the nearest row of its table whose cells are joined across columns as its own are, else one
// with no spanning cell, above it, else below. A row typed under the table's header is a body row, so it copies a body
// row, the nearest below where the header is right above it; where the table has no body row to copy, it copies the
// header as a body row of it (NewBlock.body), its shading and bold off. One typed plain under a row all in bold, a total,
// copies the nearest row that is not. Where rows leave columns out (w:gridBefore, w:gridAfter), it copies one of as many
// places as it has itself.
import type { InlineToken, RowBlock } from "@agentic-office/contracts";
import type { RowModel } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { rowPlaces, shownGrid } from "../render/lines.ts";
import type { RowLine } from "./line.ts";
import { starts } from "./row-spans.ts";

const spans = (r: RowBlock): boolean => r.grid.some((g) => g.span > 1);

const bold = (tokens: readonly InlineToken[]): boolean =>
  tokens.every((t) => t.t !== "text" || t.text.trim() === "" || t.marks.includes("b"));

const lineOf = (view: BaseView, r: RowBlock | undefined): RowLine | undefined =>
  view.entries.get(r?.anchor as AnchorId)?.line as RowLine | undefined;

/** Whether a row has words and all of them are bold. */
function allBold(line: RowLine | undefined): boolean {
  const words = line?.cells.flat(2) ?? [];
  return words.some((t) => t.t === "text" && t.text.trim() !== "") && bold(words);
}

/** Whether a row's line looks like a header's: each cell is shaded, or each cell's words are bold. */
function headed(view: BaseView, r: RowBlock | undefined): boolean {
  const line = lineOf(view, r);
  if (line === undefined || line.cells.length === 0) return false;
  return line.cells.every((_, k) => (line.fills?.[k] ?? null) !== null) || allBold(line);
}

/**
 * How many of a table's first rows are its header: those that repeat, but where every row of several does; else its
 * first where it alone looks like one beside the row below it.
 */
export function headRows(view: BaseView, rows: readonly RowBlock[]): number {
  const body = rows.findIndex((r) => !r.header);
  if (body < 0) return rows.length === 1 ? 1 : 0;
  if (body > 0) return body;
  return rows.length > 1 && headed(view, rows[0]) && !headed(view, rows[1]) ? 1 : 0;
}

/** How many places a new row after row `after` of `rows` has: as many as its line, where a row of the table has so many, else as the row beside it. */
export function placesFor(rows: readonly RowBlock[], after: number, typed: number): number {
  const widths = rows.map((r) => rowPlaces(r).length);
  return widths.includes(typed) ? typed : (widths[Math.max(0, after)] ?? typed);
}

/** Whether a row's cells are joined across the same places as those of the new row `line`. */
function joinedAs(r: RowBlock, line: RowLine): boolean {
  const own = new Set(shownGrid(r).map((g) => g.column - 1));
  return line.cells.every((_, k) => own.has(k) === starts(line, k));
}

/** The row the new row `line` after row `after` of `rows` (from 0; -1 before the first) copies; null for the one beside it, as each spans. */
export function rowModel(
  view: BaseView,
  rows: readonly RowBlock[],
  after: number,
  line: RowLine,
): RowModel | null {
  const all = [...rows.slice(0, after + 1).reverse(), ...rows.slice(after + 1)];
  const wide = all.filter((r) => rowPlaces(r).length === line.cells.length);
  const near = wide.length === 0 ? all : wide;
  const heads = headRows(view, rows);
  // A row typed above the header, or between two of its rows, is one of them.
  const inHead = after < heads - 1;
  const among = (of: readonly RowBlock[]): RowBlock | undefined => {
    if (inHead) return of[0];
    const body = of.filter((r) => rows.indexOf(r) >= heads);
    return (allBold(line) ? undefined : body.find((r) => !allBold(lineOf(view, r)))) ?? body[0];
  };
  const outward = near.filter((r) => !spans(r));
  const like = among(near.filter((r) => joinedAs(r, line))) ?? among(outward) ?? outward[0];
  if (like === undefined) return near[0] === all[0] || near[0] === undefined ? null : { row: near[0].anchor };
  const asBody = !inHead && rows.indexOf(like) < heads;
  return { row: like.anchor, ...(asBody ? { body: true as const } : {}) };
}
