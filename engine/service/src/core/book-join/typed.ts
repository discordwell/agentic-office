// What a side typed into a sheet that was there: words that stand even where the other side took out what they stood in.
import { itemOf, signOf, type SheetDiff, type ThingsDiff } from "../book-pairs/index.ts";
import type { CellModel } from "../sml/index.ts";

/** A text of blanks alone holds nothing, as the pairing of the lines has it. */
export const holds = (c: CellModel | undefined): c is CellModel => c !== undefined && (signOf(c) !== "" || (c.cached !== null && !(c.cached.kind === "text" && c.cached.s.trim() === "")));

export interface Typed {
  /** Its change, by itemOf. */
  readonly item: string;
  /** A cell that was there, a comment or a link, or what stands in a row or a column that is new. */
  readonly of: "cell" | "thing" | "row" | "column";
  /** The base's row and column it stands in; null for one that is new. */
  readonly row: number | null;
  readonly col: number | null;
  /** Where it is in the side's own sheet. */
  readonly at: { readonly row: number; readonly col: number };
}

/** What a side typed, of the changes that are asked for. A formula that a new row or column goes on with is nobody's word. */
export function typedIn(d: SheetDiff, things: ThingsDiff | undefined, wants: (item: string) => boolean): Typed[] {
  const { rows, cols } = d.map;
  const out: Typed[] = [];
  const isIn = (at: { readonly col: number }): boolean => d.part?.isIn(at.col) !== false;
  for (const c of d.cells) if (!c.followed && holds(c.now) && wants(itemOf.cell(d, c))) out.push({ item: itemOf.cell(d, c), of: "cell", row: c.was.row, col: c.was.col, at: c.is });
  for (const [k, { now }] of (things?.notes ?? []).entries()) {
    const [at, item] = [now[0]?.at, itemOf.thing(d, "notes", k)];
    if (at !== undefined && isIn(at) && wants(item)) out.push({ item, of: "thing", row: rows.from(at.row), col: cols.from(at.col), at });
  }
  for (const [k, { now, grew }] of (things?.links ?? []).entries()) {
    const [at, item] = [now === null ? null : { row: now.at.top, col: now.at.left }, itemOf.thing(d, "links", k)];
    if (at !== null && isIn(at) && grew !== true && wants(item)) out.push({ item, of: "thing", row: rows.from(at.row), col: cols.from(at.col), at });
  }
  // One in a new line is told with the line.
  for (const { at } of d.now.notes) {
    const [row, col] = [rows.from(at.row), cols.from(at.col)];
    if (!isIn(at) || (row !== null && col !== null)) continue;
    const item = row === null ? itemOf.added(d, "rows", at.row) : itemOf.added(d, "cols", at.col);
    if (wants(item)) out.push({ item, of: row === null ? "row" : "column", row, col, at });
  }
  const put = (c: CellModel | undefined, of: "row" | "column", item: string, across: number): void => {
    if (c !== undefined && c.formula === null && holds(c) && (wants(item) || wants(itemOf.within(item, across)))) out.push({ item, of, row: rows.from(c.at.row), col: cols.from(c.at.col), at: c.at });
  };
  const news = new Set(d.rowsAdded);
  // What a new row holds in a new column comes with both.
  const past = new Set(d.colsAdded.filter((c) => !wants(itemOf.added(d, "cols", c))));
  for (const r of d.rowsAdded) for (const c of d.now.cells.row(r)) if (!past.has(c.at.col)) put(c, "row", itemOf.added(d, "rows", r), c.at.col);
  if (d.colsAdded.length > 0) for (const r of d.now.cells.rowNumbers()) if (!news.has(r)) for (const col of d.colsAdded) put(d.now.cells.get(r, col), "column", itemOf.added(d, "cols", col), r);
  return out;
}
