// The columns a formula the save wrote reads, named by their headers where they are columns of a block with a header
// row: `, reading C "Person"`. A block's row lines start with the row's number, which reads as a column of its own,
// so a formula written one column over shows nothing wrong but its results; its headers show it at once.
import { blocksOf, type Block } from "@agentic-office/service/ao/xlsx";
import type { FormulaRef } from "@agentic-office/service/core/formula";
import { shownText } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, MAX_ROWS, quoteSheet, type Area } from "@agentic-office/types";

/** Columns named one by one; past this many the rest are counted. */
const NAMED = 4;
/** The most characters of a header quoted. */
const LONGEST = 30;

/** A sheet's blocks in the saved book, each sheet's worked out once for a receipt. */
export type Blocks = (s: SheetModel) => readonly Block[];

export function blocksOnce(after: WorkbookModel): Blocks {
  const known = new Map<SheetModel, readonly Block[]>();
  return (s) => {
    const b = known.get(s) ?? blocksOf(s, after);
    known.set(s, b);
    return b;
  };
}

/** The sheet and cells a reference of a formula on `own` reads; null for a name, a table's column, or whole rows. */
function readOf(after: WorkbookModel, own: SheetModel, r: FormulaRef): { on: SheetModel; area: Area } | null {
  const area =
    r.kind === "cell" || r.kind === "range"
      ? r.range
      : r.kind === "whole_cols"
        ? { top: 1, left: r.first, bottom: MAX_ROWS, right: r.last }
        : null;
  const on = !("sheet" in r) || r.sheet === null ? own : after.sheets.find((x) => x.key === r.sheet);
  return area === null || on === undefined ? null : { on, area };
}

/**
 * ", reading B "Shop", C "Person"": each column of a block with a header row that the formula of the cell at `row`,
 * `col` of `sheet` reads, by its letter and header, another sheet's by its name too; "" for none.
 */
export function readsText(after: WorkbookModel, blocks: Blocks, sheet: string, row: number, col: number): string {
  const own = after.sheets.find((x) => x.name === sheet);
  const refs = own?.cells.get(row, col)?.formula?.refs ?? [];
  const named: string[] = [];
  for (const r of refs) {
    const read = own === undefined ? null : readOf(after, own, r);
    if (read === null) continue;
    const { on, area } = read;
    for (const b of blocks(on)) {
      if (b.header === null || area.bottom < b.top || area.top > b.bottom) continue;
      for (let c = Math.max(area.left, b.left); c <= Math.min(area.right, b.right); c++) {
        const head = on.cells.get(b.header, c);
        const text = head === undefined ? "" : shownText(head, after).shown;
        if (text === "") continue;
        const short = text.length > LONGEST ? `${text.slice(0, LONGEST - 1)}…` : text;
        const name = `${on === own ? "" : `${quoteSheet(on.name)}!`}${columnLetters(c)} "${short}"`;
        if (!named.includes(name)) named.push(name);
      }
    }
  }
  if (named.length === 0) return "";
  const more = named.length - NAMED;
  return `, reading ${named.slice(0, NAMED).join(", ")}${more > 0 ? ` and ${more} more ${more === 1 ? "column" : "columns"}` : ""}`;
}
