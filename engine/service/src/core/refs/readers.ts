// The formulas a line change can give a new value while their text shows no resize: each reads, through a whole
// line, a defined name or a table, a range the change takes lines from, cuts, or grows by rule 6. SUM(B:B) loses a
// deleted row's value and MATCH(5,Qty,0) moves with an insert inside Qty, though neither formula's text changes.
// Read on the draft before the change, so a deleted cell's readers are still found.
import { MAX_COLS, MAX_ROWS, type CellAt, type RangeAt } from "@agentic-office/types";
import { graphOf } from "../calc/index.ts";
import { crosses, deletedSpan, spanOf, type Change } from "./span.ts";
import type { HolderBook } from "./types.ts";

function reached(r: RangeAt, c: Change): boolean {
  if (r.sheet !== c.sheet) return false;
  const [lo, hi] = spanOf(r, c);
  if (c.delta < 0) {
    const [first, last] = deletedSpan(c);
    return first <= hi && last >= lo;
  }
  // A whole line never moves, so every insert moves cells inside it.
  if (lo === 1 && hi === (c.axis === "row" ? MAX_ROWS : MAX_COLS)) return true;
  const grows = c.grow !== null && lo === c.grow.first && hi === c.grow.last && c.at === hi + 1;
  return grows || crosses(r, c);
}

/** Every formula cell of the draft whose precedents, names and tables resolved, hold a range the change reaches. */
export function readersOf(book: HolderBook, c: Change): CellAt[] {
  const graph = graphOf(book.model);
  const out: CellAt[] = [];
  for (const s of book.model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const cell of s.cells.row(r))
        if (cell.formula !== null && graph.precedents(cell.at).some((x) => reached(x, c)))
          out.push(cell.at);
  return out;
}
