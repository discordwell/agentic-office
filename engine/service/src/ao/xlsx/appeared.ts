// The cells a workbook save made print a value where none showed: a column's formula filled over a block's blank and
// heading rows prints stray zeros on a page the user reads. A range line names its column's span, the rows between
// its cells included, so an edit of it fills those too. Named are a fill's cells that showed nothing before the save,
// between two of its cells that showed something, and print a value after it. A fill that extends a column past its
// last cell, or fills cells that all were blank, is what its line asked for, and naming those would list every cell.
import { shownText } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1 } from "@agentic-office/types";
import { mapped } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";

/** Cells named with their values; past this many the rest are counted. */
const NAMED = 12;

const printed = (c: CellModel | undefined, model: WorkbookModel): string =>
  c === undefined ? "" : shownText(c, model).shown.trim();

/** A cell showed nothing: none, or one that prints nothing. A formula with no stored value showed what Excel works out. */
const showedNothing = (c: CellModel | undefined, model: WorkbookModel): boolean =>
  c === undefined || (!(c.formula !== null && c.cached === null) && printed(c, model) === "");

/** The base cells of a fill's range, in order along its row or column. */
function cellsOf(range: string): { row: number; col: number }[] {
  const p = parseA1(range);
  if (!p.ok) return [];
  const out: { row: number; col: number }[] = [];
  for (let row = p.range.top; row <= p.range.bottom; row++)
    for (let col = p.range.left; col <= p.range.right; col++) out.push({ row, col });
  return out;
}

/** The cells of a fill that showed nothing, between two of its cells that showed something. */
function gaps(s: SheetModel, before: WorkbookModel, range: string): { row: number; col: number }[] {
  const cells = cellsOf(range);
  const shown = cells.map((c) => !showedNothing(s.cells.get(c.row, c.col), before));
  const [first, last] = [shown.indexOf(true), shown.lastIndexOf(true)];
  return cells.filter((_, i) => i > first && i < last && shown[i] === false);
}

function sheetAppeared(
  before: WorkbookModel,
  after: WorkbookModel,
  s: SheetModel,
  edits: readonly SheetEdit[],
): string[] {
  const now = after.sheets.find((x) => x.name === s.name);
  if (now === undefined || s.kind !== "worksheet") return [];
  const mine = edits.filter((e) => "sheet" in e && e.sheet === s.name);
  const out: string[] = [];
  for (const e of mine) {
    if (e.kind !== "fill") continue;
    for (const g of gaps(s, before, e.range)) {
      const [row, col] = [mapped(g.row, "rows", mine), mapped(g.col, "cols", mine)];
      const shows = row === null || col === null ? "" : printed(now.cells.get(row, col), after);
      if (shows === "" || row === null || col === null) continue;
      out.push(`${formatA1({ top: row, left: col, bottom: row, right: col }, s.name)} ${shows}`);
    }
  }
  return out;
}

/** "Pnl!C7 0; Pnl!C8 0": the cells that showed nothing and show a value now, in gaps a fill wrote; "" for none. */
export function appeared(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
): string {
  const all = [...new Set(before.sheets.flatMap((s) => sheetAppeared(before, after, s, edits)))];
  const named = all.slice(0, NAMED).join("; ");
  return all.length <= NAMED ? named : `${named} and ${all.length - NAMED} more`;
}
