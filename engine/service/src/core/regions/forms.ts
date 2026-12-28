// Forms: outside every region, rows of one text label and one value to its right, such as "Base fee per month →
// $6.50", one form per run of such rows in a row with the same label column. A value is a number, a date, a
// logical, a formula, or a text in the very next column ("Region code → 042"); two texts a column apart are a
// caption and its note, not a pair.
import { MAX_COLS } from "@agentic-office/types";
import type { CellModel } from "../sml/model.ts";
import { textOf } from "./grid.ts";
import { typingKind } from "./typing.ts";
import type { RegionShape, Scope } from "./detect.ts";

function pairOf(s: Scope, row: number): { label: CellModel; value: CellModel } | null {
  if (s.line(row, { left: 1, right: MAX_COLS }).count !== 2) return null;
  const [label, value] = s.cells(row);
  if ( label === undefined || value === undefined) return null;
  if (textOf(label) === null || typingKind(label, s.grid.styles) !== "text") return null;
  const v = typingKind(value, s.grid.styles);
  const adjacent = value.at.col === label.at.col + 1;
  return value.formula !== null || (v !== "text" && v !== "missing") || adjacent
    ? { label, value }
    : null;
}

/** The forms among the scope's cells, top to bottom. */
export function formShapes(s: Scope): RegionShape[] {
  const out: RegionShape[] = [];
  let run: { first: number; last: number; left: number; right: number } | null = null;
  const close = (): void => {
    if (run === null) return;
    out.push({
      source: "form",
      header: null,
      data: { first: run.first, last: run.last },
      totals: null,
      left: run.left,
      right: run.right,
      table: null,
    });
    run = null;
  };
  for (const row of s.rows) {
    const p = pairOf(s, row);
    if (p === null) {
      close();
      continue;
    }
    if (run !== null && (row !== run.last + 1 || p.label.at.col !== run.left)) close();
    if (run === null) run = { first: row, last: row, left: p.label.at.col, right: p.value.at.col };
    else {
      run.last = row;
      run.right = Math.max(run.right, p.value.at.col);
    }
  }
  close();
  return out;
}
