// A typed value written over a formula, or between two formulas of one pattern: the receipt says so in one line,
// with the formula the cell held or its neighbours' pattern, so the model can see it broke a pattern. One pattern
// is one relative form with its numbers left out: WORKDAY(GoLive,-3,Holidays) and WORKDAY(GoLive,-1, Holidays)
// above and below share one. The write stands.
import { formatA1, type CellAt } from "@agentic-office/types";
import { relativeForm, tokenizeFormula } from "../formula/index.ts";
import type { CellModel, SheetModel } from "../sml/index.ts";
import { addressAt, type PlanContext } from "./context.ts";
import type { SentValue } from "./values.ts";

/** The cell's formula as one pattern: its relative form with every number read as 0. */
function patternOf(c: CellModel | undefined): string | null {
  const f = c?.formula;
  if (c === undefined || f == null || !f.parsed) return null;
  const t = tokenizeFormula(f.stored);
  if (!t.ok) return null;
  let masked = "";
  for (const k of t.tokens.list)
    masked += k.kind === "number" ? "0" : t.tokens.text.slice(k.start, k.end);
  return relativeForm(masked, c.at);
}

/** How many typed cells a run of one pattern may hold between the formulas either side of a write. */
const GAP = 5;

/** The nearest formula from `at` one step at a time, over typed cells; none past an empty cell or GAP steps. */
function nearest(sheet: SheetModel, at: CellAt, dr: number, dc: number): CellModel | undefined {
  for (let k = 1; k <= GAP + 1; k++) {
    const c = sheet.cells.get(at.row + dr * k, at.col + dc * k);
    if (c === undefined || c.input.kind === "empty") return undefined;
    if (c.formula != null) return c;
  }
  return undefined;
}

/** The nearest formulas either side of `at`, above and below or else left and right, when both are of one pattern. */
function besideOf(sheet: SheetModel, at: CellAt): { cells: string; formula: string } | null {
  const pairs: [CellModel | undefined, CellModel | undefined][] = [
    [nearest(sheet, at, -1, 0), nearest(sheet, at, 1, 0)],
    [nearest(sheet, at, 0, -1), nearest(sheet, at, 0, 1)],
  ];
  for (const [a, b] of pairs) {
    const p = patternOf(a);
    if (a === undefined || b === undefined || p === null || p !== patternOf(b)) continue;
    const name = (c: CellModel): string =>
      formatA1({ top: c.at.row, left: c.at.col, bottom: c.at.row, right: c.at.col }, null);
    return { cells: `${name(a)} and ${name(b)}`, formula: `=${a.formula?.stored ?? ""}` };
  }
  return null;
}

/** Notes a typed value at `at` that replaces a formula or sits between formulas of one pattern; a later cell counts
 * on the first's note. */
export function noteTyped(ctx: PlanContext, sheet: SheetModel, at: CellAt, v: SentValue): void {
  if (v.kind === "formula" || v.kind === "empty") return;
  const c = sheet.cells.get(at.row, at.col);
  const held = c?.formula == null ? null : `=${c.formula.stored}`;
  const beside = besideOf(sheet, at);
  if (held === null && beside === null) return;
  const i = ctx.notes.findIndex((n) => n.note === "typed_among_formulas");
  const had = ctx.notes[i];
  if (had?.note === "typed_among_formulas") {
    ctx.notes[i] = { ...had, cells: had.cells + 1 };
    return;
  }
  ctx.notes.push({
    note: "typed_among_formulas",
    at: addressAt(ctx.model, at),
    cells: 1,
    held,
    beside,
  });
}
