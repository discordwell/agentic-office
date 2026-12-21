// SUBTOTAL over a list with rows out of view. Excel passes over the rows a filter hides whatever the function's number
// is, and with 101 to 111 over those hidden by hand too (Microsoft's page of SUBTOTAL). IronCalc 0.9.1 is told of no
// hidden row, so it is handed the rows that count, run by run. It passes over a cell that is a SUBTOTAL, and counts one
// that reckons further with it, as ROUND(SUBTOTAL(9,B2:B7),0), which LibreOffice passes over: no value is given there.
import { MAX_COLS, MAX_ROWS, type RangeAt } from "@agentic-office/types";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode } from "../formula/index.ts";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { allCells } from "./cells.ts";
import type { HiddenRows } from "./hidden-rows.ts";
import type { Rewriting, Rule } from "./rewriting.ts";
import { childrenOf, inner } from "./sources.ts";

const UNPLACED =
  "SUBTOTAL over cells a function gives, on a sheet with hidden rows: name the range, as SUBTOTAL(109,B2:B99), or put =SUBTOTAL(103,A2) in each row of a column of its own and add up by that column";
const UNKNOWN = "SUBTOTAL whose function is worked out, over hidden rows: write its number, as SUBTOTAL(109,B2:B99)";
const FURTHER =
  "SUBTOTAL over a cell that reckons further with a SUBTOTAL, which it may pass over: give that cell the SUBTOTAL alone, or add up the groups with SUM";

/** SUBTOTAL's number for a product, which is 0 of no number at all, where IronCalc gives 1. */
const PRODUCT = 6;
/** A cell with nothing in it, for a range whose every row is passed over. */
const NOTHING = { top: MAX_ROWS, bottom: MAX_ROWS, left: MAX_COLS, right: MAX_COLS };

/** Whether a cell's formula holds a SUBTOTAL and is not one. */
function reckonsFurther(c: CellModel): boolean {
  if (c.formula === null || !c.formula.functions.includes("SUBTOTAL")) return false;
  const tokenized = tokenizeFormula(c.formula.stored);
  const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
  const top = root === null ? null : inner(root);
  return top?.kind !== "call" || functionName(top.name) !== "SUBTOTAL";
}

/** The rows of a range left when some are passed over, run by run. */
function runs(r: RangeAt, passed: readonly number[]): RangeAt[] {
  const out: RangeAt[] = [];
  let top = r.top;
  for (const row of [...passed, r.bottom + 1]) {
    if (row > top) out.push({ ...r, top, bottom: row - 1 });
    top = row + 1;
  }
  return out;
}

export function subtotalRule(model: WorkbookModel, hidden: HiddenRows): Rule {
  let further: readonly CellModel[] | null = null;
  const holdsFurther = (r: RangeAt): boolean => {
    further ??= [...allCells(model)].filter(reckonsFurther);
    return further.some(
      ({ at }) =>
        at.sheet === r.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right,
    );
  };
  /** Whether an expression that names no cells by itself may give hidden ones: those of a sheet it names, or any. */
  const mayHide = (n: FormulaNode, r: Rewriting): boolean => {
    const sheets: RangeAt["sheet"][] = [];
    const walk = (x: FormulaNode): void => {
      const s = r.source(x);
      if (s?.kind === "cells") sheets.push(s.range.sheet);
      else for (const c of childrenOf(x)) walk(c);
    };
    walk(n);
    return sheets.length === 0 ? hidden.any : sheets.some((s) => hidden.on(s));
  };
  return (call, r) => {
    const [which, ...of] = call.args;
    if (which == null || of.length === 0) return null;
    const ranges: RangeAt[] = [];
    for (const a of of) {
      const s = a === null ? null : r.source(a);
      if (s?.kind === "cells") ranges.push(s.range);
      else if (a !== null && mayHide(a, r)) return r.refuse(UNPLACED);
    }
    if (ranges.some(holdsFurther)) return r.refuse(FURTHER);
    if (ranges.length < of.length) return null;
    const number = r.typed(which);
    if (number?.kind !== "number")
      return ranges.some((x) => hidden.of(x, "hidden").length > 0) ? r.refuse(UNKNOWN) : null;
    const fn = Math.trunc(number.n);
    const passed = ranges.map((x) => hidden.of(x, fn > 100 ? "hidden" : "filtered"));
    const own = fn > 100 ? fn - 100 : fn;
    if (own !== PRODUCT && passed.every((rows) => rows.length === 0)) return null;
    const left = ranges.flatMap((x, i) => runs(x, passed[i] ?? []));
    const cells = (left.length === 0 ? [{ ...NOTHING, sheet: r.at.sheet }] : left).map((x) => r.area(x)).join(",");
    const value = `SUBTOTAL(${own},${cells})`;
    return own === PRODUCT ? `IF(SUBTOTAL(2,${cells})=0,0,${value})` : value;
  };
}
