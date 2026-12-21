// A number as Excel writes it into a text, as a formula for the engine: 15 digits of the value, whatever its cell's
// format, where IronCalc 0.9.1 writes every digit of the double, 12.299999999999999 for 12.3. For a whole number past 15
// digits, and a long one near 0, Excel turns to the form 3.3E-05; where it does is not settled, so ao writes neither.
import type { CalcOutcome } from "@agentic-office/contracts";
import type { WorkbookModel } from "../sml/index.ts";
import { allCells, keyOf } from "./cells.ts";

/**
 * The error such a number's text is, which no other formula ao hands the engine gives: a cell that holds it is left for
 * Excel (readings.ts).
 */
export const UNWRITTEN = "#NULL!";
/** 0.000333333333333333, 15 digits after three zeros, is the longest written out here. */
const LONGEST = 20;

/** The number `x` at its first 15 digits. */
export function fifteen(x: string): string {
  // LEN counts the digits before the point; LOG10 of 9.999999999999999 would be 1. Its = compares 15 digits itself.
  const places = `IF(ABS(${x})>=1,15-LEN(INT(ABS(${x}))),14-INT(LOG10(ABS(${x}))))`;
  return `ROUND(${x},IF(${x}=INT(${x}),0,${places}))`;
}

/** The text of the number `x`. */
export function writtenNumber(x: string): string {
  const long = `OR(ABS(${x})>=1E+15,LEN(ao_d)>${LONGEST}+(${x}<0))`;
  return `_xlfn.LET(ao_d,${fifteen(x)}&"",IF(${long},${UNWRITTEN},ao_d))`;
}

/** The value under a name or a reference as a text takes it in: a number as Excel writes it, any other as it is. */
export const inText = (v: string): string => `IF(ISNUMBER(${v}),${writtenNumber(v)},${v})`;

/** Each cell whose text holds a number ao does not write, and why; one that reads such a cell hangs on it. */
export function unwritten(
  model: WorkbookModel,
  { values }: Extract<CalcOutcome, { ok: true }>,
): ReadonlyMap<string, string> {
  const holds = (key: string): boolean => {
    const v = values.get(key);
    return v?.kind === "error" && v.e === UNWRITTEN;
  };
  const out = new Map<string, string>();
  for (const c of allCells(model)) {
    const key = keyOf(c.at);
    if (c.formula === null || c.formula.stored.includes(UNWRITTEN) || !holds(key)) continue;
    const read = c.formula.refs.some((r) => {
      if (r.kind !== "cell") return false;
      return holds(keyOf({ sheet: r.sheet ?? c.at.sheet, row: r.range.top, col: r.range.left }));
    });
    if (!read) out.set(key, WHY);
  }
  return out;
}

const WHY =
  'it joins a number of more than 15 digits, or a long one near 0, to a text, which Excel may write as 3.3E-05: write it by a code, as TEXT(A2,"#,##0") or TEXT(A2,"0.000000")';
