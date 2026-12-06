import { describe, expect, it } from "vitest";
import { COL_DELETES, COL_INSERTS } from "./fixtures/shift-cols.ts";
import { MODEL_CASES } from "./fixtures/shift-models.ts";
import { ROW_DELETES, ROW_INSERTS } from "./fixtures/shift-rows.ts";
import { SHEET_CASES } from "./fixtures/shift-sheets.ts";
import { parseOp } from "./fixtures/sheets.ts";
import { shiftFormula, type Shifted } from "./index.ts";

const CASES = [
  ...ROW_INSERTS,
  ...ROW_DELETES,
  ...COL_INSERTS,
  ...COL_DELETES,
  ...SHEET_CASES,
  ...MODEL_CASES,
];

const refErrors = (text: string): number => text.split("#REF!").length - 1;

/** What a case states: the text, or the refusal, and how many references the op broke. */
function outcome(out: Shifted): { readonly text: string; readonly broken: number } {
  if (out.ok) return { text: out.text, broken: out.broken.length };
  return { text: out.why === "three_d_reference" ? "!3d" : "!unparsed", broken: 0 };
}

describe("the shifter moves references by Excel's rules", () => {
  it.for(CASES)("%s after %s is %s", ([formula, op, expected]) => {
    const { site, change } = parseOp(op);
    const broken = expected.startsWith("!") ? 0 : refErrors(expected) - refErrors(formula);
    expect(outcome(shiftFormula(formula, site, change))).toEqual({ text: expected, broken });
  });
});
