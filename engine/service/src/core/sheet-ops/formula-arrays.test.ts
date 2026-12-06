// Ranges inside SUMPRODUCT: Excel evaluates every argument of SUMPRODUCT as an array, so a SUMPRODUCT over
// ((N+O)/2>=0)*ISNUMBER(AD) is no implicit intersection. A range in a value argument outside such a function is
// still refused: as a plain formula, Excel reads one cell of it.
import { describe, expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { checkFormula } from "./formula.ts";
import { row, sheet } from "./ops.fixture.ts";

const n = (ref: string, v: number): [string, string] => [ref, `<v>${v}</v>`];
const DATA = sheet(
  [2, 3, 4, 5].map((r) => row(r, [n(`A${r}`, r), n(`B${r}`, r * 10), n(`C${r}`, r * 2)])),
).model;
const AT = { sheet: 1 as SheetKey, row: 1, col: 5 };

const problem = (text: string): string | null => {
  const r = checkFormula(text, AT, DATA, "S!E1");
  return r.ok ? null : r.reason.code === "formula_invalid" ? r.reason.problem : r.reason.code;
};

describe("ranges where one value is taken", () => {
  test("inside SUMPRODUCT, a range in a value argument is taken whole", () => {
    expect(problem("=SUMPRODUCT(((A2:A5+B2:B5)/2>=0)*((A2:A5+B2:B5)/2<30)*ISNUMBER(C2:C5))")).toBe(
      null,
    );
  });

  test("outside such a function, IF's condition over a range is still an implicit intersection", () => {
    expect(problem("=STDEV.S(IF(A2:A5>2,B2:B5))")).toBe("implicit_intersection");
  });
});
