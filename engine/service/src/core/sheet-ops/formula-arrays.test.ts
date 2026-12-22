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

  test.each([
    "=SUM(A2:A5*B2:B5)",
    "=SUM(-A2:A5)",
    "=MAX((A2:A5>2)*B2:B5)",
    "=AVERAGE(A2:A5/2)",
    "=SUM((A2:A5)%)",
    "=AND(A2:A5>0)",
    "=MATCH(1,(A2:A5=3)*(B2:B5=30),0)",
    "=SUM(A2:A5*B2:B5)+SUMPRODUCT(A2:A5*B2:B5)",
  ])("a range reckoned with in a plain formula is one cell of it to Excel, so %s is refused", (text) => {
    expect(problem(text)).toBe("implicit_intersection");
  });

  test.each([
    "=SUMPRODUCT(IF(A2:A5>2,B2:B5,0))",
    "=SUMPRODUCT(IF(ISNUMBER(C2:C5),1,0)*B2:B5)",
  ])("inside SUMPRODUCT, IF takes a range cell by cell only in an array formula, so %s is refused", (text) => {
    expect(problem(text)).toBe("if_over_a_range");
  });

  test.each([
    "=SUMPRODUCT(IF(A2>2,B2:B5,C2:C5))",
    "=SUMPRODUCT(IF(SUM(A2:A5)>2,1,0)*B2:B5)",
    "=SUMPRODUCT((A2:A5>2)*B2:B5)",
    "=SUMPRODUCT(MAX((A2:A5>2)*B2:B5))",
    "=MATCH(1,INDEX((A2:A5=3)*(B2:B5=30),0),0)",
    "=MATCH(TRUE,INDEX(ISBLANK(A2:A5),0),0)",
    "=SUM(A2:A5,B2:B5)*2",
    "=SUM(A2:INDEX(A2:A5,2))",
    "=SUM(A2:A2*3)",
    "=SUMXMY2(A2:A5*2,B2:B5)",
  ])("one taken whole is written: %s", (text) => {
    expect(problem(text)).toBe(null);
  });
});
