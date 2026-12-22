// Ranges where a plain formula takes one value, as in SUM(A2:A5*B2:B5): Excel reads one row's cell there unless the
// formula is entered as an array formula, so one that gives one value is written as one. Every argument of SUMPRODUCT is
// evaluated as an array, so a SUMPRODUCT over ((N+O)/2>=0)*ISNUMBER(AD) is none.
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

/** Whether a formula is written as an array formula; its refusal where it is not written. */
const written = (text: string): string | boolean => {
  const r = checkFormula(text, AT, DATA, "S!E1");
  return r.ok ? r.array : (problem(text) ?? "");
};

describe("ranges where one value is taken", () => {
  test("inside SUMPRODUCT, a range in a value argument is taken whole", () => {
    expect(problem("=SUMPRODUCT(((A2:A5+B2:B5)/2>=0)*((A2:A5+B2:B5)/2<30)*ISNUMBER(C2:C5))")).toBe(
      null,
    );
  });

  test("outside such a function, IF's condition over a range makes an array formula", () => {
    expect(written("=STDEV.S(IF(A2:A5>2,B2:B5))")).toBe(true);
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
    "=SUM(MMULT(TRANSPOSE(A2:A5),B2:B5))",
    "=SUM(IF(FREQUENCY(A2:A5,A2:A5)>0,1))",
    '=SUM(LARGE(A2:A5,ROW(INDIRECT("1:3"))))',
    "=SUM(LARGE(A2:A5,ROW($1:$3)))",
  ])("a range reckoned with in a plain formula is one cell of it to Excel, so %s is an array formula", (text) => {
    expect(written(text)).toBe(true);
  });

  test.each(["=A2:A5*2", "=IF(A2:A5>2,B2:B5)", "=LEN(A2:A5)", "=TRANSPOSE(A2:A5)"])(
    "one of several values fills several cells, so %s is refused",
    (text) => {
      expect(written(text)).toBe("implicit_intersection");
    },
  );

  test.each([
    "=SUMPRODUCT(IF(A2:A5>2,B2:B5,0))",
    "=SUMPRODUCT(IF(ISNUMBER(C2:C5),1,0)*B2:B5)",
    "=SUMPRODUCT(IFERROR(A2:A5,0))",
    "=SUMPRODUCT(IFNA(A2:A5/B2:B5,0),C2:C5)",
  ])("inside SUMPRODUCT, IF and IFERROR take a range cell by cell only in an array formula, so %s is one", (text) => {
    expect(written(text)).toBe(true);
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
    "=AGGREGATE(15,6,A2:A5/(B2:B5>20),1)",
    "=AGGREGATE(14,6,(A2:A5)*(B2:B5>20),2)",
    "=LOOKUP(2,1/ISNUMBER(A2:A5),B2:B5)",
    "=SUMPRODUCT(1/COUNTIF(A2:A5,A2:A5))",
    '=SUMPRODUCT(LARGE(A2:A5,ROW(INDIRECT("1:3"))))',
    '=ROW(INDIRECT("A5"))',
    "=ROWS(A2:A5)+ROW(A2)",
    "=SUMPRODUCT(--(FREQUENCY(A2:A5,A2:A5)>0))",
  ])("one taken whole is a plain formula: %s", (text) => {
    expect(written(text)).toBe(false);
  });
});
