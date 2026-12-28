import { describe, expect, test } from "vitest";
import { bookFacts, formulaFacts } from "./index.ts";
import { book, row, sheetData } from "./fixtures/calc.fixture.ts";

/** What formulaFacts says of each formula, put in column B of sheet S beside A1 = 45000. */
function factsOf(
  formulas: readonly string[],
  extra: { readonly workbookPr?: string; readonly names?: string } = {},
): string[] {
  const cells = formulas.map((f, i): [string, string] => [
    `B${i + 2}`,
    `<f>${f.replaceAll("&", "&amp;").replaceAll("<", "&lt;")}</f><v>0</v>`,
  ]);
  const b = book({
    sheets: [
      {
        name: "S",
        body: sheetData(row(1, [["A1", "<v>45000</v>"]]), ...cells.map((c, i) => row(i + 2, [c]))),
      },
      { name: "T", body: sheetData(row(1, [["A1", "<v>1</v>"]])) },
    ],
    ...extra,
  });
  const facts = bookFacts(b.model);
  return formulas.map((_, i) => {
    const c = b.model.sheets[0]?.cells.get(i + 2, 2);
    const f = c === undefined ? null : formulaFacts(c, facts);
    return f === null
      ? "no formula"
      : f.external
        ? "external"
        : (f.lacks ?? f.risky?.feature ?? (f.environment ? "environment" : "none"));
  });
}

describe("what a formula's text says about the engine", () => {
  test("the union and intersection operators are risky; a call's commas and spaces are not", () => {
    expect(factsOf(["SUM((A1,A1))", "SUM(A1:A3 A2:A4)", "SUM(A1, A1)", "SUM( A1 )"])).toEqual([
      "union_or_intersection",
      "union_or_intersection",
      "none",
      "none",
    ]);
  });

  // A code of a date's parts alone, "yyyy" among them, is worked out as Excel shows it; a code with words in it is not.
  test("TEXT is risky with a custom format code or a code from a cell, and not with a built-in one", () => {
    expect(
      factsOf([
        'TEXT(A1,"0.00")',
        'TEXT(A1,"yyyy")',
        "TEXT(A1,A1)",
        'TEXT(A1,"#,##0")',
        'TEXT(A1,"yyyy ""AD""")',
      ]),
    ).toEqual(["none", "none", "text_custom_format", "none", "text_custom_format"]);
  });

  test("a date before 1900-03-01, where Excel counts a 29 February that never was, is risky", () => {
    expect(
      factsOf(["DATE(1900,2,28)", "DATE(1900,3,1)", "DAY(1)", "EDATE(A1,3)", "MONTH(61)"]),
    ).toEqual(["date_before_1900_03_01", "none", "date_before_1900_03_01", "none", "none"]);
  });

  test("a 3D reference, CELL and INFO are risky, and a table that is not there is lacked", () => {
    expect(
      factsOf(["SUM(S:T!A1)", "S:T!A1+1", 'CELL("row",A1)', 'INFO("osversion")', "SUM(Tbl[['#Rate]])"]),
    ).toEqual([
      "none",
      "three_d_reference",
      "environment_function",
      "environment_function",
      "the workbook has no table Tbl yet",
    ]);
  });

  test("a function IronCalc lacks, or one Excel does not list, is something the engine lacks", () => {
    expect(factsOf(["BAHTTEXT(A1)", "MYADDIN(A1)", "SUM(A1)"])).toEqual([
      "IronCalc lacks BAHTTEXT",
      "IronCalc lacks MYADDIN",
      "none",
    ]);
  });

  test("in a 1904 workbook a function of calendar dates is one the engine cannot compute, and arithmetic is not", () => {
    const lacks =
      "IronCalc computes dates only in the 1900 date system, and this workbook uses 1904";
    expect(factsOf(["YEAR(A1)", "A1+1"], { workbookPr: 'date1904="1"' })).toEqual([lacks, "none"]);
    expect(factsOf(["YEAR(A1)"])).toEqual(["none"]);
  });

  test("a reference into another workbook, directly or through a name, is external", () => {
    expect(
      factsOf(["[1]R!A1*2", "Ext*2", "TODAY()"], {
        names: '<definedName name="Ext">[1]R!$A$1</definedName>',
      }),
    ).toEqual(["external", "external", "environment"]);
  });
});
